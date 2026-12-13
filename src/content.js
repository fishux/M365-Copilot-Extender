// @ts-check
/* Isolated world: storage and a strictly filtered metadata bridge. */
(() => {
  "use strict";
  const core = globalThis.M365ExtenderCore;
  const CHANNEL = "m365-copilot-extender-v1";
  const MAX_SLOTS = 50;
  // Streaming replies update readings many times; save them at most this often.
  const PERSIST_DELAY = 250;
  /** @type {{ loaded: boolean, failed: boolean, hookReady: boolean, conversationTones: ConversationTones, readings: ConversationReadings, tabWarning?: string }} */
  const state = { loaded: false, failed: false, hookReady: false, conversationTones: {}, readings: {} };
  const warnings = {
    "settings-unavailable": "Preference was not ready; this request used Copilot’s setting.",
    "conversation-unavailable": "This conversation’s model was not ready; the default model was used.",
    "binary-unsupported": "Copilot sent an unsupported frame; override was not applied.",
    "request-rejected": "Copilot rejected the request. Try a new conversation or another model.",
    "connection-closed": "Connection closed before the preference could be applied.",
    "send-failed": "Copilot could not send the pending message. Please retry."
  };
  // Warnings about a chat the user just sent make its conversation current.
  const pendingSendWarnings = new Set(["settings-unavailable", "conversation-unavailable", "connection-closed", "send-failed"]);

  // Account-wide readings: allowances belong to the account, not a conversation.
  // Allowances are mirrored to storage so every tab shows the last reported value.
  // quotaAt is the newest reading; meteringAt holds when each key was last reported,
  // since a reply may carry only some budgets (an included-scenario map has no GPT-6.1 Sol keys).
  /** @type {{ metering?: Record<string, number>, meteringAt?: Record<string, number>, quotaAt?: number, scenario?: string }} */
  const account = {};
  // Per-conversation readings, keyed by ConversationId, or "socket:<n>" when a
  // connection carries no conversation ID. Conversations are also saved under
  // their hashed key so another tab, or a restart, shows the last reply.
  /** @type {Map<string, Observed>} */
  const slots = new Map();
  const sentSlots = new Set();
  const seenInUrl = new Set();
  /** @type {Map<string, string>} conversationId -> hashed storage key */
  const keys = new Map();
  const hashing = new Set();
  /** Conversations whose readings changed and still need saving. */
  const dirty = new Set();
  /** @type {ReturnType<typeof setTimeout> | null} */
  let persistTimer = null;
  /** @type {string | null} */
  let activeSlot = null;
  // A model chosen for a new chat before its first message. A new chat has no
  // conversation yet, so the choice waits here and is saved once the chat is sent.
  /** @type {{ tone: string | null } | null} */
  let pendingChoice = null;
  /** Conversation IDs seen on connections while the page showed an unsent new chat. */
  const newChatIds = new Set();
  /** Whether each connection's chat was opened with Work IQ on, by slot name. */
  /** @type {Map<string, boolean>} */
  const connectionWorkIQ = new Map();
  const revisions = { conversationTones: 0, usage: 0, conversationReadings: 0 };
  let lastPublished = "";

  const post = data => window.postMessage({ channel: CHANNEL, direction: "to-page", ...data }, location.origin);
  const configure = () => post({ kind: "configure", tone: state.loaded ? core.DEFAULT_TONE : null });
  const slotName = message => core.safeConversationId(message.conversationId) || `socket:${Number(message.socketId) || 0}`;
  const isConversation = name => typeof name === "string" && !name.startsWith("socket:");

  function slot(name) {
    let observed = slots.get(name);
    if (!observed) {
      observed = {};
      slots.set(name, observed);
      for (const old of slots.keys()) {
        if (slots.size <= MAX_SLOTS) break;
        if (old !== activeSlot && old !== name) { slots.delete(old); sentSlots.delete(old); }
      }
    }
    return observed;
  }

  function touch(name) {
    const observed = slot(name);
    observed.at = Date.now();
    if (!isConversation(name)) return;
    dirty.add(name);
    persistTimer ??= setTimeout(persist, PERSIST_DELAY);
  }

  function persist() {
    persistTimer = null;
    if (state.failed) return;
    // Wait for the initial read so saved readings from other chats are kept.
    if (!state.loaded) { persistTimer = setTimeout(persist, PERSIST_DELAY); return; }
    const next = { ...state.readings };
    let changed = false;
    for (const id of [...dirty]) {
      const key = keys.get(id), observed = slots.get(id);
      if (!key) continue; // Saved once hashing finishes.
      dirty.delete(id);
      if (!observed) continue;
      // Warnings describe this tab's connection; they are not saved.
      const { warning, ...saved } = observed;
      next[key] = { ...saved, at: observed.at || Date.now() };
      changed = true;
    }
    if (!changed) return;
    state.readings = core.newest(next);
    chrome.storage.local.set({ conversationReadings: state.readings }).catch(() => { /* Readings stay in this tab. */ });
  }

  function saveUsage() {
    if (state.failed || !account.metering || !account.quotaAt) return;
    chrome.storage.local.set({ usage: { metering: account.metering, meteringAt: account.meteringAt, quotaAt: account.quotaAt } }).catch(() => { /* Tab keeps its reading. */ });
  }

  // Conversation IDs are hashed before they touch storage or the popup, so
  // saved per-conversation choices cannot be matched to server records.
  async function keyFor(id) {
    const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`m365-copilot-extender:${id}`));
    return [...new Uint8Array(digest)].slice(0, 16).map(byte => byte.toString(16).padStart(2, "0")).join("");
  }

  function ensureKey(id) {
    if (!id || keys.has(id) || hashing.has(id)) return;
    hashing.add(id);
    keyFor(id).then(key => {
      keys.set(id, key);
      answerHook(id);
      if (dirty.has(id)) persistTimer ??= setTimeout(persist, PERSIST_DELAY);
      publishTab();
    }).catch(() => { /* Without a key this conversation uses the default model. */ })
      .finally(() => hashing.delete(id));
  }

  /** Tell the hook which tone this conversation uses (null = default). */
  function answerHook(id) {
    if (!state.loaded && !state.failed) return;
    const key = keys.get(id);
    if (!key && !state.failed) return;
    const saved = key && state.conversationTones[key]?.tone;
    const chosen = pendingChoice && newChatIds.has(id) ? pendingChoice.tone : null;
    // A new chat with no model picked in the popup takes the one picked in Copilot's own menu.
    const menuDecides = newChatIds.has(id) && !saved && !pendingChoice;
    const menuTone = slots.get(id)?.menuTone ?? (key ? state.readings[key]?.menuTone : undefined) ?? null;
    // A menu change already saved from the page must not count again when the chat is sent.
    post({ kind: "conversation", conversationId: id, tone: saved || chosen || null, menuDecides, menuTone, menuSettled: menuSettled.get(id) ?? null });
  }

  const answerAll = () => { for (const id of keys.keys()) answerHook(id); };

  /** Save a chat's model as the popup does: the default removes the entry. */
  function saveTone(key, tone) {
    const next = { ...state.conversationTones };
    if (tone !== core.DEFAULT_TONE) next[key] = { tone, at: Date.now() };
    else delete next[key];
    state.conversationTones = core.newest(next);
    chrome.storage.local.set({ conversationTones: state.conversationTones }).catch(() => { /* This tab keeps the choice for the session. */ });
  }

  /** Save a new chat's pre-send choice under its conversation once the chat is sent. */
  function adoptPendingChoice(id) {
    const choice = pendingChoice, key = keys.get(id);
    if (!choice || !newChatIds.has(id)) return;
    pendingChoice = null;
    if (!key || !choice.tone || choice.tone === core.DEFAULT_TONE) return;
    saveTone(key, choice.tone);
  }

  function noteLocation() {
    const id = core.conversationFromPath(location.pathname);
    if (id) { seenInUrl.add(id); ensureKey(id); }
    return id;
  }

  /** The conversation the page is showing, or null for an unsent new chat. */
  function currentSlot() {
    const urlId = noteLocation();
    if (urlId) {
      if (slots.has(urlId)) return urlId;
      // The connection carried no conversation ID: fall back to the last send.
      return activeSlot && !isConversation(activeSlot) ? activeSlot : urlId;
    }
    // Navigation can lag the first reply of a new chat by a turn.
    return activeSlot && sentSlots.has(activeSlot) && !seenInUrl.has(activeSlot) ? activeSlot : null;
  }

  function effectiveTone(name) {
    if (!name && pendingChoice) return pendingChoice.tone || core.DEFAULT_TONE;
    const key = isConversation(name) ? keys.get(name) : undefined;
    return (key && state.conversationTones[key]?.tone) || core.DEFAULT_TONE;
  }

  /** Whether a conversation (or, for null, the unsent new chat) uses Work IQ; undefined if unknown. */
  function workIQFor(name) {
    // An unsent new chat follows Copilot's switch the moment it flips; its
    // connection (agent=work/web) may only open seconds later, or at the first send.
    if (!name && workIQSwitch.on !== undefined) return workIQSwitch.on;
    if (!name) return [...newChatIds].reverse().map(id => connectionWorkIQ.get(id)).find(value => value !== undefined);
    const key = isConversation(name) ? keys.get(name) : undefined;
    return slots.get(name)?.workIQ ?? (key ? state.readings[key]?.workIQ : undefined) ?? connectionWorkIQ.get(name);
  }

  function snapshot() {
    const name = currentSlot();
    const key = isConversation(name) ? keys.get(/** @type {string} */ (name)) : undefined;
    const live = name ? slots.get(name) : undefined;
    const saved = key ? state.readings[key] : undefined;
    // The newer of this tab's readings and the saved ones (possibly from another tab).
    const readings = saved && (saved.at || 0) >= (live?.at || 0) ? saved : live;
    const observed = { ...account, ...readings };
    // Kept only to notice Copilot's menu changing; the popup has no use for it.
    delete observed.at; delete observed.menuTone;
    const workIQ = workIQFor(name);
    if (workIQ === undefined) delete observed.workIQ; else observed.workIQ = workIQ;
    observed.warning = live?.warning || state.tabWarning;
    if (!observed.warning) delete observed.warning;
    return { build: core.BUILD, hookReady: state.hookReady, observed, conversation: key ? { key } : null,
      newChat: name ? null : { tone: pendingChoice?.tone || null },
      // Copilot's own Work IQ switch as last read from the page; null if it wasn't found.
      workIQSwitch: workIQSwitch.on === undefined ? null : workIQSwitch.on ? "on" : "off",
      // The model Copilot's own menu shows; null if its button wasn't found.
      copilotMenu: copilotMenu.tone };
  }

  // Keep the toolbar badge and icon in step with this tab.
  function publishTab(force = false) {
    const name = currentSlot();
    // Show the model a request really uses: Work IQ may fall back to the default.
    const chosen = effectiveTone(name);
    const workIQ = workIQFor(name) === true;
    const tone = core.requestFor(chosen, workIQ)?.model.tone ?? chosen;
    // The badge text and name go too, so a worker still running an older model
    // list (Chrome keeps it until the extension is reloaded) shows them anyway.
    const model = core.modelFor(tone) ?? core.modelFor(core.DEFAULT_TONE);
    const message = { type: "M365_EXTENDER_TAB", tone, badge: model?.badge, label: model?.label,
      remaining: core.lowestAllowance(tone, account.metering), workIQ };
    notifyPopup();
    const serialized = JSON.stringify(message);
    if (serialized === lastPublished && !force) return;
    lastPublished = serialized;
    try { chrome.runtime.sendMessage(message)?.catch?.(() => {}); } catch { /* Extension reloaded. */ }
  }

  // An open popup re-reads this tab when told something changed, rather than
  // waiting for its next poll. Streaming replies change readings often, so the
  // nudge goes out at most every POPUP_NUDGE ms. It carries no data.
  const POPUP_NUDGE = 150;
  /** @type {ReturnType<typeof setTimeout> | null} */
  let nudgeTimer = null;
  function notifyPopup() {
    nudgeTimer ??= setTimeout(() => {
      nudgeTimer = null;
      try { chrome.runtime.sendMessage({ type: "M365_EXTENDER_TAB_CHANGED" })?.catch?.(() => {}); } catch { /* Extension reloaded. */ }
    }, POPUP_NUDGE);
  }

  /*
   * Copilot's own Work IQ switch. Copilot only opens a chat's connection (with
   * agent=work or agent=web) some time after the switch flips, so reading the
   * switch itself lets the popup and badge follow it at once. It is matched by
   * its accessible name, never by Copilot's generated class names. Copilot
   * starts new chats with Work IQ on, so the extension clicks it off once per
   * new chat, until the user turns it on themselves on that page.
   */
  const SWITCH_CANDIDATES = '[role="switch"], [role="menuitemcheckbox"], [role="checkbox"], input[type="checkbox"], button[aria-pressed]';
  const WORK_IQ_NAME = /\bwork\s*iq\b/i;
  /** @type {{ element: any, on: boolean | undefined }} */
  const workIQSwitch = { element: null, on: undefined };
  // Set when the user flips the switch on this page: their choice then stands.
  let userTouchedSwitch = false;
  // Whether this new chat's switch may still be turned off, and
  // how many times it has on this page (a cap, in case Copilot keeps restoring it).
  let autoOffArmed = true, autoOffCount = 0;
  const MAX_AUTO_OFF = 3;
  /** @type {ReturnType<typeof setTimeout> | null} */
  let autoOffTimer = null;
  /** @type {ReturnType<typeof setTimeout> | null} */
  let scanTimer = null;
  const page = () => /** @type {any} */ (globalThis).document;

  /** @param {any} element */
  function accessibleName(element) {
    const doc = page();
    const labelled = String(element.getAttribute?.("aria-labelledby") || "").split(/\s+/).filter(Boolean)
      .map(id => doc?.getElementById?.(id)?.textContent || "").join(" ");
    return [element.getAttribute?.("aria-label"), labelled, element.getAttribute?.("title"),
      element.closest?.("label")?.textContent, element.textContent].filter(Boolean).join(" ").slice(0, 200);
  }

  /** On, off, or undefined when the element doesn't say. @param {any} element */
  function switchState(element) {
    for (const attribute of ["aria-checked", "aria-pressed"]) {
      const value = element.getAttribute?.(attribute);
      if (value === "true") return true;
      if (value === "false") return false;
    }
    return typeof element.checked === "boolean" ? element.checked : undefined;
  }

  function findSwitch() {
    if (workIQSwitch.element?.isConnected) return workIQSwitch.element;
    const candidates = page()?.querySelectorAll?.(SWITCH_CANDIDATES) || [];
    for (const element of candidates) {
      if (WORK_IQ_NAME.test(accessibleName(element)) && switchState(element) !== undefined) return element;
    }
    return null;
  }

  function readSwitch() {
    scanTimer = null;
    const element = findSwitch();
    workIQSwitch.element = element;
    const on = element ? switchState(element) : undefined;
    if (on === workIQSwitch.on) return;
    workIQSwitch.on = on;
    publishTab();
    if (on) scheduleAutoOff(); else if (autoOffTimer) { clearTimeout(autoOffTimer); autoOffTimer = null; }
  }
  const scheduleRead = (delay = 100) => { scanTimer ??= setTimeout(readSwitch, delay); };

  /** Whether the composer already holds text: switching Work IQ starts a new chat and may drop it. */
  function composerHasText() {
    const doc = page();
    for (const box of doc?.querySelectorAll?.('textarea, [contenteditable="true"], [role="textbox"]') || []) {
      if (String(box.value ?? box.textContent ?? "").trim()) return true;
    }
    return false;
  }

  /** Turn Work IQ off in an unsent new chat once its switch has settled. */
  function scheduleAutoOff() {
    if (userTouchedSwitch || !autoOffArmed || autoOffCount >= MAX_AUTO_OFF) return;
    if (autoOffTimer) clearTimeout(autoOffTimer);
    // Copilot may restore the switch a moment after rendering it; wait for it to settle.
    autoOffTimer = setTimeout(() => {
      autoOffTimer = null;
      const element = workIQSwitch.element;
      if (userTouchedSwitch || !autoOffArmed || !element?.isConnected || switchState(element) !== true) return;
      if (currentSlot() !== null || composerHasText()) return;
      autoOffArmed = false; autoOffCount++;
      try { element.click(); } catch { /* Copilot's switch changed; leave it. */ }
      scheduleRead(); setTimeout(() => scheduleRead(), 600);
    }, 350);
  }

  /*
   * Copilot's own model menu. Its button shows the chosen model's name, so the
   * popup can show what the menu says as soon as it changes. Only a trusted
   * click (or Enter/Space) on one of the menu's model items counts as a choice:
   * Copilot also relabels the button by itself, for example when it opens a
   * chat or starts a new one, and that must not overwrite a saved choice. The
   * choice is taken once the button shows the picked model, or, if the button
   * can't be found, when the picked item wasn't disabled. Like the switch, the
   * menu is matched by accessible names and roles, never by class names.
   */
  const MENU_BUTTONS = 'button[aria-haspopup], [role="combobox"], button[aria-expanded]';
  const MENU_ITEM_ROLES = new Set(["menuitem", "menuitemradio", "menuitemcheckbox", "option"]);
  // A model menu button's name is short; longer names (a chat's title, say) aren't it.
  const MAX_MENU_NAME = 60;
  // How long a picked item waits for the button to show its model.
  const MENU_CONFIRM = 800;
  const escapeRegExp = text => text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  // "GPT-6.2 Sol" also matches "GPT 6.2 Sol" or "gpt-6.2-sol", but "GPT-6 Sol" never
  // matches it. Letters may touch a label: an item's textContent runs its name into
  // its description ("GPT-6.2 SolBest for…") with no space between.
  const LABELS = core.MODELS.map(model => ({ model, pattern: new RegExp(
    `(?<![0-9.])${model.label.split(/[\s-]+/).map(escapeRegExp).join("[\\s-]*")}(?![0-9.])`, "i") }));
  /** The model a menu name names; the first mentioned when an item's description names others. @param {string} name */
  function modelNamed(name) {
    /** @type {Model | null} */
    let found = null, index = Infinity;
    for (const { model, pattern } of LABELS) {
      const match = pattern.exec(name);
      if (match && match.index < index) { found = model; index = match.index; }
    }
    return found;
  }
  /** @type {{ element: any, tone: string | null }} The menu button and the model it shows. */
  const copilotMenu = { element: null, tone: null };
  /** @type {{ tone: string, timer: ReturnType<typeof setTimeout> } | null} A picked menu item awaiting the button. */
  let menuPick = null;
  /** Conversations whose menu choice was saved here, so the hook doesn't count that menu change again at send. */
  /** @type {Map<string, string>} */
  const menuSettled = new Map();
  /** @type {ReturnType<typeof setTimeout> | null} */
  let menuScanTimer = null;

  /** @param {any} element */
  function menuButtonModel(element) {
    const name = accessibleName(element).trim();
    return name.length <= MAX_MENU_NAME ? modelNamed(name) : null;
  }

  function findMenu() {
    if (copilotMenu.element?.isConnected && menuButtonModel(copilotMenu.element)) return copilotMenu.element;
    for (const element of page()?.querySelectorAll?.(MENU_BUTTONS) || []) {
      if (!MENU_ITEM_ROLES.has(element.getAttribute?.("role")) && menuButtonModel(element)) return element;
    }
    return null;
  }

  function readMenu() {
    menuScanTimer = null;
    const element = findMenu();
    copilotMenu.element = element;
    const tone = element ? menuButtonModel(element)?.tone ?? null : null;
    if (menuPick && tone === menuPick.tone) takeMenuChoice(menuPick.tone);
    if (tone === copilotMenu.tone) return;
    copilotMenu.tone = tone;
    publishTab();
  }
  const scheduleMenuRead = (delay = 100) => { menuScanTimer ??= setTimeout(readMenu, delay); };

  /** The model item a trusted event picked in Copilot's menu, if any. @param {any} event */
  function pickedItem(event) {
    for (const node of event.composedPath?.() || [event.target]) {
      if (!MENU_ITEM_ROLES.has(node?.getAttribute?.("role"))) continue;
      if (node.getAttribute("aria-disabled") === "true") return null;
      return modelNamed(accessibleName(node));
    }
    return null;
  }

  /** @param {string} tone */
  function noteMenuPick(tone) {
    if (menuPick) clearTimeout(menuPick.timer);
    menuPick = { tone, timer: setTimeout(() => {
      const pick = menuPick;
      menuPick = null;
      // A button that still shows another model means Copilot didn't take the pick.
      if (pick && !(copilotMenu.element?.isConnected && copilotMenu.tone !== pick.tone)) takeMenuChoice(pick.tone);
    }, MENU_CONFIRM) };
    scheduleMenuRead(); setTimeout(() => scheduleMenuRead(), 300);
  }

  /** Save a model picked in Copilot's menu as if it was picked in the popup. @param {string} tone */
  function takeMenuChoice(tone) {
    if (menuPick) { clearTimeout(menuPick.timer); menuPick = null; }
    const name = currentSlot();
    if (name === null) {
      pendingChoice = { tone };
      for (const id of newChatIds) answerHook(id);
    } else {
      const key = isConversation(name) ? keys.get(name) : undefined;
      if (!key || state.failed) return;
      saveTone(key, tone);
      menuSettled.set(name, tone);
      for (const old of menuSettled.keys()) { if (menuSettled.size <= MAX_SLOTS) break; menuSettled.delete(old); }
      answerHook(name);
    }
    publishTab();
  }

  function watchPage() {
    const doc = page();
    const Observer = /** @type {any} */ (globalThis).MutationObserver;
    if (!doc?.addEventListener || !Observer) return;
    // Re-read when the switch or the menu button may have appeared, re-rendered
    // or changed. Once both are found, ordinary page updates cost an
    // isConnected check and, for the menu, a contains() per record.
    new Observer((/** @type {any[]} */ records) => {
      if (!workIQSwitch.element?.isConnected || records.some(record => record.type === "attributes" && record.attributeName !== "aria-label")) scheduleRead();
      const menu = copilotMenu.element;
      if (!menu?.isConnected || records.some(record => menu.contains?.(record.target))) scheduleMenuRead();
    }).observe(doc.documentElement || doc, { subtree: true, childList: true, characterData: true, attributes: true,
      attributeFilter: ["aria-checked", "aria-pressed", "aria-label"] });
    // A checkbox's checked property changes without a mutation, so clicks and
    // keys re-read it too. A trusted click on the switch is the user's choice.
    const onInput = (/** @type {any} */ event) => {
      const element = findSwitch();
      if (event.isTrusted && element && (event.composedPath?.() || [event.target]).includes(element)) {
        userTouchedSwitch = true;
        if (autoOffTimer) { clearTimeout(autoOffTimer); autoOffTimer = null; }
      }
      const picked = event.isTrusted && event.type !== "change" ? pickedItem(event) : null;
      if (picked) noteMenuPick(picked.tone);
      scheduleRead(); setTimeout(() => scheduleRead(), 400);
    };
    doc.addEventListener("click", onInput, true);
    doc.addEventListener("change", onInput, true);
    // Menus pick with Enter or Space too, and not every menu turns that into a click.
    doc.addEventListener("keydown", (/** @type {any} */ event) => {
      if (event.isTrusted && (event.key === "Enter" || event.key === " ")) {
        const picked = pickedItem(event);
        if (picked) noteMenuPick(picked.tone);
      }
    }, true);
    scheduleRead(0);
    scheduleMenuRead(0);
  }

  window.addEventListener("message", event => {
    const message = event.data;
    if (event.source !== window || event.origin !== location.origin || message?.channel !== CHANNEL || message.direction !== "from-page") return;
    if (message.kind === "ready") {
      state.hookReady = true;
      if (state.loaded) configure();
      answerAll();
    } else if (message.kind === "configured") {
      state.hookReady = true;
    } else if (message.kind === "connection") {
      // Copilot may pre-open another socket after a reply. Readings stay with
      // their conversation until a chat is actually sent on it.
      account.scenario = core.safeScenario(message.scenario);
      const id = core.safeConversationId(message.conversationId);
      const connection = slotName(message);
      connectionWorkIQ.delete(connection);
      connectionWorkIQ.set(connection, message.workIQ === true);
      for (const old of connectionWorkIQ.keys()) { if (connectionWorkIQ.size <= MAX_SLOTS) break; connectionWorkIQ.delete(old); }
      if (id && !sentSlots.has(id) && !core.conversationFromPath(location.pathname)) newChatIds.add(id);
      if (id) { if (keys.has(id)) answerHook(id); else ensureKey(id); }
    } else if (message.kind === "request" || (message.kind === "applied" && core.modelFor(message.tone))) {
      const name = slotName(message);
      activeSlot = name;
      sentSlots.add(name);
      adoptPendingChoice(name);
      newChatIds.delete(name);
      menuSettled.delete(name);
      const observed = slot(name);
      const workIQ = message.workIQ === true;
      if (message.kind === "applied") {
        observed.appliedTone = core.modelFor(message.tone)?.tone; observed.workIQ = workIQ;
        const menuTone = core.safeMenuTone(message.menuTone);
        if (menuTone) observed.menuTone = menuTone;
        touch(name);
      }
      else if (observed.workIQ !== workIQ) { observed.workIQ = workIQ; touch(name); }
      account.scenario = core.safeScenario(message.scenario);
      if (state.loaded) delete observed.warning;
    } else if (message.kind === "menu-choice") {
      // Copilot's own model menu was used in this chat: its model is now the chat's,
      // so the popup, badge and later turns follow it.
      const id = core.safeConversationId(message.conversationId), model = core.modelFor(message.tone);
      const key = id ? keys.get(id) : undefined;
      if (!key || !model) return;
      saveTone(key, model.tone);
    } else if (message.kind === "warning" && warnings[message.code]) {
      const name = slotName(message);
      if (pendingSendWarnings.has(message.code)) { activeSlot = name; sentSlots.add(name); }
      slot(name).warning = warnings[message.code];
    } else if (message.kind === "metadata") {
      const name = slotName(message);
      // Replies only count once a chat was sent in this conversation (or on this
      // connection), so an idle pre-opened socket cannot inject readings.
      if (!sentSlots.has(name)) return;
      const observed = slot(name);
      // Allowances are account-wide; only the latest send's replies update them,
      // so a late reply on an older connection cannot overwrite newer readings.
      if (name === activeSlot) {
        account.scenario = core.safeScenario(message.scenario);
        if (message.metering && typeof message.metering === "object") {
          const metering = validMetering(message.metering);
          if (Object.keys(metering).length) {
            const now = Date.now();
            account.metering = { ...account.metering, ...metering };
            account.meteringAt = { ...account.meteringAt, ...Object.fromEntries(Object.keys(metering).map(key => [key, now])) };
            account.quotaAt = now;
            saveUsage();
          }
        }
      }
      copyReply(message, observed);
      touch(name);
    } else return;
    publishTab();
  });

  // Revalidate data from the page or storage, neither of which is an authenticated boundary.
  /** Copy a reply's valid result, origin, capacity and expiry. @param {any} from @param {Observed} into */
  function copyReply(from, into) {
    if (core.allowedResults.includes(from.result)) into.result = from.result;
    if (core.allowedOrigins.includes(from.origin)) into.origin = from.origin;
    const used = core.count(from.conversation?.used), limit = core.count(from.conversation?.limit);
    if (used !== null && limit !== null) into.conversation = { used, limit };
    const expiresAt = core.parseExpiry(from.expiresAt);
    if (expiresAt) into.expiresAt = expiresAt;
  }
  const validMetering = raw => core.parseMetering(Object.fromEntries(Object.entries(raw && typeof raw === "object" ? raw : {})
    .map(([key, value]) => [key, { remainingAllowance: value }])));

  /** @returns {ConversationTones} */
  function validTones(raw) {
    const valid = {};
    if (!raw || typeof raw !== "object") return valid;
    for (const [key, entry] of Object.entries(raw)) {
      const model = core.modelFor(entry?.tone);
      if (/^[0-9a-f]{32}$/.test(key) && model) valid[key] = { tone: model.tone, at: Number(entry.at) || 0 };
    }
    return valid;
  }

  /** @returns {ConversationReadings} */
  function validReadings(raw) {
    /** @type {ConversationReadings} */
    const valid = {};
    if (!raw || typeof raw !== "object") return valid;
    for (const [key, entry] of Object.entries(raw)) {
      if (!/^[0-9a-f]{32}$/.test(key) || !entry || typeof entry !== "object") continue;
      /** @type {Observed & { at: number }} */
      const reading = { at: Number(entry.at) || 0 };
      const applied = core.modelFor(entry.appliedTone);
      if (applied) reading.appliedTone = applied.tone;
      if (typeof entry.workIQ === "boolean") reading.workIQ = entry.workIQ;
      const menuTone = core.safeMenuTone(entry.menuTone);
      if (menuTone) reading.menuTone = menuTone;
      copyReply(entry, reading);
      valid[key] = reading;
    }
    return valid;
  }

  function applyUsage(raw) {
    const quotaAt = Number(raw?.quotaAt) || 0;
    // Keep this tab's reading if it is newer than what was saved.
    if (!quotaAt || quotaAt < (account.quotaAt || 0)) return;
    account.metering = validMetering(raw.metering);
    account.meteringAt = core.meteringTimes(raw.meteringAt, account.metering, quotaAt);
    account.quotaAt = quotaAt;
  }

  function applyConversationTones(raw) {
    state.conversationTones = validTones(raw);
    answerAll();
  }

  chrome.storage.onChanged.addListener((changes, area) => {
    if (area !== "local") return;
    for (const key of Object.keys(revisions)) if (changes[key]) revisions[key]++;
    if (changes.conversationTones) applyConversationTones(changes.conversationTones.newValue);
    if (changes.usage) applyUsage(changes.usage.newValue);
    if (changes.conversationReadings) state.readings = validReadings(changes.conversationReadings.newValue);
    publishTab();
  });
  chrome.runtime.onMessage.addListener((message, sender, respond) => {
    if (sender.id !== chrome.runtime.id) return;
    if (message?.type === "M365_EXTENDER_SNAPSHOT") {
      respond(snapshot());
      // The open popup polls this; re-sending keeps the toolbar badge in step
      // even if the browser reset it after a navigation the tab missed.
      publishTab(true);
    }
    else if (message?.type === "M365_EXTENDER_NEW_CHAT_TONE") {
      // Only an unsent new chat can take a choice before it has a conversation.
      const ok = currentSlot() === null && (message.tone === null || !!core.modelFor(message.tone));
      if (ok) {
        pendingChoice = { tone: core.modelFor(message.tone)?.tone ?? null };
        for (const id of newChatIds) answerHook(id);
        publishTab();
      }
      respond({ ok });
    }
  });
  // Single-page navigation (sidebar conversations) changes the current conversation.
  // The worker resets a tab's badge when it starts loading, so re-send after
  // navigation settles rather than relying on the de-duplicated state.
  const republish = () => setTimeout(() => publishTab(true), 300);
  // Moving to another conversation abandons a choice made for the unsent new chat.
  const abandonChoice = () => {
    const id = core.conversationFromPath(location.pathname);
    if (id && !newChatIds.has(id)) { pendingChoice = null; newChatIds.clear(); }
    // Each new chat may have Work IQ turned off again, unless the user flipped it on this page.
    if (!id) { autoOffArmed = true; scheduleRead(); if (workIQSwitch.on) scheduleAutoOff(); }
    republish();
  };
  try { /** @type {any} */ (window).navigation?.addEventListener("currententrychange", abandonChoice); } catch { /* Older Chrome. */ }
  window.addEventListener("pageshow", republish);

  const initialRevisions = { ...revisions };
  chrome.storage.local.get(Object.keys(revisions)).then(settings => {
    // A cross-tab change that arrived during this read is newer; keep it.
    const fresh = key => revisions[key] === initialRevisions[key];
    if (fresh("conversationTones")) state.conversationTones = validTones(settings.conversationTones);
    if (fresh("usage")) applyUsage(settings.usage);
    if (fresh("conversationReadings")) state.readings = validReadings(settings.conversationReadings);
    state.loaded = true;
    configure();
    answerAll();
    publishTab();
  }).catch(() => {
    state.failed = true;
    state.tabWarning = "Preferences unavailable; this tab is using Copilot’s setting.";
    configure();
    answerAll();
  });
  watchPage();
  post({ kind: "hello" });
  setTimeout(() => {
    if (!state.hookReady) state.tabWarning = "Extension hook unavailable. Reload Copilot after installing or updating.";
  }, 2500);
})();
