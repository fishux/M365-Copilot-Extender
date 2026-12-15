// @ts-check
(() => {
  "use strict";
  const core = globalThis.M365ExtenderCore;
  // The default model is fixed in models.json; only per-chat choices are saved.
  const state = { tone: core.DEFAULT_TONE, loaded: false, saving: false,
    connected: false, hookReady: false, error: "", observed: {},
    /** @type {{ key: string } | null} */ conversation: null,
    /** An unsent new chat; its model and Work IQ are chosen before it has a conversation. @type {{ tone: string | null, workIQ: boolean } | null} */ newChat: null,
    /** @type {string | null} */ conversationTone: null,
    /** Copilot's Work IQ switch as the tab last read it, or null if not found. @type {"on" | "off" | null} */ workIQSwitch: null,
    /** Set when the toolbar worker or the Copilot tab runs another build than this popup. */ outdated: "" };
  /** Builds reported by the worker and the tab; undefined until asked, null if unanswered. @type {{ worker?: string | null, tab?: string | null }} */
  const builds = {};
  /** @type {ConversationTones} */
  let conversationTones = {};
  /** Last allowances reported in any tab. @type {Usage | null} */
  let usage = null;
  /** @type {any} */
  let tabObserved = {};
  const revisions = { conversationTones: 0, usage: 0 };
  /** @type {number | undefined} */
  let activeTabId;
  const panel = globalThis.M365ExtenderPanel.mount(/** @type {HTMLElement} */ (document.getElementById("panel")), {
    onConversationSelect: tone => saveConversation(tone),
    onWorkIQToggle: tone => toggleWorkIQ(tone)
  });
  const render = () => panel.update(state);
  /** Run one change with the rows locked, showing `failure` if it throws. */
  async function change(action, failure) {
    state.saving = true; state.error = ""; render();
    try { await action(); } catch { state.error = failure; }
    finally { state.saving = false; render(); }
  }
  /**
   * Choosing a model in a chat keeps that chat on it from then on. Choosing the
   * default model removes the entry, so the chat follows the default again.
   * @param {string | null} tone
   */
  function saveConversation(tone) {
    const key = state.conversation?.key;
    // A new chat keeps its Work IQ choice when the new model has Work IQ too.
    if (!key) return state.newChat ? chooseForNewChat(tone, state.newChat.workIQ) : undefined;
    const model = core.modelFor(tone);
    const next = { ...conversationTones };
    if (model && model.tone !== core.DEFAULT_TONE) next[key] = { tone: model.tone, at: Date.now() };
    else delete next[key];
    const patch = { conversationTones: core.newest(next) };
    return change(async () => { await chrome.storage.local.set(patch); applySettings(patch); }, "Could not save changes. Please try again.");
  }
  /**
   * Work IQ is chosen with a new chat's model: the toggle on a model's row picks
   * that model with Work IQ, or turns Work IQ off if it is already on. A chat with
   * messages keeps the Work IQ it was sent with.
   * @param {string} tone
   */
  function toggleWorkIQ(tone) {
    if (state.conversation || !state.newChat) return undefined;
    const on = state.newChat.workIQ && (state.newChat.tone || core.DEFAULT_TONE) === tone;
    return chooseForNewChat(tone, !on);
  }
  /**
   * A new chat has no conversation yet; its tab holds the choice until the first message.
   * @param {string | null} tone @param {boolean} workIQ
   */
  function chooseForNewChat(tone, workIQ) {
    return change(async () => {
      const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
      const reply = await chrome.tabs.sendMessage(/** @type {number} */ (tab.id), { type: "M365_EXTENDER_NEW_CHAT_TONE", tone, workIQ });
      if (!reply?.ok) throw new Error("rejected");
      await readTab();
    }, "Could not change the model. Reload Copilot and try again.");
  }
  function refreshConversation() {
    const key = state.conversation?.key;
    state.conversationTone = (key && core.modelFor(conversationTones[key]?.tone)?.tone)
      || (!key && core.modelFor(state.newChat?.tone)?.tone) || null;
  }
  /** Tab readings, with allowances from storage when they are newer (or the tab has none). */
  function refreshObserved() {
    const observed = { ...tabObserved };
    if (usage && usage.quotaAt > (Number(observed.quotaAt) || 0)) {
      observed.metering = usage.metering; observed.meteringAt = usage.meteringAt; observed.quotaAt = usage.quotaAt;
    }
    state.observed = observed;
  }
  function applySettings(settings) {
    if ("conversationTones" in settings) conversationTones = settings.conversationTones && typeof settings.conversationTones === "object" ? settings.conversationTones : {};
    if ("usage" in settings) {
      const value = settings.usage;
      usage = value && typeof value === "object" && Number(value.quotaAt) > 0 && value.metering && typeof value.metering === "object"
        ? { metering: value.metering, quotaAt: Number(value.quotaAt), meteringAt: core.meteringTimes(value.meteringAt, value.metering, Number(value.quotaAt)) } : null;
    }
    refreshConversation();
    refreshObserved();
  }
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area !== "local") return;
    for (const key of Object.keys(revisions)) if (changes[key]) revisions[key]++;
    applySettings(Object.fromEntries(Object.entries(changes).map(([key, change]) => [key, change.newValue])));
    render();
  });
  const initialRevisions = { ...revisions };
  chrome.storage.local.get(Object.keys(revisions)).then(settings => {
    for (const key of Object.keys(revisions)) {
      if (revisions[key] === initialRevisions[key] && key in settings) applySettings({ [key]: settings[key] });
    }
    state.loaded = true; render();
  }).catch(() => { state.error = "Could not load saved choices. Reopen this popup to retry."; render(); });

  /**
   * Chrome keeps running the worker and content scripts it loaded until the
   * extension is reloaded, but reads this popup from disk each time it opens.
   * After an update without a reload the popup can list a model the rest of the
   * extension doesn't know, so the badge and requests stay on the old model.
   */
  function refreshOutdated() {
    const worker = builds.worker !== undefined && builds.worker !== core.BUILD;
    const tab = state.connected && builds.tab !== undefined && builds.tab !== core.BUILD;
    state.outdated = worker ? "The extension was updated but is still running its old version, so the toolbar badge and model may be wrong. Reload it on the extensions page, then reload Copilot."
      : tab ? "This Copilot tab is running an older version of the extension. Reload the tab to use the selected model." : "";
  }
  async function checkWorker() {
    try {
      const reply = await chrome.runtime.sendMessage({ type: "M365_EXTENDER_BUILD" });
      builds.worker = typeof reply?.build === "string" ? reply.build : null;
    } catch { builds.worker = null; }
    refreshOutdated();
    render();
  }
  async function readTab() {
    try {
      // Reading tab IDs and messaging our own content script needs no tabs permission.
      const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
      activeTabId = tab.id;
      const snapshot = await chrome.tabs.sendMessage(/** @type {number} */ (tab.id), { type: "M365_EXTENDER_SNAPSHOT" });
      state.connected = true; state.hookReady = snapshot.hookReady;
      tabObserved = snapshot.observed || {};
      state.conversation = typeof snapshot.conversation?.key === "string" ? { key: snapshot.conversation.key } : null;
      state.newChat = snapshot.newChat && typeof snapshot.newChat === "object"
        ? { tone: typeof snapshot.newChat.tone === "string" ? snapshot.newChat.tone : null, workIQ: snapshot.newChat.workIQ === true } : null;
      builds.tab = typeof snapshot.build === "string" ? snapshot.build : null;
      state.workIQSwitch = snapshot.workIQSwitch === "on" || snapshot.workIQSwitch === "off" ? snapshot.workIQSwitch : null;
    } catch { state.connected = false; state.hookReady = false; tabObserved = {}; state.conversation = null; state.newChat = null; state.workIQSwitch = null; delete builds.tab; }
    refreshOutdated();
    refreshConversation();
    refreshObserved();
    render();
  }
  // The active Copilot tab says when it changed (Work IQ switched, a reply
  // arrived), so the popup re-reads it at once instead of on its next poll.
  /** @type {ReturnType<typeof setTimeout> | null} */
  let rereadTimer = null;
  chrome.runtime.onMessage.addListener((message, sender) => {
    if (sender.id !== chrome.runtime.id || sender.tab?.id === undefined || sender.tab.id !== activeTabId) return;
    if (message?.type !== "M365_EXTENDER_TAB_CHANGED" && message?.type !== "M365_EXTENDER_TAB") return;
    rereadTimer ??= setTimeout(() => { rereadTimer = null; readTab(); }, 30);
  });
  readTab();
  checkWorker();
  // Popup only: a fallback in case a change notice is missed.
  setInterval(readTab, 1500);
  render();
})();
