// @ts-check
/* Background service worker: toolbar badge, title and icon colour, and
   clearing settings older versions left behind. It makes no network requests
   and reads no page content. */
(() => {
  "use strict";
  const core = globalThis.M365ExtenderCore;
  const TITLE = "M365 Copilot Extender";
  const BADGE_COLORS = { normal: "#6254d9", warn: "#e07b16", critical: "#d93025" };
  // Same artwork as icons/source.svg, recoloured when an allowance runs low.
  const GRADIENTS = { warn: ["#f7a94f", "#d9690f"], critical: ["#f2665c", "#c5221f"] };
  const DEFAULT_ICON = { 16: "icons/icon16.png", 32: "icons/icon32.png" };
  /** @type {Partial<Record<"warn" | "critical", Record<number, ImageData>>>} */
  const icons = {};
  const DEFAULT_MODEL = /** @type {Model} */ (core.modelFor(core.DEFAULT_TONE));

  /** @param {"warn" | "critical"} level @param {number} size */
  function drawIcon(level, size) {
    const canvas = new OffscreenCanvas(size, size);
    const context = /** @type {OffscreenCanvasRenderingContext2D} */ (canvas.getContext("2d"));
    context.scale(size / 128, size / 128);
    const gradient = context.createLinearGradient(4, 4, 124, 124);
    gradient.addColorStop(0, GRADIENTS[level][0]);
    gradient.addColorStop(1, GRADIENTS[level][1]);
    context.fillStyle = gradient;
    context.beginPath();
    context.roundRect(4, 4, 120, 120, 32);
    context.fill();
    context.strokeStyle = "#fff";
    context.lineWidth = 6;
    context.lineCap = "round";
    context.stroke(new Path2D("M64 28v72M28 64h72M38.5 38.5l51 51M38.5 89.5l51-51"));
    context.fillStyle = "#fff";
    context.beginPath();
    context.arc(64, 64, 16, 0, Math.PI * 2);
    context.fill();
    return context.getImageData(0, 0, size, size);
  }

  /** @param {"warn" | "critical"} level */
  const iconFor = level => (icons[level] ??= { 16: drawIcon(level, 16), 32: drawIcon(level, 32) });

  // Text the tab sent for its model, if it is short plain text.
  const shown = (value, max) => typeof value === "string" && value.length <= max && /^[\w .·()+-]+$/.test(value) ? value : null;

  /**
   * The tab's own badge text and name win over this worker's model list, which
   * stays on the version loaded until the extension is reloaded.
   * @param {string} tone @param {number | null} remaining @param {boolean} [workIQ] @param {unknown} [badge] @param {unknown} [label]
   */
  function badgeView(tone, remaining, workIQ = false, badge = undefined, label = undefined) {
    const known = core.modelFor(tone) || DEFAULT_MODEL;
    const model = { badge: shown(badge, 4) ?? known.badge, label: shown(label, 40) ?? known.label };
    const left = remaining === null ? "" : ` · ${remaining} message${remaining === 1 ? "" : "s"} left`;
    // A Work IQ chat adds "W" to the badge: "6.2W", or "62SW" where the dot has to go.
    return { text: core.badgeText(model.badge, workIQ), level: core.allowanceLevel(remaining),
      title: `${TITLE} — ${model.label}${workIQ ? " · Work IQ" : ""}${left}` };
  }
  /** Shown when no Copilot tab has reported: globally, and on a tab that navigates. */
  const DEFAULT_VIEW = { text: DEFAULT_MODEL.badge, level: /** @type {AllowanceLevel} */ ("normal"), title: `${TITLE} — Default: ${DEFAULT_MODEL.label}` };

  /**
   * Set the badge, title and icon for one tab, or for every tab without its own
   * when tabId is omitted. A null text makes a tab show the global badge again.
   * @param {{ text: string | null, level: AllowanceLevel, title: string }} view @param {number} [tabId]
   */
  function apply(view, tabId) {
    return Promise.all([
      chrome.action.setBadgeText({ tabId, text: /** @type {any} */ (view.text) }),
      chrome.action.setBadgeBackgroundColor({ tabId, color: BADGE_COLORS[view.level] }),
      chrome.action.setTitle({ tabId, title: view.title }),
      chrome.action.setIcon(view.level === "normal" ? { tabId, path: DEFAULT_ICON } : { tabId, imageData: iconFor(view.level) })
    ]);
  }

  chrome.runtime.onMessage.addListener((message, sender, respond) => {
    const tabId = sender.tab?.id;
    if (sender.id !== chrome.runtime.id) return;
    // The popup asks which build this worker runs, to spot a worker left on old code.
    if (message?.type === "M365_EXTENDER_BUILD" && !sender.tab) { respond({ build: core.BUILD }); return; }
    if (message?.type !== "M365_EXTENDER_TAB" || typeof tabId !== "number") return;
    apply(badgeView(message.tone, core.count(message.remaining), message.workIQ === true, message.badge, message.label), tabId).catch(() => { /* Tab closed. */ });
  });
  chrome.tabs.onUpdated.addListener((tabId, info) => {
    // Leaving Copilot (or reloading) returns the tab to the default badge.
    if (info.status === "loading") apply({ ...DEFAULT_VIEW, text: null }, tabId).catch(() => { /* Tab closed. */ });
  });
  // Settings older versions saved and nothing reads any more: the saved default
  // and in-page switch (before 0.3), and the Work IQ checkbox (0.5.0).
  const LEGACY_KEYS = ["selectedTone", "inPageEnabled", "workIQOff"];
  /**
   * On every install or update, drop those, and chats saved on a model that is no
   * longer offered (such as GPT-6 Sol or Auto): they already use the default.
   */
  async function clearLegacy() {
    const { conversationTones } = await chrome.storage.local.get("conversationTones");
    const saved = conversationTones && typeof conversationTones === "object" ? conversationTones : {};
    const kept = Object.fromEntries(Object.entries(saved).filter(([, entry]) => core.modelFor(entry?.tone)));
    await chrome.storage.local.remove(LEGACY_KEYS);
    if (Object.keys(kept).length !== Object.keys(saved).length) await chrome.storage.local.set({ conversationTones: kept });
  }
  chrome.runtime.onInstalled?.addListener(() => { clearLegacy().catch(() => { /* Left as is; nothing reads it. */ }); });
  // The default model is fixed in models.json; per-chat selections arrive from tabs.
  Promise.all([apply(DEFAULT_VIEW), chrome.action.setBadgeTextColor({ color: "#ffffff" })]).catch(() => {});
})();
