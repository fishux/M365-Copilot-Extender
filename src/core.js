// @ts-check
/* Shared, dependency-free protocol helpers. */
(() => {
  "use strict";
  // The model list lives in src/models.json; the build inlines it. The entry
  // marked "default" is the fixed default for every chat without a selection.
  /** @type {readonly Model[]} */
  const MODELS = Object.freeze(globalThis.M365ExtenderModels.map(model => Object.freeze({ ...model })));
  const DEFAULT_MODEL = MODELS.find(model => model.default) || MODELS[0];
  const DEFAULT_TONE = DEFAULT_MODEL.tone;
  // Build id shared by every bundle ("source" when run unbundled, as in tests).
  const BUILD = typeof globalThis.M365ExtenderBuild === "string" ? globalThis.M365ExtenderBuild : "source";
  // Saved per-chat selections and readings beyond this many (oldest first) are dropped.
  const MAX_SAVED_CONVERSATIONS = 2000;
  // Tones match case-insensitively: Copilot's web client sends "Magic" while
  // other clients send "magic", and both are accepted by the service.
  /** @param {unknown} tone @returns {Model | undefined} */
  const modelFor = tone => typeof tone === "string" ? MODELS.find(model => model.tone.toLowerCase() === tone.toLowerCase()) : undefined;
  /**
   * The model Copilot's own menu asked for: its tone, or a Work IQ tone such as
   * Gpt_6_Sol_Chat, which the menu sends for GPT-6 Sol.
   * @param {unknown} tone @returns {Model | undefined}
   */
  const nativeModelFor = tone => modelFor(tone) || (typeof tone === "string"
    ? MODELS.find(model => model.workIQTone?.toLowerCase() === tone.toLowerCase()) : undefined);
  // A tone as Copilot's menu sent it, kept only to notice the menu changing.
  const safeMenuTone = value => typeof value === "string" && /^[A-Za-z0-9_]{1,64}$/.test(value) ? value.toLowerCase() : null;
  const isRecord = value => value !== null && typeof value === "object" && !Array.isArray(value);
  const count = value => Number.isSafeInteger(value) && value >= 0 ? value : null;
  // Work IQ connections carry the plain "officeweb" scenario instead of a paid/included one.
  const SCENARIOS = Object.freeze(["OfficeWebPaidCopilot", "OfficeWebIncludedCopilot", "officeweb"]);
  const safeScenario = value => SCENARIOS.includes(value) ? value : "Unknown";
  const RS = "\x1e";
  const CONVERSATION_ID = /^[0-9a-f][0-9a-f-]{15,63}$/i;
  const safeConversationId = value => typeof value === "string" && CONVERSATION_ID.test(value) ? value.toLowerCase() : null;
  // Toolbar icon thresholds for the selected model's lowest remaining allowance.
  const ALLOWANCE_LEVELS = Object.freeze({ warn: 20, critical: 10 });

  /** @param {number | null} remaining @returns {"normal" | "warn" | "critical"} */
  function allowanceLevel(remaining) {
    if (remaining === null) return "normal";
    if (remaining <= ALLOWANCE_LEVELS.critical) return "critical";
    return remaining <= ALLOWANCE_LEVELS.warn ? "warn" : "normal";
  }

  /** Keep only the newest entries of a saved per-conversation map. */
  const newest = entries => Object.fromEntries(Object.entries(entries)
    .sort(([, a], [, b]) => (b?.at || 0) - (a?.at || 0)).slice(0, MAX_SAVED_CONVERSATIONS));

  /** Conversation shown in a Copilot page path, e.g. /chat/conversation/<id>. */
  function conversationFromPath(pathname) {
    const match = /\/chat\/conversation\/([^/?#]+)/i.exec(typeof pathname === "string" ? pathname : "");
    return match ? safeConversationId(match[1]) : null;
  }

  function timeRemaining(timeLeft) {
    if (timeLeft <= 0) return "Passed";
    if (timeLeft < 3_600_000) return "<1h";
    if (timeLeft < 172_800_000) return `${Math.ceil(timeLeft / 3_600_000)}h`;
    return `${Math.ceil(timeLeft / 86_400_000)}d`;
  }

  function parseExpiry(value) {
    if (typeof value !== "string" || value.length > 40 ||
        !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,7})?(?:Z|[+-]\d{2}:\d{2})$/.test(value)) return null;
    const [year, month, day] = value.slice(0, 10).split("-").map(Number);
    if (month < 1 || month > 12 || day < 1 || day > new Date(Date.UTC(year, month, 0)).getUTCDate()) return null;
    const timestamp = Date.parse(value);
    return Number.isFinite(timestamp) ? new Date(timestamp).toISOString() : null;
  }

  function conversationView(conversation, expiresAt, now = Date.now()) {
    const used = count(conversation?.used), limit = count(conversation?.limit);
    const known = used !== null && limit !== null;
    const expiry = parseExpiry(expiresAt);
    const timeLeft = expiry ? Date.parse(expiry) - now : null;
    const shortDate = expiry ? new Date(expiry).toLocaleDateString(undefined, { day: "numeric", month: "short" }) : "";
    return {
      capacity: known ? `${used} / ${limit} messages` : "Awaiting reply",
      capacityTitle: known ? `${Math.max(0, limit - used)} messages remaining in this conversation. Separate from model usage allowances.` : "Copilot has not reported conversation capacity.",
      used, limit,
      percent: known && limit > 0 ? Math.min(100, used / limit * 100) : null,
      nearLimit: known && (limit === 0 || used / limit >= 0.9),
      expiry,
      // Under a day left (or already passed): worth saving anything needed from the chat.
      expiresSoon: timeLeft !== null && timeLeft < 86_400_000,
      expiryText: timeLeft !== null ? `${shortDate} · ${timeRemaining(timeLeft)}` : "Not reported",
      expiryTitle: expiry ? `${new Date(expiry).toLocaleString()} — server-reported conversation expiry; not a guaranteed data deletion date.` : "Copilot has not reported a conversation expiry time."
    };
  }

  function connectionInfo(rawURL) {
    try {
      const url = new URL(rawURL);
      if (url.protocol !== "wss:" || url.hostname !== "substrate.office.com" ||
          !/^\/m365Copilot\/Chathub\//i.test(url.pathname)) return null;
      // Never return full URLs: they may contain access tokens and account IDs.
      // ConversationId is a client-generated UUID that Copilot reuses for every
      // turn of one conversation; it is not an account identifier.
      const param = name => [...url.searchParams].find(([key]) => key.toLowerCase() === name)?.[1];
      // Copilot's Work IQ switch opens the chat with agent=work (agent=web when off).
      return { scenario: safeScenario(param("scenario")), conversationId: safeConversationId(param("conversationid")),
        workIQ: param("agent")?.toLowerCase() === "work" };
    } catch { return null; }
  }

  function isChat(frame) {
    return isRecord(frame) && [1, 4].includes(frame.type) && frame.target === "chat" &&
      Array.isArray(frame.arguments) && isRecord(frame.arguments[0]);
  }

  // With Work IQ on, Copilot attaches its built-in agent to every chat request.
  const WORK_IQ_AGENT = "bizchat-as-gpt-scenario";
  const usesWorkIQ = request => Array.isArray(request?.gpts) && request.gpts.some(gpt => gpt?.id === WORK_IQ_AGENT);

  /**
   * The model a request actually uses and the tone sent for it. The Work IQ
   * agent ignores the *_Reasoning tones and falls back to GPT-5, so Work IQ
   * requests send the model's workIQTone; a model without one uses the default.
   * @returns {{ model: Model, tone: string } | null}
   */
  function requestFor(tone, workIQ = false) {
    const model = modelFor(tone);
    if (!model) return null;
    if (!workIQ) return { model, tone: model.tone };
    const used = model.workIQTone ? model : DEFAULT_MODEL;
    return used.workIQTone ? { model: used, tone: used.workIQTone } : null;
  }

  function parseRecords(data) {
    if (typeof data !== "string") return [];
    return data.split(RS).flatMap(part => {
      try { const frame = JSON.parse(part); return isRecord(frame) ? [frame] : []; }
      catch { return []; }
    });
  }

  // Parses once and reports how many chat records were seen, so callers need
  // not re-parse a (possibly large) prompt payload to detect chat requests.
  // `tones` lists the model applied to each rewritten record; `workIQ` is true
  // when any chat record was a Work IQ request. `tone` may be a function of the
  // tone Copilot's own menu put in the record.
  function rewrite(data, tone, workIQ = false) {
    const tones = [];
    let chats = 0, work = false;
    if (typeof data !== "string") return { data, tones, chats, workIQ: work };
    const parts = data.split(RS).map(part => {
      try {
        const frame = JSON.parse(part);
        if (!isChat(frame)) return part;
        chats++;
        const isWorkIQ = workIQ || usesWorkIQ(frame.arguments[0]);
        work ||= isWorkIQ;
        const current = frame.arguments[0].tone;
        const request = requestFor(typeof tone === "function" ? tone(current) : tone, isWorkIQ);
        if (!request) return part;
        tones.push(request.model.tone);
        // Leave an equivalent tone byte-identical, whatever its casing.
        if (typeof current === "string" && current.toLowerCase() === request.tone.toLowerCase()) return part;
        frame.arguments[0].tone = request.tone;
        return JSON.stringify(frame);
      } catch { return part; }
    });
    return { data: tones.length ? parts.join(RS) : data, tones, chats, workIQ: work };
  }

  function parseMetering(raw) {
    if (!isRecord(raw)) return {};
    const metering = {};
    for (const [key, value] of Object.entries(raw).slice(0, 100)) {
      // Only budget identifiers and numeric remaining allowances cross the bridge.
      if (!/^[A-Za-z][A-Za-z0-9_]{0,79}$/.test(key)) continue;
      const remaining = count(value?.remainingAllowance);
      if (remaining !== null) metering[key] = remaining;
    }
    return metering;
  }

  /**
   * A model's daily and weekly entries in a map keyed by metering key: the
   * allowances themselves, or when each was last reported.
   * GPT-6.1 Sol's and GPT-6.2 Sol's keys are documented. Other model-specific
   * prefixes are only recognized if the server actually supplies them; they are
   * never invented. No totals or reset schedules are inferred from a budget name.
   */
  function budgetEntries(tone, record) {
    const model = modelFor(tone);
    if (!model?.budgetPrefix) return null;
    const normalize = key => key.replaceAll("_", "").toLowerCase();
    const entries = Object.entries(record || {});
    const read = suffix => {
      const entry = entries.find(([key]) => normalize(key) === normalize(model.budgetPrefix + suffix));
      return entry ? count(entry[1]) : null;
    };
    const daily = read("Daily"), weekly = read("Weekly");
    return daily === null && weekly === null ? null : { daily, weekly };
  }

  const allowanceFor = (tone, metering) => budgetEntries(tone, metering);

  /** When a model's allowance was last reported (ms), or null if unknown. */
  function allowanceAt(tone, meteringAt) {
    const times = budgetEntries(tone, meteringAt);
    const known = times ? [times.daily, times.weekly].filter(time => time !== null) : [];
    return known.length ? Math.max(...known) : null;
  }

  /**
   * When each metering key was last reported. Saved data from before per-key
   * times uses the one reading time it had.
   * @param {unknown} raw @param {Record<string, number>} metering @param {number} fallback
   */
  function meteringTimes(raw, metering, fallback) {
    const times = {};
    const known = /** @type {Record<string, unknown>} */ (isRecord(raw) ? raw : {});
    for (const key of Object.keys(metering)) {
      const time = count(known[key]);
      times[key] = time && time <= fallback ? time : fallback;
    }
    return times;
  }

  /** Lowest reported allowance for a model, or null when none is known. */
  function lowestAllowance(tone, metering) {
    const quota = allowanceFor(tone, metering);
    const values = quota ? [quota.daily, quota.weekly].filter(value => value !== null) : [];
    return values.length ? Math.min(...values) : null;
  }

  const allowedOrigins = ["DeepLeo", "BotConnection", "3PDeclarativeAgent", "CodeGenerator"];
  const allowedResults = ["Success", "OutOfCredits", "Throttled", "ForbiddenRequest", "InternalError", "NotFound"];
  function readMetadata(frame) {
    const candidates = [];
    if (frame.type === 2 && isRecord(frame.item)) candidates.push({ value: frame.item, final: true });
    if (frame.type === 1 && frame.target === "update" && Array.isArray(frame.arguments)) {
      for (const value of frame.arguments) if (isRecord(value)) candidates.push({ value, final: false });
    }
    return candidates.flatMap(({ value, final }) => {
      const output = {};
      const expiresAt = parseExpiry(value.conversationExpiryTime);
      if (expiresAt) output.expiresAt = expiresAt;
      if (isRecord(value.throttling)) {
        if (isRecord(value.throttling.metering)) {
          output.metering = parseMetering(value.throttling.metering);
        }
        const used = count(value.throttling.numUserMessagesInConversation);
        const limit = count(value.throttling.maxNumUserMessagesInConversation);
        if (used !== null && limit !== null) output.conversation = { used, limit };
      }
      if (allowedResults.includes(value.result?.value)) output.result = value.result.value;
      else if (typeof value.result?.value === "string") output.result = "Other";
      for (const message of Array.isArray(value.messages) ? value.messages : []) {
        if (message?.author === "bot" && allowedOrigins.includes(message.contentOrigin)) output.origin = message.contentOrigin;
      }
      if (Object.keys(output).length === 0) return [];
      return [{ ...output, final }];
    });
  }

  globalThis.M365ExtenderCore = Object.freeze({ MODELS, DEFAULT_TONE, BUILD, newest, modelFor, nativeModelFor, safeMenuTone, connectionInfo, safeScenario,
    safeConversationId, conversationFromPath, ALLOWANCE_LEVELS, allowanceLevel, lowestAllowance,
    isChat, usesWorkIQ, requestFor, parseRecords, rewrite, parseMetering, allowanceFor, allowanceAt, meteringTimes, readMetadata, count, parseExpiry, conversationView,
    allowedOrigins: Object.freeze(allowedOrigins), allowedResults: Object.freeze([...allowedResults, "Other"]) });
})();
