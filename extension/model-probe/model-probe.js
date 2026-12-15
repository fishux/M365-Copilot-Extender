/* M365 Copilot model probe. Not loaded by the extension; see model-probe/README.md.
 *
 * Run in DevTools on https://copilot.cloud.microsoft (with the extension turned
 * off). It records what Copilot itself sends and receives for each chat turn:
 * the model's tone, Work IQ, scenario, the reply's self-identification, result
 * codes and allowance (metering) keys. Then `probe.report()` prints a summary
 * and a suggested src/models.json entry, and `copy(probe.json())` copies it all.
 *
 * Nothing leaves the page. Turns are kept in this tab's localStorage (no URLs,
 * tokens or conversation IDs) so a reload loses nothing: paste the probe again.
 */
(() => {
  "use strict";
  const STORE = "copilotModelProbe.v1";
  const RS = "\x1e";
  const PROMPT = "Reply in one line only: your exact model name and version, and your training data cutoff (month and year). No other text.";
  const EXTENSION_CHANNEL = "m365-copilot-extender-v1";

  if (window.probe?.installed) { console.info("[probe] already installed. probe.help() lists commands."); return; }

  /** @type {{ turns: any[], menus: any[], labels: Record<string, string>, lastMetering: Record<string, number> }} */
  let db = { turns: [], menus: [], labels: {}, lastMetering: {} };
  try { db = { ...db, ...JSON.parse(localStorage.getItem(STORE) || "{}") }; } catch { /* fresh start */ }
  const save = () => { try { localStorage.setItem(STORE, JSON.stringify(db)); } catch { /* storage full or blocked */ } };

  const isRecord = value => value !== null && typeof value === "object" && !Array.isArray(value);
  const clip = (text, max = 400) => typeof text === "string" ? (text.length > max ? text.slice(0, max) + "…" : text) : null;
  const log = (...args) => console.log("%c[probe]", "color:#0a7;font-weight:bold", ...args);
  const warn = (...args) => console.warn("[probe]", ...args);

  function parse(data) {
    if (typeof data !== "string") return [];
    return data.split(RS).flatMap(part => { try { const value = JSON.parse(part); return isRecord(value) ? [value] : []; } catch { return []; } });
  }

  /** Only the parts of a socket URL that matter; never the URL itself (it carries tokens). */
  function socketInfo(rawURL) {
    try {
      const url = new URL(rawURL);
      const param = name => [...url.searchParams].find(([key]) => key.toLowerCase() === name)?.[1] ?? null;
      const transport = /\/Chathub\//i.test(url.pathname) ? "Chathub" : /\/conversation\/session\/ws/i.test(url.pathname) ? "StreamHub" : null;
      return transport && { transport, scenario: param("scenario"), agent: param("agent") };
    } catch { return null; }
  }

  /** Copilot's model button as shown now (best effort: Copilot's markup isn't documented). */
  function menuLabel() {
    const pattern = /\b(GPT|Claude|Gemini|Auto|Sol|Astra|Opus|Sonnet|Think|o\d)\b/i;
    for (const element of document.querySelectorAll('button[aria-haspopup], [role="combobox"], button[aria-expanded]')) {
      const text = (element.textContent || element.getAttribute("aria-label") || "").trim().replace(/\s+/g, " ");
      if (text && text.length <= 40 && pattern.test(text)) return text;
    }
    return null;
  }

  const extensionSeen = { active: false };
  window.addEventListener("message", event => {
    const message = event.data;
    if (event.source !== window || message?.channel !== EXTENSION_CHANNEL || message.direction !== "from-page") return;
    if (!extensionSeen.active) warn("M365 Copilot Extender is running on this page. It replaces the tone Copilot sends, so replies come from the extension's model. Turn it off in chrome://extensions, reload, and paste the probe again.");
    extensionSeen.active = true;
    const latest = db.turns.at(-1);
    if (message.kind === "applied" && latest && !latest.done) latest.rewrittenTo = message.tone;
  });
  window.postMessage({ channel: EXTENSION_CHANNEL, direction: "to-page", kind: "hello" }, location.origin);

  /** socket -> its current turn */
  const turns = new WeakMap();
  const listening = new WeakSet();

  function onMessage(socket, event) {
    const turn = turns.get(socket);
    if (!turn) return;
    for (const frame of parse(event.data)) {
      if (frame.type === 3 && typeof frame.error === "string") turn.error = clip(frame.error, 200);
      walk(frame, turn, 0);
    }
    save();
  }

  /** Collects bot text, message types, result codes and metering from any reply shape. */
  function walk(value, turn, depth) {
    if (depth > 8 || value === null || typeof value !== "object") return;
    if (Array.isArray(value)) { for (const item of value) walk(item, turn, depth + 1); return; }
    if (isRecord(value.throttling?.metering)) {
      const metering = {};
      for (const [key, entry] of Object.entries(value.throttling.metering)) {
        if (Number.isFinite(entry?.remainingAllowance)) metering[key] = entry.remainingAllowance;
      }
      turn.metering = metering;
    }
    if (typeof value.result?.value === "string") {
      turn.result = value.result.value;
      if (typeof value.result.message === "string" && value.result.value !== "Success") turn.resultMessage = clip(value.result.message, 200);
      if (typeof value.result.error === "string") turn.resultError = clip(value.result.error, 200);
    }
    if (value.author === "bot") {
      const type = value.messageType || "(answer)";
      if (!turn.messageTypes.includes(type)) turn.messageTypes.push(type);
      if (value.contentOrigin && !turn.origins.includes(value.contentOrigin)) turn.origins.push(value.contentOrigin);
      if (!value.messageType && typeof value.text === "string" && value.text.length >= (turn.answer?.length || 0)) turn.answer = clip(value.text, 600);
    }
    for (const child of Object.values(value)) if (child && typeof child === "object") walk(child, turn, depth + 1);
  }

  function chatRequest(frame) {
    // Chathub: SignalR invocation with arguments[0]. StreamHub: chatStreamRequest.
    if ([1, 4].includes(frame.type) && frame.target === "chat" && isRecord(frame.arguments?.[0])) return frame.arguments[0];
    if (isRecord(frame.chatStreamRequest)) return frame.chatStreamRequest;
    return null;
  }

  const nativeSend = WebSocket.prototype.send;
  WebSocket.prototype.send = function (data) {
    try {
      const info = socketInfo(this.url);
      if (info) {
        for (const frame of parse(data)) {
          const request = chatRequest(frame);
          if (!request) continue;
          const gpts = Array.isArray(request.gpts) ? request.gpts.map(gpt => gpt?.id).filter(Boolean) : [];
          const prompt = request.message?.text ?? request.text ?? null;
          const turn = {
            at: new Date().toISOString(),
            tone: typeof request.tone === "string" ? request.tone : null,
            workIQ: gpts.includes("bizchat-as-gpt-scenario") || info.agent?.toLowerCase() === "work",
            transport: info.transport, scenario: info.scenario, agent: info.agent, gpts,
            menuLabel: menuLabel(),
            isProbePrompt: typeof prompt === "string" && prompt.trim() === PROMPT,
            meteringBefore: { ...db.lastMetering },
            answer: null, messageTypes: [], origins: [], result: null, metering: null
          };
          db.turns.push(turn);
          turns.set(this, turn);
          if (!listening.has(this)) {
            listening.add(this);
            this.addEventListener("message", event => onMessage(this, event));
            this.addEventListener("close", () => finish(turn));
          }
          log(`sent ${turn.tone ?? "(no tone)"}${turn.workIQ ? " with Work IQ" : ""} on ${turn.transport}/${turn.scenario ?? "?"}` +
            (turn.menuLabel ? ` · menu shows "${turn.menuLabel}"` : ""));
          save();
        }
      }
    } catch (error) { warn("couldn't read a request:", error); }
    return nativeSend.call(this, data);
  };

  function finish(turn) {
    if (turn.done) return;
    turn.done = true;
    if (turn.metering) db.lastMetering = { ...db.lastMetering, ...turn.metering };
    save();
    log(`reply for ${turn.tone}: ${turn.result ?? "?"} · "${turn.answer ?? "(no text)"}"`);
  }
  // A Chathub socket may stay open; also settle a turn when its final result arrives.
  setInterval(() => { for (const turn of db.turns) if (!turn.done && turn.result) finish(turn); }, 1000);

  /** Badge guess: "GPT-6.2 Sol" -> "6.2S", "Claude Opus 5" -> "5O". */
  function badgeFor(label) {
    const version = /\d+(?:\.\d+)?/.exec(label || "")?.[0] || "";
    const words = (label || "").replace(/^[^\d]*\d+(?:\.\d+)?/, "").trim().split(/\s+/).filter(Boolean);
    const brand = version ? "" : (label || "?").slice(0, 2);
    return (brand + version + words.map(word => word[0].toUpperCase()).join("")).slice(0, 4);
  }

  /** Allowance keys this model spent: Daily keys that dropped across one of its turns. */
  function budgetPrefixFor(modelTurns) {
    const counts = {};
    for (const turn of modelTurns) {
      if (!turn.metering) continue;
      for (const [key, value] of Object.entries(turn.metering)) {
        const before = turn.meteringBefore?.[key];
        if (/Daily$/.test(key) && Number.isFinite(before) && value < before) counts[key] = (counts[key] || 0) + 1;
      }
    }
    const best = Object.entries(counts).sort((a, b) => b[1] - a[1])[0];
    return best ? best[0].replace(/Daily$/, "") : null;
  }

  const cutoffOf = text => /\b(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\.?\s+(20\d\d)\b/i.exec(text || "")?.slice(1).join(" ") ||
    /\b(20\d\d)\b/.exec(text || "")?.[1] || null;
  const looksLikeFallback = text => /\bGPT-?[45](?![.\d])|\bGPT-?4o?\b|\b2024\b|\b2023\b/i.test(text || "");

  function summarize(turnsForModel) {
    const pick = workIQ => {
      const list = turnsForModel.filter(turn => turn.workIQ === workIQ);
      const best = list.filter(turn => turn.isProbePrompt).at(-1) || list.at(-1);
      if (!best) return null;
      return { turns: list.length, scenario: best.scenario, transport: best.transport, result: best.result,
        resultMessage: best.resultMessage || best.resultError || best.error || null, answer: best.answer,
        cutoff: cutoffOf(best.answer), possibleFallback: looksLikeFallback(best.answer),
        reasoning: best.messageTypes.some(type => /reason|think|chainofthought/i.test(type)), messageTypes: best.messageTypes,
        origins: best.origins, menuLabel: best.menuLabel, rewrittenByExtensionTo: best.rewrittenTo || null };
    };
    return { off: pick(false), on: pick(true) };
  }

  function verdict(sides) {
    const { off, on } = sides;
    if (!on) return "untested: send the probe prompt in a new chat with Work IQ on";
    if (on.rewrittenByExtensionTo || off?.rewrittenByExtensionTo) return "invalid: the extension rewrote the tone; turn it off and retest";
    if (on.result && on.result !== "Success") return `no: Work IQ turn returned ${on.result}`;
    if (on.possibleFallback && !off?.possibleFallback) return "no (likely): with Work IQ it identifies as an older model";
    if (off && on.cutoff && off.cutoff && on.cutoff !== off.cutoff) return `check: cutoff differs (off ${off.cutoff}, on ${on.cutoff})`;
    if (!off) return "probably: worked with Work IQ, but untested without it to compare";
    return "yes: same tone, answers the same with and without Work IQ";
  }

  function build() {
    const byTone = {};
    for (const turn of db.turns) if (turn.tone) (byTone[turn.tone] ||= []).push(turn);
    const models = Object.entries(byTone).map(([tone, list]) => {
      const sides = summarize(list);
      const label = db.labels[tone] || list.map(turn => turn.menuLabel).filter(Boolean).at(-1) || tone.replace(/_/g, " ");
      const budgetPrefix = budgetPrefixFor(list);
      return {
        tone, label, workIQ: verdict(sides), workIQ_off: sides.off, workIQ_on: sides.on,
        sameToneWithWorkIQ: !!(sides.on && sides.off),
        suggestedEntry: { tone, label, badge: badgeFor(label), budgetPrefix }
      };
    });
    const allKeys = {};
    for (const turn of db.turns) for (const [key, value] of Object.entries(turn.metering || {})) allKeys[key] = value;
    return { probeVersion: 1, capturedAt: new Date().toISOString(), extensionWasActive: extensionSeen.active,
      models, menus: db.menus, latestMeteringKeys: allKeys, turnCount: db.turns.length };
  }

  const probe = {
    installed: true,
    PROMPT,
    help() {
      console.log([
        "probe.prompt()            print the probe prompt to send (or: copy(probe.PROMPT))",
        "probe.menu()              with Copilot's model menu OPEN, record every model it lists",
        "probe.label(tone, name)   set the display name for a tone, e.g. probe.label('Gpt_7_Sol_Reasoning', 'GPT-7 Sol')",
        "probe.report()            print the summary and suggested models.json entries",
        "copy(probe.json())        copy the full report to paste into Claude or the repo",
        "probe.reset()             forget every recorded turn"
      ].join("\n"));
    },
    prompt() { console.log(PROMPT); return PROMPT; },
    menu() {
      const items = [...document.querySelectorAll('[role="menuitem"], [role="menuitemradio"], [role="option"], [role="menuitemcheckbox"]')]
        .filter(element => element.offsetParent !== null)
        .map(element => ({ text: (element.textContent || "").trim().replace(/\s+/g, " ").slice(0, 120),
          selected: ["true"].includes(element.getAttribute("aria-checked") || element.getAttribute("aria-selected") || ""),
          disabled: element.getAttribute("aria-disabled") === "true" }))
        .filter(item => item.text);
      if (!items.length) { warn("no open menu found. Open Copilot's model menu first, then run probe.menu() (DevTools can close menus when focused: try typing it, clicking the page to open the menu, then pressing Enter in the console)."); return []; }
      db.menus.push({ at: new Date().toISOString(), items });
      save();
      console.table(items);
      return items;
    },
    label(tone, name) { db.labels[tone] = String(name); save(); log(`${tone} → "${name}"`); },
    report() {
      const report = build();
      if (report.extensionWasActive) warn("The extension was active: replies may not be from the tone Copilot chose.");
      if (!report.models.length) { warn("nothing recorded yet. Pick a model in Copilot and send probe.PROMPT."); return report; }
      console.table(report.models.map(model => ({
        tone: model.tone, label: model.label,
        "answer (Work IQ off)": model.workIQ_off?.answer ?? "—",
        "answer (Work IQ on)": model.workIQ_on?.answer ?? "—",
        "works with Work IQ": model.workIQ,
        budgetPrefix: model.suggestedEntry.budgetPrefix ?? "none seen"
      })));
      log("Suggested src/models.json entries (check label and badge):\n" +
        report.models.map(model => "  " + JSON.stringify(model.suggestedEntry)).join(",\n"));
      if (Object.keys(report.latestMeteringKeys).length) log("Allowance keys in the latest replies:", report.latestMeteringKeys);
      log("Run copy(probe.json()) to copy the full report.");
      return report;
    },
    json() { return JSON.stringify(build(), null, 2); },
    reset() { db = { turns: [], menus: [], labels: {}, lastMetering: {} }; save(); log("cleared."); }
  };
  Object.defineProperty(window, "probe", { value: probe, configurable: true });
  log(`installed (${db.turns.length} earlier turn(s) kept). Send this prompt for each model, with Work IQ off and on:\n\n${PROMPT}\n\nprobe.help() lists commands.`);
})();
