// @ts-check
/* Toolbar popup UI. Never injected into Copilot. */
(() => {
  "use strict";
  const core = globalThis.M365ExtenderCore;
  const STALE_MS = 5 * 60 * 1000;
  const COPILOT_URL = "https://copilot.cloud.microsoft/chat";
  const REPO_URL = "https://github.com/fishux/M365-Copilot-Extender";
  const css = `
    :host { all: initial; color-scheme: light dark; --bg:#fbfaf6; --bar:#f1efe8; --line:#d8d5cc; --soft:#e2dfd6;
      --ink:#24292f; --muted:#57606a; --good:#1a7f37; --low:#9a6700; --critical:#cf222e; --accent:#0550ae;
      --hover:#eef1f5; --current:#e3eaf4; --warn-bg:#fff8e6; --warn-line:#e8cf8f;
      font:12px/20px ui-monospace,"SF Mono","Cascadia Mono",Consolas,Menlo,monospace; color:var(--ink); }
    * { box-sizing:border-box; } [hidden] { display:none !important; }
    button { font:inherit; color:inherit; }
    button:focus-visible, a:focus-visible, time:focus-visible { outline:2px solid var(--accent); outline-offset:-2px; border-radius:4px; }
    .card { width:340px; background:var(--bg); }
    .header { display:flex; justify-content:space-between; align-items:center; padding:8px 14px; background:var(--bar); border-bottom:1px solid var(--line); }
    .brand { color:var(--accent); text-decoration:none; } .author { color:var(--muted); }
    .version { margin-left:6px; font-size:10px; color:var(--accent); opacity:.55; cursor:default; }
    .body { padding:10px 14px 12px; display:flex; flex-direction:column; gap:12px; }
    .status { display:flex; align-items:flex-start; gap:8px; margin:0; }
    .dot { width:7px; height:7px; margin-top:7px; border-radius:50%; background:var(--muted); flex:none; }
    .dot.good { background:var(--good); } .dot.warn { background:var(--low); } .dot.critical { background:var(--critical); }
    .status.good { color:var(--good); } .status.warn { color:var(--low); } .status.critical { color:var(--critical); }
    .wiq { flex:none; margin-left:auto; color:var(--accent); font-size:11px; cursor:default; }
    .heading { display:flex; justify-content:space-between; gap:8px; margin:0; font:inherit; color:var(--muted); }
    .line { display:flex; align-items:center; min-height:20px; } .key { width:84px; flex:none; }
    .number { width:56px; text-align:right; font-weight:700; font-variant-numeric:tabular-nums; }
    .low { color:var(--low); } .critical { color:var(--critical); }
    .allowance-head { color:var(--muted); } .allowance-head .number { font-weight:400; }
    .allowance-model { width:128px; flex:none; display:flex; overflow:hidden; white-space:nowrap; color:var(--muted); }
    .allowance-row.current .allowance-model { color:var(--ink); }
    .at { width:64px; text-align:right; color:var(--muted); font-size:11px; font-variant-numeric:tabular-nums; }
    .allowance-row.stale .number { opacity:.7; } .allowance-row.stale .at { color:var(--low); }
    .note { margin:0; color:var(--muted); }
    .models { display:flex; flex-direction:column; margin:2px -6px 0; }
    .model-row { display:flex; align-items:center; border-radius:4px; }
    .model-row:hover { background:var(--hover); } .model-row.active { background:var(--current); }
    .pick { flex:1; min-width:0; display:flex; align-items:center; height:32px; padding:0 6px; border:0; background:none; text-align:left; cursor:pointer; font-size:13px; }
    .pick:disabled { cursor:default; } .models.locked .model-row:not(.active) { opacity:.6; }
    .models.locked .model-row:hover { background:none; } .models.locked .model-row.active:hover { background:var(--current); }
    .model-row.no-work-iq .pick { opacity:.5; }
    .wiq-toggle { flex:none; height:22px; margin-right:4px; padding:0 6px; border:1px solid var(--line); border-radius:4px; background:none; color:var(--muted); font-size:11px; cursor:pointer; }
    .wiq-toggle:hover:not(:disabled) { background:var(--hover); }
    .wiq-toggle[aria-pressed="true"] { border-color:var(--accent); color:var(--accent); background:var(--current); }
    .wiq-toggle:disabled { cursor:default; opacity:.45; } .wiq-toggle[aria-pressed="true"]:disabled { opacity:.8; }
    .mark { width:14px; flex:none; color:var(--good); }
    .badge { width:56px; flex:none; color:var(--accent); } .name { flex:1; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
    .tag { color:var(--muted); font-size:11px; } .tag.selected { color:var(--low); }
    .chip { height:24px; padding:0 8px; border:1px solid var(--line); border-radius:5px; background:none; cursor:pointer; font-size:11px; }
    .chip:hover { background:var(--hover); }
    .capacity-count { font-variant-numeric:tabular-nums; } .capacity-count.near-limit, .expiry-value.soon { color:var(--low); }
    .capacity-track { width:80px; height:8px; margin-right:8px; flex:none; border-radius:2px; background:var(--soft); overflow:hidden; position:relative; }
    .capacity-track::after { content:""; position:absolute; inset:0; background:repeating-linear-gradient(90deg,transparent 0 7px,var(--bg) 7px 8px); }
    .capacity-fill { height:100%; background:var(--ink); } .capacity-fill.near-limit { background:var(--low); }
    .box { padding:8px 10px; border-radius:6px; font-size:11px; line-height:17px; }
    .warning { margin:0; border:1px solid var(--warn-line); background:var(--warn-bg); color:var(--low); }
    .error { margin:0; color:var(--critical); }
    .open-copilot { display:flex; align-items:center; justify-content:center; height:34px; border:1px solid var(--line); border-radius:6px; color:var(--accent); text-decoration:none; }
    .open-copilot:hover { background:var(--hover); }
    .details { padding:8px 10px; border-radius:6px; background:var(--bar); }
    dl { margin:4px 0 0; } dl > div { display:flex; align-items:center; min-height:24px; border-bottom:1px dashed var(--line); }
    dt { width:84px; flex:none; color:var(--muted); } dd { margin:0; flex:1; min-width:0; overflow-wrap:anywhere; }
    .disclaimer { margin:8px 0 0; font-size:11px; line-height:17px; color:var(--muted); }
    .footer { display:flex; align-items:center; justify-content:space-between; padding-top:8px; border-top:1px solid var(--line); }
    .save-label { color:var(--muted); font-size:11px; }
    .toggle { display:flex; align-items:center; gap:6px; }
    @media(prefers-color-scheme:dark) { :host { --bg:#0d1117; --bar:#161b22; --line:#30363d; --soft:#21262d; --ink:#e6edf3; --muted:#8b949e;
      --good:#7ee787; --low:#f2cc60; --critical:#ff7b72; --accent:#79c0ff; --hover:#161e29; --current:#1f2937; --warn-bg:#19160d; --warn-line:#5c4a17; } }
    @media(prefers-reduced-motion:reduce) { * { transition:none !important; } }
  `;

  function mount(host, { onConversationSelect, onWorkIQToggle }) {
    const root = host.attachShadow({ mode: "open" });
    const style = document.createElement("style"); style.textContent = css; root.append(style);
    const card = document.createElement("section");
    card.className = "card";
    card.setAttribute("aria-label", "M365 Copilot Extender");
    // This template is static; server and saved values are set with textContent.
    card.innerHTML = `<header class="header"><span><a class="brand" href="${REPO_URL}" target="_blank" rel="noopener">copilot extender</a><span class="version" hidden></span></span><span class="author">fishux</span></header>
      <div class="body">
      <p class="status" role="status" aria-live="polite"><span class="dot"></span><span class="status-text">Waiting for Copilot</span><span class="wiq" title="Sent through Copilot's Work IQ agent, which can use your Teams, Outlook and SharePoint content" hidden>[work iq]</span></p>
      <p class="error" role="alert" hidden></p>
      <section class="usage" aria-label="Model usage allowances" hidden><h2 class="heading"><span class="usage-title"># allowance</span></h2>
      <div class="allowances" role="table" aria-label="Messages left per model"><div class="line allowance-head" role="row"><span class="allowance-model" role="columnheader"><span class="mark"></span>left</span><span class="number" role="columnheader">daily</span><span class="number" role="columnheader">weekly</span><span class="at" role="columnheader">at</span></div></div>
      <p class="note pending" hidden>Send a message to check your allowance.</p></section>
      <p class="warning box" hidden></p>
      <section aria-label="Models">
      <div class="models" role="radiogroup" aria-label="Model for this chat"></div></section>
      <section class="conversation-info" aria-label="This conversation" hidden><h2 class="heading"># chat</h2>
      <div class="line"><span class="key">model</span><span class="chat-model"></span></div>
      <div class="line"><span class="key">capacity</span><span class="capacity-track" role="meter" aria-label="Conversation messages used" aria-valuemin="0" hidden><span class="capacity-fill"></span></span><span class="capacity-count">Awaiting reply</span></div>
      <div class="line"><span class="key">expiry</span><time class="expiry-value" tabindex="0">Not reported</time></div></section>
      <section class="no-tab" hidden><p class="note">Readings come from the active Copilot tab.</p></section>
      <a class="open-copilot" href="${COPILOT_URL}" target="_blank" rel="noopener" hidden>open m365 copilot ↗</a>
      <section class="details" id="details" aria-label="Connection details" hidden><h2 class="heading"># connection</h2>
      <dl><div><dt>route</dt><dd class="route-value">Not observed</dd></div><div><dt>work iq</dt><dd class="work-iq">Not observed</dd></div><div><dt>request</dt><dd class="requested">Not observed</dd></div>
      <div><dt>response</dt><dd class="response">Not observed</dd></div><div><dt>origin</dt><dd class="origin">Not observed</dd></div></dl>
      <p class="disclaimer">Requests your selected model. Microsoft controls final routing; origin doesn't verify the backend model.</p></section>
      <footer class="footer"><span class="save-label">Loading saved choices…</span>
      <button type="button" class="chip toggle" aria-expanded="false" aria-controls="details">details <span class="arrow" aria-hidden="true">▾</span></button></footer>
      </div>`;
    // The version on disk, so it is clear which update this popup comes from.
    const version = (() => { try { return globalThis.chrome?.runtime?.getManifest?.()?.version; } catch { return undefined; } })();
    const versionText = /** @type {HTMLElement} */ (card.querySelector(".version"));
    if (typeof version === "string") {
      versionText.textContent = `v${version}`; versionText.hidden = false;
      versionText.title = `Version ${version} · build ${core.BUILD}`;
    }
    root.append(card);
    /** @type {(selector: string) => HTMLElement} */
    const find = selector => /** @type {HTMLElement} */ (card.querySelector(selector));
    /** @type {{ tone: string, row: HTMLElement, pick: HTMLButtonElement, mark: HTMLElement, tag: HTMLElement, wiq: HTMLButtonElement | null }[]} */
    const rows = [];
    for (const model of core.MODELS) {
      const row = document.createElement("div"); row.className = "model-row"; row.dataset.tone = model.tone;
      const pick = document.createElement("button"); pick.type = "button"; pick.className = "pick"; pick.setAttribute("role", "radio");
      const mark = document.createElement("span"); mark.className = "mark"; mark.setAttribute("aria-hidden", "true");
      const badge = document.createElement("span"); badge.className = "badge"; badge.textContent = `[${model.badge}]`;
      const name = document.createElement("span"); name.className = "name"; name.textContent = model.label;
      const tag = document.createElement("span"); tag.className = "tag";
      pick.append(mark, badge, name, tag);
      // Choosing a model keeps this chat on it until another is chosen.
      pick.addEventListener("click", () => onConversationSelect(model.tone));
      row.append(pick);
      // Models with a Work IQ version get a toggle to use it in a new chat.
      const wiq = model.workIQ ? document.createElement("button") : null;
      if (wiq) {
        wiq.type = "button"; wiq.className = "wiq-toggle"; wiq.textContent = "work iq";
        wiq.addEventListener("click", () => onWorkIQToggle(model.tone));
        row.append(wiq);
      }
      find(".models").append(row);
      rows.push({ tone: model.tone, row, pick, mark, tag, wiq });
    }
    // One allowance row per model with its own budget, so each model's counter
    // is read on its own line and never confused with another model's.
    /** @type {{ model: Model, row: HTMLElement, mark: HTMLElement, cells: Record<"daily" | "weekly", HTMLElement>, at: HTMLElement }[]} */
    const allowanceRows = [];
    for (const model of core.MODELS.filter(model => model.budgetPrefix)) {
      const row = document.createElement("div"); row.className = "line allowance-row"; row.dataset.tone = model.tone; row.setAttribute("role", "row"); row.hidden = true;
      const label = document.createElement("span"); label.className = "allowance-model"; label.setAttribute("role", "rowheader");
      const mark = document.createElement("span"); mark.className = "mark"; mark.setAttribute("aria-hidden", "true");
      label.append(mark, model.label);
      const cells = { daily: document.createElement("span"), weekly: document.createElement("span") };
      for (const [period, cell] of Object.entries(cells)) { cell.className = `number ${period}`; cell.setAttribute("role", "cell"); cell.textContent = "—"; }
      // Each budget has its own reading time: a reply may report only some budgets.
      const at = document.createElement("span"); at.className = "at"; at.setAttribute("role", "cell");
      row.append(label, cells.daily, cells.weekly, at);
      find(".allowances").append(row);
      allowanceRows.push({ model, row, mark, cells, at });
    }
    const toggle = find(".toggle");
    toggle.addEventListener("click", () => {
      const open = toggle.getAttribute("aria-expanded") !== "true";
      toggle.setAttribute("aria-expanded", String(open));
      find(".arrow").textContent = open ? "▴" : "▾";
      find(".details").hidden = !open;
      // Chrome caps popups at 600px, so the open drawer may need scrolling to.
      if (open) find(".details").scrollIntoView({ block: "nearest" });
    });
    function update(state) {
      const observed = state.observed || {};
      const connected = state.connected !== false;
      // A chat's own selection overrides the default; new chats start on the default.
      const tone = state.conversationTone || state.tone;
      const model = core.modelFor(tone);
      // An unsent new chat uses the Work IQ chosen here (the extension sets
      // Copilot's switch to match); a sent chat keeps what its requests used.
      const newChat = !state.conversation && state.newChat ? state.newChat : null;
      const workIQ = newChat ? newChat.workIQ === true : observed.workIQ === true;
      const sent = core.modelSent(tone, workIQ) ?? model;
      const selectable = !!(state.conversation || state.newChat);
      const locked = !state.loaded || state.saving || !selectable;
      find(".models").classList.toggle("locked", locked);
      for (const { tone: rowTone, row, pick, mark, tag, wiq } of rows) {
        const rowModel = core.modelFor(rowTone);
        const isDefault = rowTone === state.tone, isActive = rowTone === tone;
        // A sent Work IQ chat can't use a model without Work IQ; a new chat just turns Work IQ off.
        const noWorkIQ = !newChat && workIQ && !rowModel?.workIQ;
        row.classList.toggle("active", isActive);
        row.classList.toggle("no-work-iq", noWorkIQ);
        mark.textContent = isActive ? "›" : "";
        pick.disabled = locked || noWorkIQ;
        pick.setAttribute("aria-checked", String(isActive));
        pick.setAttribute("aria-label", `${rowModel?.label}${isDefault ? ", default" : ""}${noWorkIQ ? ", not available with Work IQ" : ""}`);
        pick.title = !selectable ? "Open a chat to choose its model"
          : noWorkIQ ? `${rowModel?.label} has no Work IQ version. Start a new chat without Work IQ to use it.`
          : newChat && newChat.workIQ && !rowModel?.workIQ ? `Use ${rowModel?.label} in this new chat, without Work IQ`
          : `Use ${rowModel?.label} in this chat from now on`;
        tag.textContent = isDefault ? "default" : isActive ? "this chat" : "";
        tag.classList.toggle("selected", isActive && !isDefault);
        if (wiq) {
          const pressed = isActive && workIQ;
          wiq.setAttribute("aria-pressed", String(pressed));
          wiq.disabled = !state.loaded || state.saving || !newChat;
          wiq.setAttribute("aria-label", `Work IQ with ${rowModel?.label}`);
          wiq.title = !selectable ? "Open a new chat to choose Work IQ"
            : !newChat ? `Work IQ is set when a chat starts${pressed ? " and is on in this one" : ""}. Start a new chat to change it.`
            : pressed ? `Turn Work IQ off for this new chat`
            : `Use ${rowModel?.label} with Work IQ, which can use your Teams, Outlook and SharePoint content`;
        }
      }
      find(".save-label").textContent = state.saving ? "Saving…" : state.loaded ? "Saved per chat · all tabs" : "Loading saved choices…";
      find(".error").hidden = !state.error;
      find(".error").textContent = state.error || "";

      const knownCap = !!sent?.budgetPrefix && observed.scenario !== "OfficeWebIncludedCopilot";
      // Allowances are saved across tabs, so they show even outside Copilot.
      // Every model with a reported budget gets its own row; the chat's model is
      // marked, and also shown before its first reading when it has a known cap.
      let anyQuota = false, waiting = false;
      for (const { model: rowModel, row, mark, cells, at } of allowanceRows) {
        const rowQuota = core.allowanceFor(rowModel.tone, observed.metering);
        const current = rowModel.tone === sent?.tone;
        row.hidden = !(rowQuota || (current && connected && knownCap));
        row.classList.toggle("current", current);
        mark.textContent = current ? "›" : "";
        row.title = current ? `${rowModel.label}: the model this chat uses` : rowModel.label;
        anyQuota ||= Boolean(rowQuota);
        const reportedAt = rowQuota ? core.allowanceAt(rowModel.tone, observed.meteringAt) ?? observed.quotaAt ?? null : null;
        const rowStale = Boolean(reportedAt && Date.now() - reportedAt > STALE_MS);
        row.classList.toggle("stale", rowStale);
        at.textContent = reportedAt ? new Date(reportedAt).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }) : "";
        at.title = reportedAt ? `${rowModel.label}: ${rowStale ? "last known reading, " : ""}reported ${new Date(reportedAt).toLocaleString()}` : "";
        waiting ||= current && !row.hidden && !rowQuota;
        for (const period of /** @type {const} */ (["daily", "weekly"])) {
          const value = rowQuota?.[period];
          const known = typeof value === "number";
          const level = core.allowanceLevel(known ? value : null);
          cells[period].textContent = known ? String(value) : "—";
          cells[period].classList.toggle("low", level === "warn");
          cells[period].classList.toggle("critical", level === "critical");
          cells[period].title = known ? `${rowModel.label}: ${value} ${period} message${value === 1 ? "" : "s"} left${level === "normal" ? "" : level === "warn" ? " (low)" : " (critical)"}` : `${rowModel.label}: ${period} allowance not reported`;
        }
      }
      find(".usage").hidden = !(anyQuota || waiting);
      find(".pending").hidden = !waiting;
      find(".pending").textContent = observed.quotaAt ? `Copilot did not report ${sent?.label}'s allowance.` : "Send a message to check your allowance.";

      let text = connected ? "Ready for your next message" : "No Copilot tab";
      let status = "";
      if (connected && !state.hookReady) text = "Connecting to Copilot…";
      const applied = core.modelFor(observed.appliedTone);
      if (connected && applied) {
        text = `Last request sent via ${applied.label}`;
        if (applied.tone !== sent?.tone) text += ` · next: ${sent?.label}`;
        status = "good";
      }
      if (observed.result === "OutOfCredits") { text = "The last request reached a usage limit."; status = "critical"; }
      // Copilot refuses the GPT-6.x models to accounts without a Premium licence.
      else if (observed.result === "ForbiddenRequest") { text = "Copilot refused this model: it needs a Premium licence."; status = "critical"; }
      else if (observed.result && observed.result !== "Success") { text = `Copilot response: ${observed.result}`; status = "warn"; }
      find(".status-text").textContent = text;
      // A quiet tag, like the model badges, when the last request went through Work IQ.
      find(".wiq").hidden = !(connected && (newChat ? workIQ : applied && workIQ));
      find(".dot").className = `dot ${status}`;
      find(".status").className = `status ${status}`;
      // An outdated copy of the extension explains a wrong badge or model, so it comes first.
      const warning = state.outdated || observed.warning || "";
      find(".warning").hidden = !warning;
      find(".warning").textContent = warning;

      const scenario = { OfficeWebPaidCopilot: "Paid Copilot", OfficeWebIncludedCopilot: "Included Copilot", officeweb: "Work IQ" }[observed.scenario || ""] || "";
      find(".route-value").textContent = scenario || "Not observed";
      find(".work-iq").textContent = (observed.workIQ === undefined ? "Not observed" : observed.workIQ ? "On" : "Off")
        + (newChat ? ` · chosen ${workIQ ? "on" : "off"}` : "") + (connected ? ` · switch ${state.workIQSwitch ?? "not found"}` : "");
      find(".requested").textContent = core.modelFor(observed.appliedTone)?.label || "Not observed";
      find(".response").textContent = observed.result || "Not observed";
      find(".origin").textContent = observed.origin || "Not observed";

      find(".no-tab").hidden = connected;
      find(".open-copilot").hidden = connected;
      find(".conversation-info").hidden = !connected;
      // A Work IQ fallback shows both models; the reason is in the tooltip.
      const fallback = workIQ && sent !== model;
      find(".chat-model").textContent = fallback ? `${model?.label} → ${sent?.label}`
        : `${model?.label ?? "—"} (${state.conversationTone ? "selected" : "default"})`;
      find(".chat-model").title = fallback ? `${model?.label} isn't supported with Work IQ, so this chat uses ${sent?.label}` : "";
      const conversation = core.conversationView(observed.conversation, observed.expiresAt);
      find(".capacity-count").textContent = conversation.capacity;
      find(".capacity-count").title = conversation.capacityTitle;
      find(".capacity-count").classList.toggle("near-limit", conversation.nearLimit);
      const meter = find(".capacity-track");
      meter.hidden = conversation.percent === null;
      if (conversation.percent !== null) {
        meter.setAttribute("aria-valuemax", String(conversation.limit));
        meter.setAttribute("aria-valuenow", String(Math.min(conversation.used ?? 0, conversation.limit ?? 0)));
        meter.setAttribute("aria-valuetext", conversation.capacity);
      } else {
        for (const attribute of ["aria-valuemax", "aria-valuenow", "aria-valuetext"]) meter.removeAttribute(attribute);
      }
      find(".capacity-fill").style.width = `${conversation.percent ?? 0}%`;
      find(".capacity-fill").classList.toggle("near-limit", conversation.nearLimit);
      find(".expiry-value").textContent = conversation.expiryText;
      find(".expiry-value").classList.toggle("soon", conversation.expiresSoon);
      find(".expiry-value").title = conversation.expiryTitle;
      find(".expiry-value").setAttribute("aria-label", conversation.expiryTitle);
      if (conversation.expiry) find(".expiry-value").setAttribute("datetime", conversation.expiry);
      else find(".expiry-value").removeAttribute("datetime");
    }
    return { update };
  }
  globalThis.M365ExtenderPanel = Object.freeze({ mount });
})();
