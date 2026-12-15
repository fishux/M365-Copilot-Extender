# Research notes

These findings come from reading upstream sources, plus the owner's own sanitised captures and reports. They are not independent live tests.

Sources: `cramt/m365-copilot-proxy` (pinned at [`65905e8`](https://github.com/cramt/m365-copilot-proxy/tree/65905e881d6597040966aff9b087aa9a908b358a) for the first reviews, later re-read up to `308bf78`, 29 Nov 2026: `docs/m365-copilot-api.md`, `docs/hypotheses.md`) and `aweussom/i-want-my-model-picker-back` at [`c4e8982`](https://github.com/aweussom/i-want-my-model-picker-back/tree/c4e8982ddfcc844286395a91fd097dbcbf88fd67) (`force_tone.js`, `driver.js`).

## Protocol (19–25 Oct 2026)

- Chathub carries SignalR JSON over WebSockets, with records separated by `\x1e`. One payload can hold several records. Changing only `tone` on type `1`/`4` `chat` records (object `arguments[0]`) is enough to pick a model, and the other records must pass through untouched.
- `ConversationId` is a client-generated UUID in the Chathub URL, reused for every turn of a chat. The page later shows it at `/chat/conversation/<id>`, though navigation can lag a turn. `tone` is per conversation, and a new chat starts on `Magic`.
- Auto: the web client sends `Magic` and the proxy sends `magic`; both are served, so tones are compared case-insensitively.
- The scenario (`OfficeWebPaidCopilot` / `OfficeWebIncludedCopilot`) and account entitlements affect routing. The extension never changes the scenario.
- `contentOrigin` (`DeepLeo`, or `BotConnection` for canned refusals) doesn't identify a model version. Quota refusals can appear only in the final type `2` item (`result.value: "OutOfCredits"`).

## Budgets

- **GPT-6.1 Sol:** `GPT61SolQueryDaily`/`…Weekly` (`remainingAllowance`), 40 a day and 75 a week. They are spent and reported only on the paid scenario.
- **GPT-6.2 Sol** (28 Nov, n=1 per route, premium account): `GPT62SolQueryDaily`/`…Weekly`, also 40/75. It is a separate budget: a 6.2 turn lowers only 6.2's keys and a 6.1 turn only 6.1's (upstream F186, F188). 6.2 turns spend on every route. The included scenario's map lists only 6.2's keys and `DeepResearch`; the paid map lists both. The `…DailyWord`/`…WeeklyWord` keys sit at 40/75 and don't move, so they are ignored. When 6.2's weekly budget resets hasn't been observed.
- No GPT-6 Sol or Auto budget has been seen, so they have no budget prefix. Claude keys exist (for example `ClaudeOpusQuery75`, whose weekly suffix isn't `Weekly`), but Claude isn't offered.
- An owner report on 30 Nov (72 → 71 after a 6.2 turn, 70 after a 6.1 turn, 70 after another 6.2 turn) matches two separate budgets. The popup now lists both, each with its own report time.

## Model list (27 Nov 2026)

- GPT-6.2 arrived on 17 Nov as Sol (`Gpt_62_Sol_Reasoning`) and Astra (`Gpt_62_Astra_Reasoning`). Astra is billed to Copilot credits, so it isn't offered. GPT-6.1 has only Sol; its sibling tones are rejected.
- Removed by decision: GPT-5.6, GPT-5.5 (still live upstream), GPT-6 Think deeper (`Gpt_6_Reasoning`) and GPT-6 Astra. Non-premium accounts are refused every GPT-6.x tone with `ForbiddenRequest`, so for them only Auto works. GPT-6 Sol and Auto were removed in 0.7.0, so the extension now needs a Premium account.
- Copilot's own menu lists GPT-6.2 Sol (from 25 Nov, upstream F185) and puts its choice in `tone`. From 0.4.0 to 0.5.1 the extension followed menu changes; from 0.7.0 it overrides the menu again.
- **GPT-6.2** (`Gpt_62_Chat`, upstream §71, 14 Dec): by 11 Dec the menu's "GPT-6.2" item had replaced `Gpt_6_Sol_Chat` ("GPT-6"). It is the non-reasoning GPT-6.2: no chain of thought. On a premium account it self-IDs as GPT-6.2 (April 2026 cutoff) on the paid scenario and `officeweb`, but as the GPT-5 chat model on the included scenario (open, upstream H71b). No turn lowered a metering key and no map has a key for it. Non-premium accounts are refused it (`PremiumModelUnavailableForLicense`).

## Work IQ (27 Oct to 15 Dec 2026)

- Work IQ on: the URL has `agent=work` and `scenario=officeweb`, and requests carry `gpts: [{ id: "bizchat-as-gpt-scenario", source: "BuiltInAgents", … }]` plus connector controls. The model still travels in `tone`. Switching Work IQ starts a new chat.
- Earlier (27 Oct, 27 Nov), with that agent attached, `*_Reasoning` tones seemed to fall back to GPT-5, and Copilot's picker sent GPT-6 Sol as `Gpt_6_Sol_Chat`, so up to 0.5.1 the extension sent every Work IQ chat as GPT-6 Sol. That no longer holds for any offered model (below), so from 0.8.0 there is no per-model Work IQ tone or fallback.
- No URL parameter or per-user default for the switch is documented. Microsoft's MC1325422 says Work IQ is on by default, and the only controls are tenant policies (Dec 2026 search). Rewriting a Work IQ chat into a non-Work IQ one at the protocol level (dropping `agent=work` and the `bizchat-as-gpt-scenario` agent) is not attempted: a Work IQ chat's `officeweb` scenario has no known paid/included equivalent per account, and the page's UI would disagree with what was sent.
- The picker sends the same tone with Work IQ on or off: `Gpt_62_Chat`, `Gpt_62_Sol_Reasoning` and `Gpt_61_Sol_Reasoning` (owner capture, 15 Dec).
- **15 Dec, owner checks** (n=1 per cell, asked for model name and cutoff). With the extension off: `Gpt_62_Chat` answered "Microsoft Copilot (GPT-6.2)", April 2026 cutoff, with Work IQ on and off; `Gpt_62_Sol_Reasoning` answered "the GPT-6 reasoning model", June 2026 cutoff, with Work IQ on and off. With 0.7.1 sending `Gpt_61_Sol_Reasoning` in a Work IQ chat, the owner reported it working; without Work IQ it gave a December 2025 cutoff, as upstream recorded on the paid scenario and `officeweb` (§27 F67, §66 F188). None fell back to GPT-5 (June 2024 cutoff), so all three are offered with Work IQ and send their own tone. Upstream saw GPT-6.2 Sol reason and search OneDrive under StreamHub's Work IQ shape (§64 F182).
- Budgets with Work IQ: upstream saw a `Gpt_62_Sol_Reasoning` and a `Gpt_61_Sol_Reasoning` turn under StreamHub's `officeweb` each lower their model's keys by 1 (§66 F186, F188). StreamHub sends no metering map; whether Chathub Work IQ replies carry one is what the popup shows.

## Open

- **StreamHub:** some clients no longer open Chathub. They send turns over `wss://copilot.cloud.microsoft/conversation/session/ws` (`chatStreamRequest.tone`), which the hook doesn't handle.
- Whether other accounts see the same GPT-6.2/6.1 budget behaviour (upstream H66a), and when the weekly budgets reset.
