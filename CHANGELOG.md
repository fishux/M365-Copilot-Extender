# Changelog

All notable changes to M365 Copilot Extender. Versions match `extension/manifest.json`.

## 0.8.3 — 2026-12-15

- The model probe moved out of the extension to the repository's `model-probe` folder, so it's no longer in the release zip. Behaviour is unchanged.

## 0.8.2 — 2026-12-15

- **Model probe** in a new `model-probe` folder: a DevTools snippet that records a new Copilot model's tone, menu name, Work IQ behaviour, allowance keys and refusal codes, and suggests its `src/models.json` entry. The extension never loads it; behaviour is unchanged. See the README's Model probe section.

## 0.8.1 — 2026-12-15

0.7.0, 0.7.1 and 0.8.0 were test builds of this release.

- **Models: GPT-6.2 Sol, GPT-6.1 Sol and GPT-6.2.** GPT-6.2 (`Gpt_62_Chat`, badge `6.2`) is new and the default. It is the non-reasoning GPT-6.2 that Copilot's menu now lists, and spends no allowance. GPT-6 Sol and Auto are gone; chats saved on them use GPT-6.2. Every model needs a Premium licence.
- **Work IQ with every model, picked in the popup.** Each row has a `work iq` button that uses Work IQ in a new chat. All three models answer as themselves with Work IQ on, so their own tone is sent: Work IQ chats are no longer sent as GPT-6 Sol, and no model is greyed out or swapped in a Work IQ chat. Both Sol allowances are still shown and spent with Work IQ on.
- **The popup overrides Copilot.** Copilot's own model menu is ignored, and Copilot's Work IQ switch is set to the popup's choice in each new chat (off unless chosen) and flipped back if it's changed there, up to four clicks per new chat. A chat sent with other Work IQ than chosen shows a warning. Before, the menu could switch the chat's model, and turning Work IQ on in Copilot stood.
- **Old settings are cleared.** On install or update, the worker removes settings older versions left (the saved default, the in-page switch, 0.5.0's Work IQ checkbox) and chats saved on models no longer offered.
- **The toolbar icon shows only the model.** The badge (`6.2S`, `6.1S`, `6.2`) and icon no longer mark Work IQ; the `W` made badges like `62SW` too cramped. Work IQ still shows in the icon's tooltip and in the popup. The allowance colours are unchanged.
- Fixed: a switch that Copilot flipped back between two reads was no longer corrected.

## 0.5.1 — 2026-12-11

- **Work IQ is off in new chats.** Copilot starts each new chat with Work IQ on, which limits the models it can use. The extension now turns the switch off once in each new, empty chat, and waits while the composer holds text. A chat with messages is never touched, so a chat sent with Work IQ keeps it for good, including after a reload. Turning Work IQ on yourself also leaves it on in further new chats in that tab until you reload. (0.5.0, a test build, made this an opt-in popup checkbox.)
- **Work IQ follows Copilot's switch at once.** The tab reads Copilot's own Work IQ switch, so flipping it updates the popup's dimmed models and the `W` badge straight away instead of when Copilot opens the next chat connection. What a request actually sends is still decided by the request itself.
- **Snappier popup.** The Copilot tab tells an open popup when something changed, so it re-reads at once rather than on its 1.5 s poll. The details drawer shows whether the page switch was found.

## 0.4.1 — 2026-11-30

- Leaner project with no change in behaviour: about half the tests and docs by size. Merged overlapping tests, dropped the hand-run browser preview, shortened the README, architecture and research notes, and removed unused code and model fields (`menuLabel`, `knownPaidCap`, `budgetEvidence`, GPT-6 Sol's guessed budget prefix).

## 0.4.0 — 2026-11-30

- **GPT-6.2 Sol** (`Gpt_62_Sol_Reasoning`, badge `6.2S`), with its own allowance (40 a day, 75 a week, separate from GPT-6.1 Sol's). GPT-6.1 Sol's badge is now `6.1S`.
- **Shorter model list:** GPT-6.2 Sol, GPT-6.1 Sol, GPT-6 Sol and Auto. Chats saved on GPT-5.6, GPT-5.5 or GPT-6 Think deeper use the default.
- **Copilot's own model menu is followed.** Changing it switches the chat, as the popup does. Before, the saved model overrode it, so GPT-6.2 Sol turns went out, and were charged, as GPT-6.1 Sol.
- **One allowance row per model,** each with its own report time, so two budgets no longer look like one counter.
- **Stale-code fixes:** the popup warns when the worker or tab runs an older build, and the tab sends its own badge text so an old worker can't show `6S` for GPT-6.2 Sol.
- **Version in the popup header**, with the build id on hover.
- **Pick a model on a new chat before sending.** Expiry is highlighted under a day.
- **Work IQ works with GPT-6 Sol** (sent as `Gpt_6_Sol_Chat`). Other models are sent as GPT-6 Sol in Work IQ chats, with a `[work iq]` tag and a `6SW` badge.
- **Runs on `https://copilot.cloud.microsoft`**, Copilot's new address.

## 0.3.1 — 2026-10-25

- Refreshed the install notes (`INSTALL.txt`), README, architecture notes and manifest description, which still described the old default selector, pins and GPT-6.1 Sol default.
- The release now ships an extension-only ZIP (`manifest.json` at its root) alongside GitHub's source archive.

## 0.3.0 — 2026-10-25

- **GPT-6 Sol is the fixed default.** Every chat starts on it. The saved default and the default selector are retired.
- **A chat's model choice sticks.** Click a model in the popup and that chat uses it from then on, in every tab and across restarts. Clicking the default returns the chat to it. Up to 2,000 chats keep their choice (was 200).
- **Console-style popup.** All six models on one screen with a status line naming the model the last request was sent via, a details drawer for connection info, and light and dark themes that follow the system.
- **Readings persist.** Each chat's last readings (model, result, origin, capacity, expiry) and the last reported allowances are saved, shared across tabs and shown after a restart, including outside Copilot.

## 0.2.0 — 2026-10-25

- **Per-conversation model.** Override the default for a single chat. Only a SHA-256 hash of the `ConversationId` is saved.
- **Toolbar badge** shows the model a tab is using, with a tooltip of the model and its remaining allowance. The icon and badge turn orange at 20 or fewer remaining messages and red at 10 or fewer.
- Conversation capacity, expiry and other readings are tracked per conversation and follow the chat shown in the page. Allowances stay account-wide.
- Model matching ignores case, so Copilot's `Magic` and other clients' `magic` both work.
- `src/models.json` is the single model list; `npm run build` inlines it and regenerates the README and architecture tables.
- Added `npm run typecheck` and GitHub Actions CI (check, test and typecheck on Node 20, 22 and 24).

## 0.1.x — 2026-10-19 to 2026-10-20

- First MVP (0.1.0): persistent model selection for Copilot's Chathub requests, with server-reported usage allowances.
- Conversation capacity meter and server expiry in the popup (0.1.4).
- In-page panel removed; all controls live in the toolbar popup (0.1.7).
- Self-contained runtime scripts with no shared-core dependency, fixing a `DEFAULT_TONE` startup error (0.1.5, 0.1.7).
- Copilot readings stay visible until fresh ones arrive (0.1.6).
