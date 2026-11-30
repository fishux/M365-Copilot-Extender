# Changelog

All notable changes to M365 Copilot Extender. Versions match `extension/manifest.json`.

## 0.4.0 — 2026-11-30

- **Version in the popup.** A small faded `v0.4.0` next to "copilot extender" shows which version is installed; hovering it shows the build id too.

- **GPT-6.2 Sol.** Added `Gpt_62_Sol_Reasoning`, toolbar badge `6.2S`, with a usage counter from its `GPT62SolQuery*` budget. Upstream live probes (28 Nov 2026) confirm this budget is separate from GPT-6.1 Sol's; both are 40 a day and 75 a week.
- **Shorter model list.** GPT-5.6, GPT-5.5 and GPT-6 Think deeper are no longer offered. A chat saved on one of them now uses the default, GPT-6 Sol. The list is GPT-6.2 Sol, GPT-6.1 Sol, GPT-6 Sol and Auto. GPT-6.2 Astra is left out for now: it is billed to Copilot credits.
- **Copilot's own model menu is followed.** Changing the model in Copilot's menu now switches the chat to it, as picking it in the popup does: the request, popup, badge and later turns follow. Before, the extension overrode the menu with the chat's saved model, so a chat set to GPT-6.1 Sol in the popup kept the `6.1S` badge and was sent, and charged, as GPT-6.1 Sol after GPT-6.2 Sol was picked in the menu. A new chat with no popup choice takes the menu's model on its first message (Auto, the menu's starting point, keeps the GPT-6 Sol default).
- **Each model's allowance on its own row, with its own time.** The popup's allowance box lists GPT-6.2 Sol and GPT-6.1 Sol together, each with its daily and weekly count and the time Copilot last reported it, and marks the current chat's model. It used to show only the current chat's model under one shared "updated" time, so switching between the two made one counter look like it was shared, and a budget the last reply didn't report looked freshly updated.
- **Outdated-extension warning.** After an update without reloading the extension, Chrome keeps running the old toolbar worker and page scripts while the popup is already new, so the badge stayed on the old model. The bundles now share a build id, and the popup warns when the worker or the Copilot tab runs another build. The open popup also re-sends the tab's badge.
- **GPT-6.2 Sol badge on an old worker.** A toolbar worker left on a model list from before GPT-6.2 Sol showed `6S` and "GPT-6 Sol · 37 messages left" for GPT-6.2 Sol chats: the right count under the wrong name. The Copilot tab now sends the badge text and name with its state, so the toolbar shows the tab's model even when the worker is older.
- **Consistent badges.** Version plus variant letter: `6.1` is now `6.1S`.
- **Expiry warning.** A chat's server expiry is highlighted once less than a day remains.
- Internal tidy-up with no behaviour change: the toolbar worker sets the badge through one function instead of three, and the popup and content script share one "keep the newest saved chats" helper.
- **Runs on Copilot's new address.** Microsoft moved Copilot to `https://copilot.cloud.microsoft`. The content scripts, the popup's link to Copilot and the install notes now use it; the extension no longer loads on `m365.cloud.microsoft`. Reload Copilot after updating.
- **Pick a model on a new chat before sending.** The popup no longer stays locked until the first message; the choice is applied to that first message and saved with the chat.
- **Work IQ works with GPT-6 Sol.** Work IQ attaches Copilot's built-in agent, which ignores the `*_Reasoning` tones and fell back to a GPT-5 model. Work IQ chats now send GPT-6 Sol as `Gpt_6_Sol_Chat`, as Copilot's own picker does. GPT-6 Sol (and Auto) are the only models supported with Work IQ; any other model chosen for a Work IQ chat is sent as GPT-6 Sol.
- **Work IQ indicator.** A small `[work iq]` tag on the popup's status line when the last request went through Work IQ, a `6SW` toolbar badge, a `work iq` row in the details drawer, dimmed rows for models that fall back, and the header route reads "work iq" instead of "Not observed".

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
