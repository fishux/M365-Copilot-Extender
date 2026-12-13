# M365 Copilot Extender

A Chrome (Manifest V3) extension that keeps each [Microsoft 365 Copilot](https://copilot.cloud.microsoft) chat on the model you choose, and shows the usage allowances Copilot reports.

Every chat starts on **GPT-6 Sol**. Pick another model for a chat in the toolbar popup or in Copilot's own model menu, and that chat stays on it in every tab and after a restart. Copilot's Work IQ switch is turned off in each new chat, so every model is available. The toolbar badge shows the tab's model and turns orange, then red, as its allowance runs low. Nothing is added to the Copilot page. See the [changelog](CHANGELOG.md) for what's new.

## Install

1. Download `M365-Copilot-Extender-v<version>.zip` from the [latest release](https://github.com/fishux/M365-Copilot-Extender/releases/latest) and extract it to a permanent folder (or use this repository's `extension` folder).
2. In Chrome, open `chrome://extensions`, turn on **Developer mode**, click **Load unpacked** and choose the folder containing `manifest.json`.
3. Pin **M365 Copilot Extender**, then reload any open Copilot tabs.

To update, replace the files in the same folder, click **Reload** on the extension's card, then reload Copilot. The popup header shows the installed version. Choices and readings stay in this Chrome profile.

## Models

<!-- models:start (generated from src/models.json by npm run build) -->
| Model | Badge | Tone | Work IQ tone | Budget keys |
| --- | --- | --- | --- | --- |
| GPT-6.2 Sol | `6.2S` | `Gpt_62_Sol_Reasoning` | None: uses GPT-6 Sol | `GPT62SolQueryDaily/Weekly` |
| GPT-6.1 Sol | `6.1S` | `Gpt_61_Sol_Reasoning` | None: uses GPT-6 Sol | `GPT61SolQueryDaily/Weekly` |
| GPT-6 Sol (default) | `6S` | `Gpt_6_Sol_Reasoning` | `Gpt_6_Sol_Chat` | None |
| Auto | `A` | `Magic` | `Magic` | None |
<!-- models:end -->

To add or remove a model, edit [`src/models.json`](src/models.json) (exactly one entry has `"default": true`; badges are at most 4 characters) and run `npm run build`. Saved chats on a removed model fall back to the default.

- **Choosing a model.** Click a row in the popup to switch the chat you're viewing, including a new chat before its first message. Clicking the default returns the chat to it. Picking a model in Copilot's own menu does the same, and the popup and badge follow it at once; whichever was picked last wins. Copilot's menu doesn't show a popup pick, so the two can differ until you pick in the menu again. A new chat with no popup choice takes the menu's model, except Auto, where Copilot's menu starts. Models the extension doesn't offer are ignored.
- **What changes.** Only `arguments[0].tone` on Chathub chat requests. Every other field, the paid/included scenario and Work IQ's agent are left alone. Microsoft controls final routing, so the requested tone and the reply's `contentOrigin` don't prove which model answered.
- **Work IQ.** Work IQ attaches an agent that ignores the `*_Reasoning` tones and falls back to GPT-5. So Work IQ chats send the model's Work IQ tone, and models without one are sent as GPT-6 Sol. The popup dims those models and the badge reads `6SW`.
- **Work IQ off by default.** Copilot starts new chats with Work IQ on, and there is no URL or per-user setting to change that (only tenant policies). So the extension turns Copilot's switch off once in each new, empty chat, and waits while the composer holds text. A chat with messages is never touched: send one with Work IQ on and that chat keeps Work IQ for good, across reloads and tabs. Turning Work IQ on yourself also stops the extension switching it off in further new chats in that tab, until you reload it. The popup and badge follow the switch as soon as it flips.

## Usage allowances

The popup's **# allowance** box has a row for each model with a budget (GPT-6.2 Sol and GPT-6.1 Sol). Each row shows the daily and weekly messages left and when Copilot last reported them, and `›` marks the current chat's model. The two budgets are separate; both start at 40 a day and 75 a week.

- Numbers are what Copilot reports after a reply, never estimates. Missing means unknown, and zero stays visible. A reply may report only some budgets: on the included route, GPT-6.1 Sol's keys are absent. So each row keeps its own time, and rows older than five minutes are dimmed.
- Allowances are per account, saved for every tab, and shown outside Copilot too. The badge turns orange at 20 or fewer and red at 10 or fewer.
- A usage-limit refusal (`OutOfCredits`) or a licence refusal (`ForbiddenRequest`) shows on the status line. The extension never switches models for you.

The chat section shows the server's message capacity (highlighted at 90%) and expiry (highlighted under a day; expiry is not a deletion date). Each chat's last readings are saved, so they show again in another tab or after a restart.

## Privacy

The only permission is `storage`, and the scripts run only on `https://copilot.cloud.microsoft/*`. There are no network requests, analytics or remote code. Only a SHA-256 hash of each conversation ID is saved, with the chat's model and last readings (2,000 most recent chats). Prompts, replies, tokens and socket URLs are never forwarded or saved. The only thing the extension does on the page is click Copilot's Work IQ switch off in new chats. Scripts on the Copilot page can observe the page bridge, so it isn't a security boundary. See the [architecture notes](docs/architecture.md).

## Troubleshooting

- **Badge or model wrong after an update.** Chrome keeps running the old worker and page scripts until the extension is reloaded, while the popup is always read fresh. The popup warns when they differ. Reload the extension, then every Copilot tab.
- **Work IQ stays on, or models stay dimmed after switching it off.** Open the popup's details drawer. If the work iq row ends in `switch not found`, Copilot's page has changed and the switch (found by its accessible name, "Work IQ") can't be read. Requests are still sent correctly; please open an issue.
- **Nothing changes at all.** Some Copilot clients send chats over StreamHub instead of Chathub; the extension doesn't intercept StreamHub yet.

## Development

Edit `src/`, then run `npm run build`, which writes the four self-contained scripts in `extension/` and the table above. `npm ci` installs the TypeScript used by the type check; nothing from `node_modules` ships.

```sh
npm run build && npm run check && npm test && npm run typecheck
npm run package   # outputs/M365-Copilot-Extender-v<version>.zip
```

CI runs the check, tests and type check on Node 20, 22 and 24. The tests run the real scripts against mocked sockets and storage; they don't prove current Microsoft behaviour, which needs checking in a signed-in account.

References: [cramt/m365-copilot-proxy](https://github.com/cramt/m365-copilot-proxy) and [aweussom/i-want-my-model-picker-back](https://github.com/aweussom/i-want-my-model-picker-back) (protocol and model research; no code incorporated), summarised in the [research notes](docs/research.md).
