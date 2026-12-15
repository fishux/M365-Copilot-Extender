# M365 Copilot Extender

A Chrome (Manifest V3) extension that keeps each [Microsoft 365 Copilot](https://copilot.cloud.microsoft) chat on the model you choose, and shows the usage allowances Copilot reports.

Every chat starts on **GPT-6.2**, with Work IQ off. Pick another model for a chat in the toolbar popup, and that chat stays on it in every tab and after a restart. Any model can also use Work IQ in a new chat. The popup decides both: Copilot's own model menu and Work IQ switch are overridden. The toolbar badge shows the tab's model and turns orange, then red, as its allowance runs low. Nothing is added to the Copilot page. See the [changelog](CHANGELOG.md) for what's new.

## Install

1. Download `M365-Copilot-Extender-v<version>.zip` from the [latest release](https://github.com/fishux/M365-Copilot-Extender/releases/latest) and extract it to a permanent folder (or use this repository's `extension` folder).
2. In Chrome, open `chrome://extensions`, turn on **Developer mode**, click **Load unpacked** and choose the folder containing `manifest.json`.
3. Pin **M365 Copilot Extender**, then reload any open Copilot tabs.

To update, replace the files in the same folder, click **Reload** on the extension's card, then reload Copilot. The popup header shows the installed version. Choices and readings stay in this Chrome profile.

## Models

<!-- models:start (generated from src/models.json by npm run build) -->
| Model | Badge | Tone | Budget keys |
| --- | --- | --- | --- |
| GPT-6.2 Sol | `6.2S` | `Gpt_62_Sol_Reasoning` | `GPT62SolQueryDaily/Weekly` |
| GPT-6.1 Sol | `6.1S` | `Gpt_61_Sol_Reasoning` | `GPT61SolQueryDaily/Weekly` |
| GPT-6.2 (default) | `6.2` | `Gpt_62_Chat` | None |
<!-- models:end -->

To add or remove a model, edit [`src/models.json`](src/models.json) (exactly one entry has `"default": true`; badges are distinct and at most 4 characters) and run `npm run build`. Every model is offered with Work IQ, so check a new one answers as itself there first: the [model probe](#model-probe) captures what's needed. Chats saved on a removed model, such as GPT-6 Sol or Auto, use the default, and the extension clears them from storage when it is installed or updated.

- **Choosing a model.** Click a row in the popup to switch the chat you're viewing, including a new chat before its first message. Clicking the default returns the chat to it. Copilot's own model menu is ignored: whatever it shows, the popup's model is sent.
- **What changes.** Only `arguments[0].tone` on Chathub chat requests, plus Copilot's Work IQ switch in a new chat. Every other field, the paid/included scenario and Work IQ's agent are left alone. Microsoft controls final routing, so the requested tone and the reply's `contentOrigin` don't prove which model answered.
- **Work IQ.** Work IQ attaches Copilot's agent that searches your work content (OneDrive, SharePoint, Outlook, Teams). The model's own tone is still sent, and all three models answer as themselves with Work IQ on (checked 15 Dec 2026). The `work iq` button on a model's row picks that model with Work IQ for a new chat; clicking it again turns Work IQ off. Changing the model keeps Work IQ as chosen. The toolbar badge and icon show only the model; whether a chat uses Work IQ shows in the icon's tooltip, in the popup (a `[work iq]` tag and the pressed button) and on Copilot's page.
- **The popup decides Work IQ.** Copilot starts new chats with Work IQ on, and there is no URL or per-user setting to change that (only tenant policies). So the extension sets Copilot's switch in each new, empty chat to the popup's choice (off unless chosen), and flips it back if it's changed in Copilot, up to four clicks per new chat. With no popup choice it waits while the composer holds text. Work IQ is fixed once a chat is sent: a chat keeps the Work IQ it started with, across reloads and tabs, and the buttons are greyed out; its model can still be changed. If a new chat goes out with other Work IQ than chosen, the popup says so.

## Model probe

When Copilot adds a model, the probe in [`extension/model-probe`](extension/model-probe/README.md) captures what's needed to add it: its tone, menu name, whether it answers as itself with Work IQ, its allowance keys and any refusal code. It ends with a suggested `src/models.json` entry. It's a DevTools snippet the extension never loads, and nothing leaves the page.

1. Save `model-probe.js` as a DevTools snippet (Sources → Snippets), once.
2. Turn the extension off (it would replace the model sent), reload Copilot and run the snippet.
3. Send the prompt it prints to the new model in a new chat with Work IQ off, then again in a new chat with Work IQ on.
4. Run `probe.report()`, then `copy(probe.json())` to copy the full report. Turn the extension back on.

See the [probe's README](extension/model-probe/README.md) for reading the report and the update steps.

## Usage allowances

The popup's **# allowance** box has a row for each model with a budget (GPT-6.2 Sol and GPT-6.1 Sol). Each row shows the daily and weekly messages left and when Copilot last reported them, and `›` marks the current chat's model. The two budgets are separate; both start at 40 a day and 75 a week, and both are spent with Work IQ on too. GPT-6.2 has no budget: no reply has carried a key for it.

- Numbers are what Copilot reports after a reply, never estimates. Missing means unknown, and zero stays visible. A reply may report only some budgets: on the included route, GPT-6.1 Sol's keys are absent. So each row keeps its own time, and rows older than five minutes are dimmed.
- Allowances are per account, saved for every tab, and shown outside Copilot too. The badge turns orange at 20 or fewer and red at 10 or fewer.
- A usage-limit refusal (`OutOfCredits`) or a licence refusal (`ForbiddenRequest`) shows on the status line. The extension never switches models for you.

The chat section shows the server's message capacity (highlighted at 90%) and expiry (highlighted under a day; expiry is not a deletion date). Each chat's last readings are saved, so they show again in another tab or after a restart.

## Privacy

The only permission is `storage`, and the scripts run only on `https://copilot.cloud.microsoft/*`. There are no network requests, analytics or remote code. Only a SHA-256 hash of each conversation ID is saved, with the chat's model and last readings (2,000 most recent chats). Prompts, replies, tokens and socket URLs are never forwarded or saved. The only thing the extension does on the page is click Copilot's Work IQ switch in new chats, to match the popup. Scripts on the Copilot page can observe the page bridge, so it isn't a security boundary. See the [architecture notes](docs/architecture.md).

## Troubleshooting

- **Badge or model wrong after an update.** Chrome keeps running the old worker and page scripts until the extension is reloaded, while the popup is always read fresh. The popup warns when they differ. Reload the extension, then every Copilot tab.
- **Work IQ doesn't follow the popup.** Open the popup's details drawer. If the work iq row ends in `switch not found`, Copilot's page has changed and the switch (found by its accessible name, "Work IQ") can't be read or set. The model is still sent correctly; please open an issue. The popup also warns when a new chat went out with other Work IQ than chosen.
- **Copilot's model menu shows another model.** That's expected: the menu's label can't be changed, but the popup's model is what's sent. The popup's status line and details drawer show what went out.
- **Nothing changes at all.** Some Copilot clients send chats over StreamHub instead of Chathub; the extension doesn't intercept StreamHub yet.

## Development

Edit `src/`, then run `npm run build`, which writes the four self-contained scripts in `extension/` and the table above. `npm ci` installs the TypeScript used by the type check; nothing from `node_modules` ships.

```sh
npm run build && npm run check && npm test && npm run typecheck
npm run package   # outputs/M365-Copilot-Extender-v<version>.zip
```

CI runs the check, tests and type check on Node 20, 22 and 24. The tests run the real scripts against mocked sockets and storage; they don't prove current Microsoft behaviour, which needs checking in a signed-in account.

References: [cramt/m365-copilot-proxy](https://github.com/cramt/m365-copilot-proxy) and [aweussom/i-want-my-model-picker-back](https://github.com/aweussom/i-want-my-model-picker-back) (protocol and model research; no code incorporated), summarised in the [research notes](docs/research.md).
