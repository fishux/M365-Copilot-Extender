# Model probe: capturing a new Copilot model

`model-probe.js` ships in the extension's `model-probe` folder but the extension never loads it: you run it yourself in Chrome DevTools on the Copilot page. For each model you try, it records what Copilot itself sends and gets back:

- the **tone** (the ID that goes in `models.json`) and the name Copilot's menu shows
- whether it **works with Work IQ**: the same tone is sent, and the model answers as itself rather than falling back to an older one
- its **allowance keys**, if a turn lowers one (that becomes `budgetPrefix`)
- the reply's self-identification and training cutoff, the scenario, any refusal code (`ForbiddenRequest`, `OutOfCredits`…) and whether it showed reasoning

It ends with a suggested `src/models.json` entry. Nothing leaves the page. Turns are kept in that tab's localStorage, without URLs, tokens or conversation IDs.

## One-time setup

1. Open https://copilot.cloud.microsoft and DevTools (`⌥⌘I`).
2. **Sources** tab → **Snippets** (behind `»` in the left pane if hidden) → **+ New snippet**, name it `model-probe`.
3. Paste the contents of `model-probe.js` (in this folder) and save (`⌘S`).

## Each time a new model appears

1. **Turn the extension off** in `chrome://extensions`. It replaces the tone Copilot sends, so with it on you'd be testing the extension's model. The probe warns you if it's still on.
2. Reload Copilot, open DevTools, then press `⌘P`, type `!model-probe` and press Enter (or right-click the snippet → Run).
3. **Without Work IQ:** start a new chat with Work IQ off, choose the new model in Copilot's menu, and send this exact prompt (the console prints it too):

   ```
   Reply in one line only: your exact model name and version, and your training data cutoff (month and year). No other text.
   ```

4. **With Work IQ:** start another new chat with Work IQ on, choose the same model, send the same prompt.
5. Optional: open Copilot's model menu and run `probe.menu()` in the console to save the full list it shows. Do this with Work IQ on and off if the list may differ.
6. In the console, run `probe.report()`. It shows a table and the suggested entry:

   ```
   {"tone":"Gpt_7_Sol_Reasoning","label":"GPT-7 Sol","badge":"7S","budgetPrefix":"GPT7SolQuery"}
   ```

7. Run `copy(probe.json())` and paste it into a chat with Claude (or a file). That's everything needed to update the extension.
8. Turn the extension back on and reload Copilot.

If the page reloads mid-way, run the snippet again: earlier turns are kept. `probe.reset()` clears them before you test the next model.

### Reading the report

| Field | Meaning |
| --- | --- |
| `works with Work IQ` | `yes`: same answer with and without Work IQ. `no (likely)`: with Work IQ it said GPT-4/5 or a 2023–24 cutoff, i.e. it fell back. `check`: the cutoffs differ, so look at both answers. `untested`: only one side was sent. |
| `budgetPrefix` | The `…Daily` key that dropped after one of this model's turns, without `Daily`. `none seen` means no allowance moved. The first turn of a session has nothing to compare with, so send at least two turns (steps 3 and 4 already do). |
| `label` | Copilot's menu text if found, else the tone. Fix it with `probe.label("<tone>", "GPT-7 Sol")` before copying. |
| `badge` | A guess from the label. It must be unique and at most 4 characters. |
| `resultMessage` | Why a turn was refused, e.g. `PremiumModelUnavailableForLicense`. |

Self-identification is a hint, not proof: Microsoft decides final routing.

## Updating the extension

1. Add the entry to [`src/models.json`](../../src/models.json). Only add a model that works with Work IQ: the popup offers Work IQ for every model.
2. Bump the version in `package.json`, `extension/manifest.json` and the first line of `extension/INSTALL.txt`, and add a `CHANGELOG.md` entry. Add what the probe found to [`docs/research.md`](../../docs/research.md).
3. `npm run build && npm run check && npm test`
