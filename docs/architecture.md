# Architecture

## Components

- **`page-hook.js`** runs at `document_start` in the page's MAIN world. It proxies the `WebSocket` constructor and wraps `send` for `wss://substrate.office.com/m365Copilot/Chathub/…` sockets only. It splits SignalR JSON payloads on `\x1e` and rewrites `tone` on type `1`/`4` `chat` records. Native constants, `instanceof`, subclassing and errors are kept.
- **`content.js`** runs in the ISOLATED world. It holds storage, hashes conversation IDs, answers the hook with each chat's model, validates readings from the page, and tells the worker what to show.
- **`background.js`** only sets the per-tab badge, title and icon (recoloured with `OffscreenCanvas`). It also tells the popup its build id.
- **`popup.js`** with `popup-ui.js` is the toolbar popup. It renders in a shadow root, re-reads the active tab whenever the tab reports a change (with a 1.5 s poll as a fallback), and is the only place a user choice is written.

`scripts/build.cjs` validates `src/models.json` and combines `src/core.js` with each entry point into four self-contained scripts in `extension/`. All four carry one build id. It also writes the README's model table. `npm run check` fails on stale output, mismatched versions, or a changed manifest scope.

## Choosing the model

`conversationTones` maps a hashed conversation ID to `{ tone, at }` for chats moved off the default; choosing the default deletes the entry. The hash is the first 128 bits of SHA-256 over a fixed prefix and the ID. The conversation ID comes from the Chathub URL's `ConversationId`, which Copilot sends on every connection, including a new chat's first message. Raw IDs stay in tab memory.

The hook holds a connection's first chat until the isolated script has sent the default and that chat's model. Later sends on the socket queue behind it. After 1.5 s it sends anyway: with Copilot's own tone if settings never arrived (`settings-unavailable`), or with the default if only the chat's answer is missing (`conversation-unavailable`). Closing the socket drops the queue.

A model picked on an unsent new chat waits in the tab and is saved when the first message goes out.

**Copilot's menu.** The hook remembers the tone the menu put in each chat's last request. That memory is seeded from the saved `menuTone`, so it survives reloads. When the menu's tone changes to a known model, that model is sent and reported as `menu-choice`, and the isolated script saves it as if it came from the popup. An unchanged menu leaves the saved choice in charge, so the latest change wins. A new chat with no popup choice takes the menu's model unless it is `Magic`. GPT-6 Sol's menu tone is `Gpt_6_Sol_Chat`.

**Copilot's menu, live.** The isolated script also reads the menu itself, so the popup and badge follow it before anything is sent. The menu button is the first `button[aria-haspopup]`, `[role="combobox"]` or `button[aria-expanded]` (not a menu item) whose accessible name is at most 60 characters and names a model label. Labels match ignoring case, spaces and hyphens; only digits and dots may not touch them, so `GPT-6 Sol` never matches `GPT-6.2 Sol`. The shared `MutationObserver` (now also `characterData` and `aria-label`) re-reads the button when a record lands inside it, or on any change while it isn't found. The snapshot's `copilotMenu` carries the model it shows, for the popup's `menu` row.

A label change alone is never a choice: Copilot relabels the button by itself when it opens a chat. A choice is a trusted `click`, or `Enter`/`Space` `keydown`, whose composed path reaches a `menuitem`, `menuitemradio`, `menuitemcheckbox` or `option` that names a model and isn't `aria-disabled`. Its model is the first label in the item's name, since a description may name others. It is taken once the button shows that model, within 800 ms; if the button still shows another model then, the pick is dropped. With no button found, it is taken after 800 ms. A choice in an unsent new chat becomes the pending choice, as a popup pick does; in a sent chat it is saved to `conversationTones` and the chat's model is sent to the hook with `menuSettled`. At the next send the hook doesn't count that same menu change again, so a popup pick made in between still wins. The send-time check above stays as the fallback.

**Work IQ.** A chat is Work IQ when its connection has `agent=work` or a request carries the `bizchat-as-gpt-scenario` agent. Such requests send the model's `workIQTone`, or the default's when it has none. The hook reports the model actually sent, so the popup and badge show the fallback.

The isolated script also reads Copilot's own Work IQ switch: an element with a switch, checkbox or pressed role whose accessible name matches `Work IQ`. A `MutationObserver` (childList plus `aria-checked`/`aria-pressed`) and capture-phase `click`/`change` listeners re-read it, with reads coalesced to one per 100 ms. Once it is found, ordinary page updates cost one `isConnected` check. The switch decides Work IQ only for an unsent new chat, where Copilot's new connection may not exist yet; a sent chat keeps what its requests showed. Copilot starts new chats with Work IQ on, so a new chat whose switch is on gets one `click()` after 350 ms of stable state. It is skipped when the page shows a conversation (so a chat sent with Work IQ keeps it after a reload) or the composer holds text, and after a trusted user click on the switch for the rest of the page's life. Navigation to a new chat re-arms it, at most three times per page.

The tab nudges an open popup with a data-free `M365_EXTENDER_TAB_CHANGED` message (at most every 150 ms), and the popup re-reads that tab's snapshot. The 1.5 s poll remains as a fallback.

## Readings

The hook reads type `2` final items and type `1` `update` arguments. It forwards only valid non-negative integer allowances, known result and origin values, message counts and a normalised expiry. Prompts, replies and URLs never cross the bridge.

- **Allowances** are account-wide. Each new reading on the latest send is merged into `usage` (`metering`, `meteringAt` per key, `quotaAt` = newest), and every tab adopts a newer saved reading. A model's budget is its `budgetPrefix` plus exactly `Daily` or `Weekly`, ignoring case and underscores. Nothing is inferred from other keys.
- **Per-chat readings** (applied model, Work IQ, result, origin, capacity, expiry, menu tone) live in a slot per conversation, or per socket when there is no ID. A slot accepts replies only after a chat was sent on it. Readings are saved to `conversationReadings` at most every 250 ms. The page's current conversation is the URL's ID, or the latest send until the URL catches up.
- Both per-chat maps keep the 2,000 newest entries. Storage changes update every tab and the popup, and revision counters stop a slow first read from overwriting a newer change.

The tab sends the worker `{ tone, badge, label, remaining, workIQ }`. Badge text and name come from the tab, so a worker still running an older model list shows them correctly. The popup compares the worker's and tab's build ids with its own and warns on a mismatch.

## Limits and live checks

Only the top-level page's JSON Chathub sockets are handled. Workers, iframes, binary frames and the StreamHub transport (`/conversation/session/ws`) are not. The page bridge is plain `postMessage`, which page scripts can read or spoof. It is not a trusted channel, so only sanitised data crosses it, and page messages cannot write choices.

The Node tests run the real scripts in VM contexts with mocked sockets and storage. Before trusting a change live, check in Chrome DevTools that the sent tone matches the selection in new and existing chats. Also check that allowances match the reply's metering, and that the choice survives a tab switch and a restart. Don't share raw frames or socket URLs.
