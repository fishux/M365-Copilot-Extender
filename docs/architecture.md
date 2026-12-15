# Architecture

## Components

- **`page-hook.js`** runs at `document_start` in the page's MAIN world. It proxies the `WebSocket` constructor and wraps `send` for `wss://substrate.office.com/m365Copilot/Chathub/…` sockets only. It splits SignalR JSON payloads on `\x1e` and rewrites `tone` on type `1`/`4` `chat` records. Native constants, `instanceof`, subclassing and errors are kept.
- **`content.js`** runs in the ISOLATED world. It holds storage, hashes conversation IDs, answers the hook with each chat's model, validates readings from the page, and tells the worker what to show.
- **`background.js`** sets the per-tab badge, title and icon (recoloured with `OffscreenCanvas`) and tells the popup its build id. On each install or update it removes settings older versions left (`selectedTone`, `inPageEnabled`, `workIQOff`) and `conversationTones` entries on models no longer offered.
- **`popup.js`** with `popup-ui.js` is the toolbar popup. It renders in a shadow root, re-reads the active tab whenever the tab reports a change (with a 1.5 s poll as a fallback), and is where every user choice is made.

`scripts/build.cjs` validates `src/models.json` (one default, badges of at most four characters that stay distinct with Work IQ's `W`) and combines `src/core.js` with each entry point into four self-contained scripts in `extension/`. All four carry one build id. It also writes the README's model table. `npm run check` fails on stale output, mismatched versions, or a changed manifest scope.

## Choosing the model

`conversationTones` maps a hashed conversation ID to `{ tone, at }` for chats moved off the default; choosing the default deletes the entry. The hash is the first 128 bits of SHA-256 over a fixed prefix and the ID. The conversation ID comes from the Chathub URL's `ConversationId`, which Copilot sends on every connection, including a new chat's first message. Raw IDs stay in tab memory.

The hook holds a connection's first chat until the isolated script has sent the default and that chat's model. Later sends on the socket queue behind it. After 1.5 s it sends anyway: with Copilot's own tone if settings never arrived (`settings-unavailable`), or with the default if only the chat's answer is missing (`conversation-unavailable`). Closing the socket drops the queue.

A model, and whether to use Work IQ, picked on an unsent new chat waits in the tab (`M365_EXTENDER_NEW_CHAT_TONE`). The model is saved when the first message goes out. Work IQ is never saved: a sent chat's Work IQ comes from its connection.

**Copilot's menu** is overridden: whatever tone it put in a request, the chat's saved model, or the default, is sent.

**Work IQ.** A chat is Work IQ when its connection has `agent=work` or a request carries the `bizchat-as-gpt-scenario` agent. Every model works with Work IQ, so the model's own tone is sent either way; Work IQ is only reported, for the popup and badge.

The isolated script reads and sets Copilot's own Work IQ switch: an element with a switch, checkbox or pressed role whose accessible name matches `Work IQ`. A `MutationObserver` (childList plus `aria-checked`/`aria-pressed`) and capture-phase `click`/`change` listeners re-read it, with reads coalesced to one per 100 ms. Once it is found, ordinary page updates cost one `isConnected` check. The switch matters only for an unsent new chat, where Copilot's new connection may not exist yet; a sent chat keeps what its requests showed. When a new chat's switch differs from the popup's choice (off unless Work IQ was picked), it gets a `click()` after 350 ms of stable state, so a flip made in Copilot is undone. It is skipped when the page shows a conversation (so a chat sent with Work IQ keeps it after a reload), and, with no popup choice, while the composer holds text. Each new chat, and each popup choice, allows four clicks, in case Copilot keeps restoring the switch. If a new chat's first request still goes out with other Work IQ than chosen, the tab shows a warning.

The tab nudges an open popup with a data-free `M365_EXTENDER_TAB_CHANGED` message (at most every 150 ms), and the popup re-reads that tab's snapshot. The 1.5 s poll remains as a fallback.

## Readings

The hook reads type `2` final items and type `1` `update` arguments. It forwards only valid non-negative integer allowances, known result and origin values, message counts and a normalised expiry. Prompts, replies and URLs never cross the bridge.

- **Allowances** are account-wide. Each new reading on the latest send is merged into `usage` (`metering`, `meteringAt` per key, `quotaAt` = newest), and every tab adopts a newer saved reading. A model's budget is its `budgetPrefix` plus exactly `Daily` or `Weekly`, ignoring case and underscores. Nothing is inferred from other keys.
- **Per-chat readings** (applied model, Work IQ, result, origin, capacity, expiry) live in a slot per conversation, or per socket when there is no ID. A slot accepts replies only after a chat was sent on it. Readings are saved to `conversationReadings` at most every 250 ms. The page's current conversation is the URL's ID, or the latest send until the URL catches up.
- Both per-chat maps keep the 2,000 newest entries. Storage changes update every tab and the popup, and revision counters stop a slow first read from overwriting a newer change.

The tab sends the worker `{ tone, badge, label, remaining, workIQ }`. Badge text and name come from the tab, so a worker still running an older model list shows them correctly. The worker adds `W` for Work IQ with `core.badgeText`, dropping the badge's dot if four characters are taken (`6.2S` → `62SW`). The tab reports the switch's state for an unsent new chat, so the `W` appears once Copilot's switch has actually flipped. The popup compares the worker's and tab's build ids with its own and warns on a mismatch.

## Limits and live checks

Only the top-level page's JSON Chathub sockets are handled. Workers, iframes, binary frames and the StreamHub transport (`/conversation/session/ws`) are not. The page bridge is plain `postMessage`, which page scripts can read or spoof. It is not a trusted channel, so only sanitised data crosses it, and page messages cannot write choices.

The Node tests run the real scripts in VM contexts with mocked sockets and storage. Before trusting a change live, check in Chrome DevTools that the sent tone matches the selection in new and existing chats. Also check that allowances match the reply's metering, and that the choice survives a tab switch and a restart. Don't share raw frames or socket URLs.
