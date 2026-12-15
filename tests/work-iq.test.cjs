const { test } = require('node:test');
const assert = require('node:assert/strict');
const { flush, chat, environment, createStore, A, at, toneSent } = require('./harness.cjs');

// A stand-in for Copilot's Work IQ switch, found by its accessible name.
function fakePage(on = true) {
  const listeners = {}; let observer;
  const toggle = { attrs: { role: 'switch', 'aria-label': 'Work IQ', 'aria-checked': String(on) }, isConnected: true, clicks: 0, textContent: '',
    getAttribute(name) { return this.attrs[name] ?? null; },
    click() { this.clicks++; this.attrs['aria-checked'] = String(this.attrs['aria-checked'] !== 'true'); } };
  const other = { attrs: { 'aria-label': 'Dark mode', 'aria-checked': 'true' }, isConnected: true, clicks: 0, textContent: '', getAttribute: toggle.getAttribute, click() { this.clicks++; } };
  const boxes = [];
  const document = { documentElement: {}, getElementById() { return null; },
    querySelectorAll(selector) { return selector.includes('textarea') ? boxes : [other, toggle]; },
    addEventListener(type, listener) { (listeners[type] ??= []).push(listener); } };
  class MutationObserver { constructor(callback) { observer = callback; } observe() {} }
  return { toggle, other, boxes, page: { document, MutationObserver },
    flip(value) { toggle.attrs['aria-checked'] = String(value); observer([{ type: 'attributes' }]); },
    userClick() { toggle.click(); for (const listener of listeners.click) listener({ isTrusted: true, target: toggle, composedPath: () => [toggle] }); } };
}
const lastBadge = store => store.tabMessages.filter(message => message.type === 'M365_EXTENDER_TAB').at(-1);

test('a new chat follows Copilot\'s Work IQ switch at once, before any connection opens', async () => {
  const store = createStore(), env = environment(store), fake = fakePage(true);
  const content = env.addContent(fake.page); await flush(); env.timeout(0);
  assert.equal(content.snapshot().observed.workIQ, true);
  assert.equal(content.snapshot().workIQSwitch, 'on');
  assert.equal(lastBadge(store).workIQ, true);
  fake.flip(false); env.timeout(100);
  assert.equal(content.snapshot().observed.workIQ, false);
  assert.equal(lastBadge(store).workIQ, false);
  // The popup is nudged to re-read, with no data in the nudge.
  env.timeout(150);
  assert.deepEqual(store.tabMessages.filter(message => message.type === 'M365_EXTENDER_TAB_CHANGED').at(-1), { type: 'M365_EXTENDER_TAB_CHANGED' });
  // Already off: nothing is clicked, and no other switch ever is.
  env.timeout(350);
  assert.equal(fake.toggle.clicks, 0); assert.equal(fake.other.clicks, 0);
});

test('a sent chat keeps the Work IQ state its requests used, whatever the switch says', async () => {
  const env = environment(), fake = fakePage(false);
  const content = env.addContent(fake.page); await flush(); env.timeout(0);
  const socket = new env.main.WebSocket(at(A).replace('scenario=OfficeWebPaidCopilot', 'scenario=officeweb') + '&agent=work');
  socket.send(chat()); await flush();
  env.location.pathname = `/chat/conversation/${A}`;
  assert.equal(content.snapshot().observed.workIQ, true);
});

test('Work IQ is turned off in a new chat, and flipping Copilot\'s switch back on is undone', async () => {
  const env = environment(), fake = fakePage(true);
  const content = env.addContent(fake.page); await flush(); env.timeout(0);
  env.timeout(350);
  assert.equal(fake.toggle.clicks, 1); assert.equal(fake.toggle.attrs['aria-checked'], 'false');
  assert.equal(fake.other.clicks, 0);
  env.timeout(100);
  assert.equal(content.snapshot().observed.workIQ, false);
  // The extension decides Work IQ, so turning it on in Copilot is reverted.
  fake.userClick(); env.timeout(100); env.timeout(400); env.timeout(350);
  assert.equal(fake.toggle.attrs['aria-checked'], 'false'); assert.equal(fake.toggle.clicks, 3);
  // A switch Copilot keeps restoring is left alone after four clicks of the extension's own.
  for (let i = 0; i < 5; i++) { fake.flip(true); env.timeout(100); env.timeout(350); }
  assert.equal(fake.toggle.clicks - 1, 4);
  assert.equal(fake.toggle.attrs['aria-checked'], 'true');
});

test('Work IQ picked in the popup turns the switch on, stays on across models that have it, and is sent', async () => {
  const store = createStore(), env = environment(store), fake = fakePage(false);
  const content = env.addContent(fake.page); await flush(); env.timeout(0);
  env.timeout(350); assert.equal(fake.toggle.clicks, 0);
  const socket = new env.main.WebSocket(at(A)); await flush();
  assert.deepEqual(content.send({ type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_62_Sol_Reasoning', workIQ: true }), { ok: true });
  assert.deepEqual(content.snapshot().newChat, { tone: 'Gpt_62_Sol_Reasoning', workIQ: true });
  env.timeout(350); env.timeout(100);
  assert.equal(fake.toggle.attrs['aria-checked'], 'true');
  assert.equal(content.snapshot().observed.workIQ, true);
  assert.deepEqual([lastBadge(store).tone, lastBadge(store).workIQ], ['Gpt_62_Sol_Reasoning', true]);
  content.send({ type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_61_Sol_Reasoning', workIQ: true });
  assert.equal(content.snapshot().newChat.workIQ, true);
  assert.equal(lastBadge(store).tone, 'Gpt_61_Sol_Reasoning');
  // Turning it off in the popup turns the switch off.
  content.send({ type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_61_Sol_Reasoning', workIQ: false });
  env.timeout(350); env.timeout(100);
  assert.equal(fake.toggle.attrs['aria-checked'], 'false');
  // Back to GPT-6.2 with Work IQ, then sent: the turn carries its own tone, and no warning shows.
  content.send({ type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_62_Chat', workIQ: true });
  env.timeout(350); env.timeout(100);
  const work = new env.main.WebSocket(at(A).replace('scenario=OfficeWebPaidCopilot', 'scenario=officeweb') + '&agent=work');
  work.send(chat()); await flush();
  assert.equal(toneSent(work), 'Gpt_62_Chat');
  assert.equal(content.snapshot().observed.warning, undefined);
  socket.close();
});

test('a new chat sent with other Work IQ than chosen says so', async () => {
  const env = environment();
  const content = env.addContent(); await flush();
  // No switch on this page: the chat opens with Work IQ although none was chosen.
  const socket = new env.main.WebSocket(at(A).replace('scenario=OfficeWebPaidCopilot', 'scenario=officeweb') + '&agent=work'); await flush();
  socket.send(chat()); await flush();
  assert.match(content.snapshot().observed.warning, /couldn't be turned off/);
  // The next turn clears it.
  socket.send(chat()); await flush();
  assert.equal(content.snapshot().observed.warning, undefined);
});

test('Work IQ is left alone in an existing chat, and while the composer holds text unless chosen in the popup', async () => {
  const typed = fakePage(true); typed.boxes.push({ value: 'half-written prompt' });
  const env = environment();
  const content = env.addContent(typed.page); await flush(); env.timeout(0); env.timeout(350);
  assert.equal(typed.toggle.clicks, 0);
  content.send({ type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_62_Chat', workIQ: false }); env.timeout(350);
  assert.equal(typed.toggle.clicks, 1);
  const inChat = fakePage(true);
  const chatEnv = environment(createStore(), { pathname: `/chat/conversation/${A}` });
  chatEnv.addContent(inChat.page); await flush(); chatEnv.timeout(0); chatEnv.timeout(350);
  assert.equal(inChat.toggle.clicks, 0);
});
