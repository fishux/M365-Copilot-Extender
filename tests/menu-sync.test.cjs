const { test } = require('node:test');
const assert = require('node:assert/strict');
const { flush, chat, environment, createStore, A, at, keyOf, toneSent } = require('./harness.cjs');

// A stand-in for Copilot's model menu: a button that shows the chosen model,
// and menu items found by role and accessible name.
function fakeMenu(shown = 'Auto', { withButton = true } = {}) {
  const listeners = {}; let observer;
  const element = (attrs, text = '') => ({ attrs, textContent: text, isConnected: true,
    getAttribute(name) { return this.attrs[name] ?? null; }, contains(node) { return node === this; } });
  const button = element({ 'aria-haspopup': 'menu', 'aria-expanded': 'false' }, shown);
  // Another menu button on the page, such as a chat's options; it names no model.
  const other = element({ 'aria-haspopup': 'menu', 'aria-label': 'More options' });
  const list = element({ role: 'menu' });
  const item = (label, extra = {}) => element({ role: 'menuitemradio', ...extra }, `${label}Description mentioning Auto`);
  const items = { 'GPT-6.2 Sol': item('GPT-6.2 Sol'), 'GPT-6.1 Sol': item('GPT-6.1 Sol'), 'GPT-6 Sol': item('GPT-6 Sol'),
    Auto: item('Auto'), disabled: item('GPT-6.1 Sol', { 'aria-disabled': 'true' }), workIQ: element({ role: 'menuitemcheckbox', 'aria-label': 'Work IQ' }) };
  const document = { documentElement: {}, getElementById() { return null; },
    querySelectorAll(selector) { return selector.includes('aria-haspopup') ? (withButton ? [other, button] : [other]) : []; },
    addEventListener(type, listener) { (listeners[type] ??= []).push(listener); } };
  class MutationObserver { constructor(callback) { observer = callback; } observe() {} }
  const fire = (type, target, extra = {}) => { for (const listener of listeners[type] || []) listener({ type, isTrusted: true, target, composedPath: () => [target, list], ...extra }); };
  return { button, items, page: { document, MutationObserver },
    // Copilot relabels its button, whether after a pick or by itself.
    show(label) { button.textContent = label; observer([{ type: 'characterData', target: button }]); },
    pick(name, extra) { fire('click', items[name], extra); },
    key(name, key = 'Enter') { fire('keydown', items[name], { key }); } };
}
const lastBadge = store => store.tabMessages.filter(message => message.type === 'M365_EXTENDER_TAB').at(-1);

test('the popup shows the model Copilot\'s menu shows, and a relabel alone is not a choice', async () => {
  const store = createStore(), env = environment(store), menu = fakeMenu('Auto');
  const content = env.addContent(menu.page); await flush(); env.timeout(0);
  assert.equal(content.snapshot().copilotMenu, 'Magic');
  // Copilot relabels the button by itself (say, opening another chat): shown, never saved.
  menu.show('GPT-6.2 Sol'); env.timeout(100);
  assert.equal(content.snapshot().copilotMenu, 'Gpt_62_Sol_Reasoning');
  assert.deepEqual(content.snapshot().newChat, { tone: null });
  assert.equal(lastBadge(store).tone, 'Gpt_6_Sol_Reasoning');
  // "GPT-6.2 Sol" is never read as GPT-6 Sol.
  menu.show('GPT-6 Sol'); env.timeout(100);
  assert.equal(content.snapshot().copilotMenu, 'Gpt_6_Sol_Reasoning');
  const missing = environment(), none = fakeMenu('Auto', { withButton: false });
  const without = missing.addContent(none.page); await flush(); missing.timeout(0);
  assert.equal(without.snapshot().copilotMenu, null);
});

test('a model picked in the menu of a new chat shows in the popup at once and is the one sent', async () => {
  const C = '33333333-cccc-4ccc-8ccc-333333333333';
  const store = createStore(), env = environment(store), menu = fakeMenu('Auto');
  const content = env.addContent(menu.page); await flush(); env.timeout(0);
  const socket = new env.main.WebSocket(at(C)); await flush();
  menu.pick('GPT-6.2 Sol'); menu.show('GPT-6.2 Sol'); env.timeout(100);
  assert.deepEqual(content.snapshot().newChat, { tone: 'Gpt_62_Sol_Reasoning' });
  assert.equal(lastBadge(store).tone, 'Gpt_62_Sol_Reasoning');
  await flush();
  socket.send(chat('Gpt_62_Sol_Reasoning')); await flush();
  assert.equal(toneSent(socket), 'Gpt_62_Sol_Reasoning');
  assert.equal(store.data.conversationTones[keyOf(C)].tone, 'Gpt_62_Sol_Reasoning');
});

test('a menu pick in a chat is saved at once; a popup pick made after it still wins at send', async () => {
  const store = createStore({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_61_Sol_Reasoning', at: 1 } } });
  const env = environment(store, { pathname: `/chat/conversation/${A}` }), menu = fakeMenu('GPT-6.1 Sol');
  const content = env.addContent(menu.page); await flush(); env.timeout(0);
  const socket = new env.main.WebSocket(at(A)); await flush();
  socket.send(chat('Gpt_61_Sol_Reasoning')); await flush();
  // Picked with the keyboard this time.
  menu.key('GPT-6.2 Sol'); menu.show('GPT-6.2 Sol'); env.timeout(100); await flush();
  assert.equal(store.data.conversationTones[keyOf(A)].tone, 'Gpt_62_Sol_Reasoning');
  assert.equal(lastBadge(store).tone, 'Gpt_62_Sol_Reasoning');
  assert.equal(content.snapshot().copilotMenu, 'Gpt_62_Sol_Reasoning');
  // The popup then picks GPT-6.1 Sol: the menu's earlier change doesn't override it.
  await store.chrome.storage.local.set({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_61_Sol_Reasoning', at: Date.now() } } }); await flush();
  socket.send(chat('Gpt_62_Sol_Reasoning')); await flush();
  assert.equal(toneSent(socket, 1), 'Gpt_61_Sol_Reasoning');
  assert.equal(store.data.conversationTones[keyOf(A)].tone, 'Gpt_61_Sol_Reasoning');
  // Picking the model the button already shows is a choice too: GPT-6.2 Sol again.
  menu.pick('GPT-6.2 Sol'); env.timeout(100); await flush();
  assert.equal(store.data.conversationTones[keyOf(A)].tone, 'Gpt_62_Sol_Reasoning');
});

test('untrusted, disabled, unrelated or refused picks are not choices', async () => {
  const store = createStore({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_61_Sol_Reasoning', at: 1 } } });
  const env = environment(store, { pathname: `/chat/conversation/${A}` }), menu = fakeMenu('GPT-6.1 Sol');
  env.addContent(menu.page); await flush(); env.timeout(0);
  const saved = () => store.data.conversationTones[keyOf(A)]?.tone;
  menu.pick('GPT-6.2 Sol', { isTrusted: false }); env.timeout(100); env.timeout(800); await flush();
  menu.pick('disabled'); menu.pick('workIQ'); env.timeout(100); env.timeout(800); await flush();
  assert.equal(saved(), 'Gpt_61_Sol_Reasoning');
  // Copilot refused the pick: its button still shows the old model when the wait ends.
  menu.pick('Auto'); env.timeout(100); env.timeout(800); await flush();
  assert.equal(saved(), 'Gpt_61_Sol_Reasoning');
  // A relabel without a pick is not a choice either.
  menu.show('Auto'); env.timeout(100); await flush();
  assert.equal(saved(), 'Gpt_61_Sol_Reasoning');
});

test('without a menu button found, a pick counts once the wait ends', async () => {
  const store = createStore();
  const env = environment(store, { pathname: `/chat/conversation/${A}` }), menu = fakeMenu('Auto', { withButton: false });
  env.addContent(menu.page); await flush(); env.timeout(0);
  menu.pick('Auto'); env.timeout(100); await flush();
  assert.equal(store.data.conversationTones?.[keyOf(A)], undefined);
  env.timeout(800); await flush();
  assert.equal(store.data.conversationTones[keyOf(A)].tone, 'Magic');
});
