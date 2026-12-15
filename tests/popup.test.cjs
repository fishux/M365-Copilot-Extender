const { test } = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const { load, settle, createStore, clone } = require('./harness.cjs');

function popup(store, snapshot, workerReply = { build: 'source' }) {
  let callbacks, state, onMessage;
  const sent = [];
  const runtime = { ...store.chrome.runtime, onMessage: { addListener(listener) { onMessage = listener; } }, async sendMessage(message) { assert.equal(message.type, 'M365_EXTENDER_BUILD'); return await workerReply; } };
  const chrome = { ...store.chrome, runtime, tabs: { async query() { return [{ id: 7 }]; }, async sendMessage(id, message) {
    assert.equal(id, 7);
    if (message.type === 'M365_EXTENDER_NEW_CHAT_TONE') { sent.push(clone(message)); return { ok: true }; }
    assert.equal(message.type, 'M365_EXTENDER_SNAPSHOT'); return await snapshot;
  } } };
  const timers = [];
  const context = vm.createContext({ chrome, document: { getElementById() { return {}; } }, setInterval() {},
    setTimeout(fn) { timers.push(fn); return timers.length; } });
  load(context, 'core.js');
  context.M365ExtenderPanel = { mount(host, handlers) { callbacks = handlers; return { update(next) { state = clone(next); } }; } };
  load(context, 'popup.js');
  const runTimers = () => { for (const fn of timers.splice(0)) fn(); };
  return { callbacks, chrome, runTimers, sent, state: () => state, notify: (message, tab) => onMessage(message, { id: store.chrome.runtime.id, tab }) };
}
const KEY = 'a'.repeat(32);
const inChat = { build: 'source', hookReady: true, observed: { scenario: 'OfficeWebPaidCopilot', metering: { GPT61SolQueryDaily: 6 }, quotaAt: 100 }, conversation: { key: KEY } };

test('popup saves a model for the chat under its hashed key, and the default removes it', async () => {
  const store = createStore({ selectedTone: 'Gpt_5_5_Reasoning' });
  const view = popup(store, inChat); await settle();
  assert.equal(view.state().tone, 'Gpt_62_Chat'); assert.equal(view.state().observed.metering.GPT61SolQueryDaily, 6);
  await view.callbacks.onConversationSelect('Gpt_62_Sol_Reasoning'); await settle();
  assert.equal(store.data.conversationTones[KEY].tone, 'Gpt_62_Sol_Reasoning');
  assert.equal(view.state().conversationTone, 'Gpt_62_Sol_Reasoning');
  assert.equal(store.data.selectedTone, 'Gpt_5_5_Reasoning');
  await view.callbacks.onConversationSelect('Gpt_62_Chat'); await settle();
  assert.deepEqual(clone(store.data.conversationTones), {});
  assert.equal(view.state().conversationTone, null);
  // Outside a known conversation there is nothing to save against.
  const outside = createStore();
  await popup(outside, { ...inChat, conversation: null }).callbacks.onConversationSelect('Gpt_62_Sol_Reasoning'); await settle();
  assert.equal(outside.data.conversationTones, undefined);
});
test('popup startup resolves changed and unchanged settings independently', async () => {
  const store = createStore(); let resolve;
  store.chrome.storage.local.get = () => new Promise(r => { resolve = r; });
  const view = popup(store, inChat);
  await store.chrome.storage.local.set({ conversationTones: { [KEY]: { tone: 'Gpt_62_Sol_Reasoning', at: 2 } } });
  resolve({ conversationTones: { [KEY]: { tone: 'Gpt_61_Sol_Reasoning', at: 1 } }, usage: { metering: { GPT61SolQueryDaily: 40 }, quotaAt: 200 } }); await settle();
  assert.equal(view.state().conversationTone, 'Gpt_62_Sol_Reasoning');
  assert.equal(view.state().observed.metering.GPT61SolQueryDaily, 40);
});
test('popup retains the chat model and reports a failed settings write', async () => {
  const store = createStore({ conversationTones: { [KEY]: { tone: 'Gpt_61_Sol_Reasoning', at: 1 } } }); const view = popup(store, inChat); await settle();
  store.chrome.storage.local.set = async () => { throw new Error('No write'); };
  await view.callbacks.onConversationSelect('Gpt_62_Sol_Reasoning'); await settle();
  assert.equal(view.state().conversationTone, 'Gpt_61_Sol_Reasoning'); assert.match(view.state().error, /Could not save/);
});
test('popup shows saved allowances outside Copilot and prefers the newer reading', async () => {
  const store = createStore({ usage: { metering: { GPT61SolQueryDaily: 12 }, quotaAt: 50 } });
  const offTab = popup(store, Promise.reject(new Error('No tab'))); await settle();
  assert.equal(offTab.state().connected, false);
  assert.equal(offTab.state().observed.metering.GPT61SolQueryDaily, 12);
  // The tab's reading (quotaAt 100) is newer than the saved one.
  const onTab = popup(store, inChat); await settle();
  assert.equal(onTab.state().observed.metering.GPT61SolQueryDaily, 6);
});
test('popup warns when the toolbar worker or the Copilot tab runs another build', async () => {
  const current = popup(createStore(), inChat); await settle();
  assert.equal(current.state().outdated, '');
  // An updated popup with a worker that wasn't reloaded (old workers don't answer).
  const staleWorker = popup(createStore(), inChat, Promise.reject(new Error('No response'))); await settle();
  assert.match(staleWorker.state().outdated, /Reload it on the extensions page, then reload Copilot/);
  // The extension was reloaded but the tab still runs the old content script.
  const { build, ...oldTab } = inChat;
  const staleTab = popup(createStore(), oldTab); await settle();
  assert.match(staleTab.state().outdated, /Reload the tab/);
  // Away from Copilot only the worker matters.
  const offTab = popup(createStore(), Promise.reject(new Error('No tab'))); await settle();
  assert.equal(offTab.state().outdated, '');
});
test('popup re-reads its tab when that tab reports a change', async () => {
  let snapshot = { ...inChat, workIQSwitch: 'on', observed: { ...inChat.observed, workIQ: true } };
  const store = createStore(); const view = popup(store, { then: (resolve) => resolve(snapshot) }); await settle();
  assert.equal(view.state().observed.workIQ, true); assert.equal(view.state().workIQSwitch, 'on');
  snapshot = { ...snapshot, workIQSwitch: 'off', observed: { ...inChat.observed, workIQ: false } };
  // Another tab's notice is ignored; the active tab's triggers a re-read.
  view.notify({ type: 'M365_EXTENDER_TAB_CHANGED' }, { id: 8 }); view.runTimers(); await settle();
  assert.equal(view.state().workIQSwitch, 'on');
  view.notify({ type: 'M365_EXTENDER_TAB_CHANGED' }, { id: 7 }); view.runTimers(); await settle();
  assert.equal(view.state().observed.workIQ, false); assert.equal(view.state().workIQSwitch, 'off');
});
test('popup Work IQ toggle: picks the model with Work IQ in a new chat, turns it off again, and does nothing in a sent chat', async () => {
  let snapshot = { ...inChat, conversation: null, newChat: { tone: null, workIQ: false } };
  const view = popup(createStore(), { then: resolve => resolve(snapshot) }); await settle();
  await view.callbacks.onWorkIQToggle('Gpt_62_Sol_Reasoning'); await settle();
  assert.deepEqual(view.sent.at(-1), { type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_62_Sol_Reasoning', workIQ: true });
  snapshot = { ...snapshot, newChat: { tone: 'Gpt_62_Sol_Reasoning', workIQ: true } };
  view.notify({ type: 'M365_EXTENDER_TAB_CHANGED' }, { id: 7 }); view.runTimers(); await settle();
  assert.deepEqual(view.state().newChat, { tone: 'Gpt_62_Sol_Reasoning', workIQ: true });
  // Picking another model keeps Work IQ on (the tab drops it for a model without it).
  await view.callbacks.onConversationSelect('Gpt_62_Chat'); await settle();
  assert.deepEqual(view.sent.at(-1), { type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_62_Chat', workIQ: true });
  // The toggle on the model already using Work IQ turns it off.
  await view.callbacks.onWorkIQToggle('Gpt_62_Sol_Reasoning'); await settle();
  assert.deepEqual(view.sent.at(-1), { type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_62_Sol_Reasoning', workIQ: false });
  // A sent chat keeps the Work IQ it started with.
  const count = view.sent.length;
  const sentChat = popup(createStore(), inChat); await settle();
  await sentChat.callbacks.onWorkIQToggle('Gpt_62_Chat'); await settle();
  assert.equal(sentChat.sent.length, 0); assert.equal(view.sent.length, count);
});
