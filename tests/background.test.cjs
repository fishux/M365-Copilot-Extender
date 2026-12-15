const { test } = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');
const { createStore, settle } = require('./harness.cjs');

// Runs the actual packaged worker with a recording chrome.action and a canvas stub.
function worker(store = createStore()) {
  const calls = [], listeners = {};
  class FakeContext {
    constructor(size) { this.size = size; this.fills = []; }
    scale() {} beginPath() {} roundRect() {} fill() { this.fills.push(this.fillStyle); } stroke() {} arc() {}
    createLinearGradient() { const stops = []; return { stops, addColorStop: (_, color) => stops.push(color) }; }
    getImageData() { return { size: this.size, fills: this.fills.map(fill => fill.stops || fill) }; }
  }
  const record = name => async details => { calls.push({ name, ...JSON.parse(JSON.stringify(details)) }); };
  const chrome = {
    ...store.chrome,
    runtime: { id: 'test-extension', onMessage: { addListener(fn) { listeners.message = fn; } }, onInstalled: { addListener(fn) { listeners.installed = fn; } } },
    tabs: { onUpdated: { addListener(fn) { listeners.updated = fn; } } },
    action: Object.fromEntries(['setBadgeText', 'setBadgeBackgroundColor', 'setBadgeTextColor', 'setTitle', 'setIcon'].map(name => [name, record(name)]))
  };
  const context = vm.createContext({ chrome, console, OffscreenCanvas: class { constructor(w) { this.w = w; } getContext() { return new FakeContext(this.w); } }, Path2D: class {} });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../extension/background.js'), 'utf8'), context);
  const send = (message, tabId = 5) => listeners.message(message, { id: 'test-extension', tab: { id: tabId } }, () => {});
  const last = (name, tabId) => calls.filter(call => call.name === name && call.tabId === tabId).at(-1);
  return { calls, listeners, send, last, store };
}

test('global badge shows the fixed default model', async () => {
  const env = worker(); await settle();
  assert.equal(env.last('setBadgeText').text, '6.2');
  assert.match(env.last('setTitle').title, /Default: GPT-6\.2$/);
});

test('tab badge colour and icon turn orange at 20 and red at 10 or below', async () => {
  const env = worker(); await settle();
  const cases = [[null, '#6254d9', 'path'], [21, '#6254d9', 'path'], [20, '#e07b16', 'warn'], [11, '#e07b16', 'warn'], [10, '#d93025', 'critical'], [0, '#d93025', 'critical']];
  for (const [remaining, color, icon] of cases) {
    env.send({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_61_Sol_Reasoning', remaining }); await settle();
    assert.equal(env.last('setBadgeBackgroundColor', 5).color, color, `remaining ${remaining}`);
    assert.equal(env.last('setBadgeText', 5).text, '6.1S');
    const setIcon = env.last('setIcon', 5);
    if (icon === 'path') assert.deepEqual(setIcon.path, { 16: 'icons/icon16.png', 32: 'icons/icon32.png' });
    else assert.deepEqual(setIcon.imageData[16].fills[0], icon === 'warn' ? ['#f7a94f', '#d9690f'] : ['#f2665c', '#c5221f']);
  }
  assert.match(env.last('setTitle', 5).title, /GPT-6\.1 Sol · 0 messages left/);
});

test('tab badge resets when the tab navigates and ignores foreign or malformed messages', async () => {
  const env = worker(); await settle();
  env.send({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_62_Sol_Reasoning', remaining: 3 }); await settle();
  env.listeners.updated(5, { status: 'loading' }); await settle();
  assert.equal(env.last('setBadgeText', 5).text, null);
  assert.deepEqual(env.last('setIcon', 5).path, { 16: 'icons/icon16.png', 32: 'icons/icon32.png' });
  const before = env.calls.length;
  env.listeners.message({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_62_Chat' }, { id: 'someone-else', tab: { id: 5 } });
  env.listeners.message({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_62_Chat' }, { id: 'test-extension' });
  await settle();
  assert.equal(env.calls.length, before);
  env.send({ type: 'M365_EXTENDER_TAB', tone: 'not-a-model', remaining: -4 }); await settle();
  assert.equal(env.last('setBadgeBackgroundColor', 5).color, '#6254d9');
});

test('a Work IQ tab adds W to the badge, dropping the dot when it needs the room', async () => {
  const env = worker(); await settle();
  env.send({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_62_Chat', remaining: null, workIQ: true }); await settle();
  assert.equal(env.last('setBadgeText', 5).text, '6.2W');
  assert.match(env.last('setTitle', 5).title, /GPT-6\.2 · Work IQ$/);
  env.send({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_62_Sol_Reasoning', badge: '6.2S', remaining: 30, workIQ: true }); await settle();
  assert.equal(env.last('setBadgeText', 5).text, '62SW');
  assert.match(env.last('setTitle', 5).title, /GPT-6\.2 Sol · Work IQ · 30 messages left$/);
  // Only a literal true counts; anything else is a normal tab.
  env.send({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_62_Sol_Reasoning', remaining: null, workIQ: 'yes' }); await settle();
  assert.equal(env.last('setBadgeText', 5).text, '6.2S');
});

test('the tab\'s own badge text and name win, so a worker on an older model list still shows a new model', async () => {
  const env = worker(); await settle();
  env.send({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_99_Sol_Reasoning', badge: '9.9S', label: 'GPT-9.9 Sol', remaining: 37 }); await settle();
  assert.equal(env.last('setBadgeText', 5).text, '9.9S');
  assert.match(env.last('setTitle', 5).title, /GPT-9\.9 Sol · 37 messages left$/);
  // Anything too long or not plain text falls back to the worker's own list.
  env.send({ type: 'M365_EXTENDER_TAB', tone: 'Gpt_62_Sol_Reasoning', badge: '<b>long</b>', label: 42, remaining: null }); await settle();
  assert.equal(env.last('setBadgeText', 5).text, '6.2S');
  assert.match(env.last('setTitle', 5).title, /GPT-6\.2 Sol$/);
});

test('the worker tells the popup its build, and only the popup', async () => {
  const env = worker(); await settle();
  const build = /shared\.build = "([0-9a-f]{12})";/.exec(fs.readFileSync(path.join(__dirname, '../extension/background.js'), 'utf8'))?.[1];
  const replies = [];
  env.listeners.message({ type: 'M365_EXTENDER_BUILD' }, { id: 'test-extension' }, reply => replies.push(reply));
  env.listeners.message({ type: 'M365_EXTENDER_BUILD' }, { id: 'test-extension', tab: { id: 5 } }, reply => replies.push(reply));
  env.listeners.message({ type: 'M365_EXTENDER_BUILD' }, { id: 'someone-else' }, reply => replies.push(reply));
  assert.deepEqual(JSON.parse(JSON.stringify(replies)), [{ build }]);
});

test('an install or update clears settings older versions left and chats saved on retired models', async () => {
  const store = createStore({ selectedTone: 'Gpt_6_Sol_Reasoning', inPageEnabled: true, workIQOff: true, usage: { quotaAt: 1 },
    conversationTones: { a: { tone: 'Gpt_6_Sol_Reasoning', at: 1 }, b: { tone: 'Magic', at: 2 }, c: { tone: 'gpt_61_sol_reasoning', at: 3 }, d: null } });
  const env = worker(store); await settle();
  env.listeners.installed({ reason: 'update' }); await settle();
  assert.deepEqual(Object.keys(store.data).sort(), ['conversationTones', 'usage']);
  assert.deepEqual(JSON.parse(JSON.stringify(store.data.conversationTones)), { c: { tone: 'gpt_61_sol_reasoning', at: 3 } });
  // Nothing to clear: conversationTones isn't rewritten.
  const clean = createStore({ conversationTones: { c: { tone: 'Gpt_62_Chat', at: 1 } } }); let writes = 0;
  const set = clean.chrome.storage.local.set; clean.chrome.storage.local.set = async patch => { writes++; return set(patch); };
  const fresh = worker(clean); await settle();
  fresh.listeners.installed({ reason: 'install' }); await settle();
  assert.equal(writes, 0);
});
