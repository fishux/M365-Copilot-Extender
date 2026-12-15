const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const models = JSON.parse(fs.readFileSync(path.join(__dirname, '../src/models.json'), 'utf8'));
// Source core.js reads the model list the build normally inlines.
const load = (ctx, file) => {
  if (file === 'core.js') ctx.M365ExtenderModels = JSON.parse(JSON.stringify(models));
  return vm.runInContext(fs.readFileSync(path.join(__dirname, '../src', file), 'utf8'), ctx, { filename: file });
};
const loadBundle = (ctx, file) => vm.runInContext(fs.readFileSync(path.join(__dirname, '../extension', file), 'utf8'), ctx, { filename: file });
const settle = async () => { for (let i = 0; i < 12; i++) await Promise.resolve(); };
const clone = value => JSON.parse(JSON.stringify(value));
const chat = (tone = 'Magic', type = 4) => JSON.stringify({ type, target: 'chat', arguments: [{ tone, message: { text: 'PRIVATE PROMPT' }, optionsSets: ['keep-me'] }] }) + '\x1e';
const endpoint = 'wss://substrate.office.com/m365Copilot/Chathub/PRIVATE_ACCOUNT?access_token=PRIVATE_TOKEN&scenario=OfficeWebPaidCopilot';
const crypto = require('node:crypto');
const A = '11111111-aaaa-4aaa-8aaa-111111111111';
const B = '22222222-bbbb-4bbb-8bbb-222222222222';
const at = id => `${endpoint}&ConversationId=${id}`;
const keyOf = id => crypto.createHash('sha256').update(`m365-copilot-extender:${id}`).digest('hex').slice(0, 32);
const toneSent = (socket, index = 0) => JSON.parse(socket.sent[index].split('\x1e')[0]).arguments[0].tone;
const reply = (socket, item) => socket.receive(JSON.stringify({ type: 2, item }) + '\x1e');
// Hashing is async (WebCrypto), so give it real turns of the event loop.
const flush = async () => { for (let i = 0; i < 3; i++) { await settle(); await new Promise(resolve => setTimeout(resolve, 5)); } await settle(); };

function createStore(initial = {}) {
  const data = { ...initial }, listeners = [], tabMessages = [];
  const chrome = {
    storage: {
      local: {
        async get(keys) {
          if (typeof keys === 'string') keys = [keys];
          return Array.isArray(keys) ? Object.fromEntries(keys.filter(key => key in data).map(key => [key, data[key]])) : { ...data };
        },
        async remove(keys) {
          const changes = {};
          for (const key of [].concat(keys)) if (key in data) { changes[key] = { oldValue: data[key] }; delete data[key]; }
          if (Object.keys(changes).length) for (const listener of listeners) listener(changes, 'local');
        },
        async set(patch) {
          const changes = {};
          for (const [key, value] of Object.entries(patch)) { changes[key] = { oldValue: data[key], newValue: value }; data[key] = value; }
          for (const listener of listeners) listener(changes, 'local');
        }
      },
      onChanged: { addListener(listener) { listeners.push(listener); } }
    },
    runtime: { id: 'test-extension', onMessage: { addListener() {} }, async sendMessage(message) { tabMessages.push(JSON.parse(JSON.stringify(message))); } }
  };
  return { chrome, data, tabMessages };
}

function environment(store = createStore(), { bundled = false, pathname = '/chat' } = {}) {
  const messages = [], timers = new Map(), subscribers = [], contents = [];
  const origin = 'https://copilot.cloud.microsoft';
  let timerId = 0;
  // Shared by both worlds; tests may change pathname to simulate navigation.
  const location = { origin, pathname, get href() { return origin + this.pathname; } };
  class FakeSocket extends EventTarget {
    static OPEN = 1; static CONNECTING = 0; static CLOSED = 3;
    constructor(url) { super(); this.url = url; this.sent = []; this.readyState = 1; }
    send(data) { if (this.readyState === 0) throw new Error('InvalidStateError'); this.sent.push(data); }
    receive(data) { this.dispatchEvent(new MessageEvent('message', { data })); }
    close() { this.readyState = 3; this.dispatchEvent(new Event('close')); }
  }
  function world() {
    const sandbox = { console, URL, EventTarget, ArrayBuffer, Blob, TextEncoder, crypto: globalThis.crypto, location,
      setTimeout(fn, delay) { timers.set(++timerId, { fn, delay }); return timerId; },
      clearTimeout(id) { timers.delete(id); }, setInterval() {},
      addEventListener(type, listener) { if (type === 'message') subscribers.push({ sandbox, listener }); },
      postMessage(message) {
        messages.push(clone(message));
        for (const { sandbox: recipient, listener } of subscribers) queueMicrotask(() => listener({ source: vm.runInContext('window', recipient), origin, data: clone(message) }));
      }
    };
    sandbox.window = sandbox;
    return vm.createContext(sandbox);
  }
  const main = world(); main.WebSocket = FakeSocket;
  if (bundled) loadBundle(main, 'page-hook.js');
  else { load(main, 'core.js'); load(main, 'page-hook.js'); }
  // `page` may supply a fake document and MutationObserver; by default there is
  // none, and the bridge must run without touching page DOM.
  function addContent(page = {}) {
    const isolated = world();
    Object.assign(isolated, page);
    let snapshotListener;
    isolated.chrome = { ...store.chrome, runtime: { ...store.chrome.runtime, onMessage: { addListener(listener) { snapshotListener = listener; } } } };
    if (bundled) loadBundle(isolated, 'content.js');
    else { load(isolated, 'core.js'); load(isolated, 'content.js'); }
    isolated.snapshot = () => { let result; snapshotListener({ type: 'M365_EXTENDER_SNAPSHOT' }, { id: store.chrome.runtime.id }, value => { result = clone(value); }); return result; };
    isolated.send = message => { let result; snapshotListener(message, { id: store.chrome.runtime.id }, value => { result = clone(value); }); return result; };
    contents.push(isolated);
    return isolated;
  }

  return { main, addContent, store, messages, contents, FakeSocket, timers, location,
    timeout(delay) { for (const [id, timer] of [...timers]) if (timer.delay === delay) { timers.delete(id); timer.fn(); } } };
}

module.exports = { load, settle, flush, clone, chat, endpoint, createStore, environment, A, B, at, keyOf, toneSent, reply };
