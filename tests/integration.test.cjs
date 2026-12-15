const { test } = require('node:test');
const assert = require('node:assert/strict');
const { settle, flush, chat, endpoint, environment, createStore, clone, A, at, keyOf, toneSent, reply } = require('./harness.cjs');
const quota = entries => ({ throttling: { metering: Object.fromEntries(Object.entries(entries).map(([key, value]) => [key, { remainingAllowance: value }])) } });

test('the default applies before the first chat; native identity, constants and subclassing survive', async () => {
  const env = environment(); env.addContent(); await settle();
  const socket = new env.main.WebSocket(endpoint); socket.send(chat()); await settle();
  assert.equal(toneSent(socket), 'Gpt_62_Chat');
  assert.ok(socket instanceof env.main.WebSocket); assert.ok(socket instanceof env.FakeSocket);
  assert.equal(env.main.WebSocket.OPEN, 1);
  class SubSocket extends env.main.WebSocket {} assert.ok(new SubSocket(endpoint) instanceof SubSocket);
  assert.equal(env.contents[0].snapshot().observed.appliedTone, 'Gpt_62_Chat');
});

test('the packaged bundles run with no global core, including a chat sent before settings load', async () => {
  const store = createStore(); let resolve;
  store.chrome.storage.local.get = () => new Promise(done => { resolve = done; });
  const env = environment(store, { bundled: true }); const content = env.addContent();
  assert.equal(env.main.M365ExtenderCore, undefined); assert.equal(content.M365ExtenderCore, undefined);
  const socket = new env.main.WebSocket(endpoint);
  socket.send('{}\x1e'); socket.send(chat()); socket.send('{"type":6}\x1e');
  // The chat and everything after it wait, in order, for saved settings.
  assert.equal(socket.sent.length, 1);
  resolve({}); await settle();
  assert.equal(socket.sent.length, 3); assert.equal(toneSent(socket, 1), 'Gpt_62_Chat'); assert.equal(socket.sent[2], '{"type":6}\x1e');
  assert.equal(content.snapshot().hookReady, true);
});

test('without settings the hook fails open: timeout, closed socket, native errors and a failed read', async () => {
  const env = environment(); const socket = new env.main.WebSocket(endpoint);
  socket.send(chat()); env.timeout(1500);
  assert.equal(socket.sent[0], chat());
  env.addContent(); await settle(); socket.send(chat());
  assert.equal(toneSent(socket, 1), 'Gpt_62_Chat');
  const closing = environment(); const pending = new closing.main.WebSocket(endpoint);
  pending.readyState = 0; assert.throws(() => pending.send(chat()), /InvalidStateError/);
  pending.readyState = 1; pending.send(chat()); pending.close(); closing.timeout(1500);
  assert.equal(pending.sent.length, 0);
  assert.throws(() => closing.main.WebSocket.prototype.send.call({}, chat()));
  const store = createStore(); store.chrome.storage.local.get = async () => { throw new Error('storage unavailable'); };
  const failed = environment(store); failed.addContent(); await settle();
  const passed = new failed.main.WebSocket(endpoint); passed.send(chat()); await settle();
  assert.equal(passed.sent[0], chat());
  assert.ok(!failed.messages.some(message => message.kind === 'applied'));
  assert.match(failed.contents[0].snapshot().observed.warning, /Preferences unavailable/);
});

test('unrelated sockets pass through byte-for-byte; bridge messages carry no private payloads', async () => {
  const env = environment(); env.addContent(); await settle();
  const other = new env.main.WebSocket('wss://other.example/socket'); other.send(chat());
  assert.equal(other.sent[0], chat());
  const socket = new env.main.WebSocket(endpoint); socket.send(chat());
  reply(socket, { messages: [{ author: 'bot', contentOrigin: 'DeepLeo', text: 'PRIVATE REPLY' }], result: { value: 'Success', message: 'PRIVATE RESULT' } });
  await settle(); assert.ok(!JSON.stringify(env.messages).includes('PRIVATE'));
});

test('a chat\'s model reaches every tab and a restart; changes during startup are not overwritten', async () => {
  const store = createStore();
  const a = environment(store), b = environment(store);
  a.addContent(); b.addContent(); await flush();
  await store.chrome.storage.local.set({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_62_Sol_Reasoning', at: 1 } } }); await flush();
  const restarted = environment(store); restarted.addContent(); await flush();
  for (const env of [a, b, restarted]) {
    const socket = new env.main.WebSocket(at(A)); socket.send(chat()); await flush();
    assert.equal(toneSent(socket), 'Gpt_62_Sol_Reasoning');
  }
  let resolve; store.chrome.storage.local.get = () => new Promise(r => { resolve = r; });
  const late = environment(store); late.addContent();
  await store.chrome.storage.local.set({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_61_Sol_Reasoning', at: 2 } } });
  resolve({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_62_Sol_Reasoning', at: 1 } } }); await flush();
  const socket = new late.main.WebSocket(at(A)); socket.send(chat()); await flush();
  assert.equal(toneSent(socket), 'Gpt_61_Sol_Reasoning');
});

test('allowances: zero counts, older sockets are ignored, partial readings merge, and every tab sees them', async () => {
  const store = createStore();
  const env = environment(store); const content = env.addContent(); await settle();
  const first = new env.main.WebSocket(endpoint); first.send(chat()); await settle();
  reply(first, quota({ GPT61SolQueryDaily: 0, GPT61SolQueryWeekly: 70 })); await settle();
  assert.equal(content.snapshot().observed.metering.GPT61SolQueryDaily, 0);
  const second = new env.main.WebSocket(endpoint); second.send(chat()); await settle();
  reply(second, quota({ GPT61SolQueryDaily: 5 })); reply(first, quota({ GPT61SolQueryDaily: 30 })); await settle();
  reply(second, { result: { value: 'Success' } }); await settle();
  assert.deepEqual(content.snapshot().observed.metering, { GPT61SolQueryDaily: 5, GPT61SolQueryWeekly: 70 });
  assert.deepEqual(clone(store.data.usage.metering), { GPT61SolQueryDaily: 5, GPT61SolQueryWeekly: 70 });
  // A tab opened later shows the last reported allowance at once.
  const later = environment(store).addContent(); await settle();
  assert.deepEqual(later.snapshot().observed.metering, { GPT61SolQueryDaily: 5, GPT61SolQueryWeekly: 70 });
});

test('a reply\'s readings stay until valid replacements arrive, and a send on a new socket starts fresh', async () => {
  const env = environment();
  const content = env.addContent(); await settle();
  const socket = new env.main.WebSocket(endpoint); socket.send(chat()); await settle();
  reply(socket, { conversationExpiryTime: '2026-11-18T12:00:00Z', result: { value: 'Success' }, messages: [{ author: 'bot', contentOrigin: 'DeepLeo' }],
    throttling: { numUserMessagesInConversation: 2, maxNumUserMessagesInConversation: 600 } });
  await settle(); const original = content.snapshot().observed;
  // Sparse or invalid replies, streaming updates and idle sockets change nothing.
  reply(socket, {}); reply(socket, { conversationExpiryTime: 'invalid', throttling: { metering: {} } });
  socket.receive('{"type":1,"target":"update","arguments":[{"messages":[]}]}\x1e');
  const idle = new env.main.WebSocket(endpoint);
  reply(idle, { result: { value: 'Throttled' } }); await settle();
  assert.deepEqual(content.snapshot().observed, original);
  socket.send(chat()); await settle(); assert.deepEqual(content.snapshot().observed, original);
  reply(socket, { conversationExpiryTime: '2026-11-19T12:00:00Z', throttling: { numUserMessagesInConversation: 3, maxNumUserMessagesInConversation: 600 } });
  await settle();
  const updated = content.snapshot().observed;
  assert.equal(updated.conversation.used, 3); assert.equal(updated.expiresAt, '2026-11-19T12:00:00.000Z'); assert.equal(updated.origin, 'DeepLeo');
  idle.send(chat()); await settle();
  assert.equal(content.snapshot().observed.conversation, undefined);
  // Late replies on the older socket no longer count.
  reply(socket, { result: { value: 'ForbiddenRequest' } }); await settle();
  assert.equal(content.snapshot().observed.result, undefined);
  // Connections without a conversation ID save nothing per chat.
  assert.deepEqual(Object.keys(env.store.data), []);
});

test('a Work IQ chat sends its model\'s own tone, sends a model without Work IQ as the default, and remembers Work IQ', async () => {
  const B = '22222222-bbbb-4bbb-8bbb-222222222222';
  const work = id => `wss://substrate.office.com/m365Copilot/Chathub/PRIVATE_ACCOUNT?access_token=PRIVATE_TOKEN&agent=work&scenario=officeweb&ConversationId=${id}`;
  const store = createStore({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_62_Sol_Reasoning', at: 1 }, [keyOf(B)]: { tone: 'Gpt_61_Sol_Reasoning', at: 1 } } });
  const env = environment(store, { pathname: `/chat/conversation/${A}` }); const content = env.addContent(); await flush();
  const socket = new env.main.WebSocket(work(A)); socket.send(chat('Gpt_62_Chat')); await flush();
  assert.equal(toneSent(socket), 'Gpt_62_Sol_Reasoning');
  const observed = content.snapshot().observed;
  assert.equal(observed.workIQ, true); assert.equal(observed.appliedTone, 'Gpt_62_Sol_Reasoning'); assert.equal(observed.scenario, 'officeweb');
  const tab = store.tabMessages.at(-1); assert.equal(tab.tone, 'Gpt_62_Sol_Reasoning'); assert.equal(tab.badge, '6.2S'); assert.equal(tab.workIQ, true);
  env.timeout(250);
  assert.equal(store.data.conversationReadings[keyOf(A)].workIQ, true);
  // GPT-6.1 Sol has no Work IQ version: the default goes out, and the badge says so.
  env.location.pathname = `/chat/conversation/${B}`;
  const other = new env.main.WebSocket(work(B)); other.send(chat()); await flush();
  assert.equal(toneSent(other), 'Gpt_62_Chat');
  assert.equal(store.tabMessages.at(-1).tone, 'Gpt_62_Chat');
  // A new chat opened with Work IQ off is not Work IQ.
  env.location.pathname = '/chat';
  new env.main.WebSocket(at('33333333-cccc-4ccc-8ccc-333333333333')); await flush();
  assert.equal(content.snapshot().observed.workIQ, false);
});

test('a chat\'s last readings are saved under a hash and shown in a new tab', async () => {
  const store = createStore();
  const env = environment(store, { pathname: `/chat/conversation/${A}` }); env.addContent(); await flush();
  const socket = new env.main.WebSocket(at(A)); socket.send(chat()); await flush();
  reply(socket, { result: { value: 'Success' }, messages: [{ author: 'bot', contentOrigin: 'DeepLeo' }],
    conversationExpiryTime: '2026-11-18T12:00:00Z', throttling: { numUserMessagesInConversation: 4, maxNumUserMessagesInConversation: 600 } });
  await flush(); env.timeout(250);
  assert.deepEqual(clone(store.data.conversationReadings[keyOf(A)].conversation), { used: 4, limit: 600 });
  const content = environment(store, { pathname: `/chat/conversation/${A}` }).addContent(); await flush();
  const snapshot = content.snapshot();
  assert.deepEqual(snapshot.conversation, { key: keyOf(A) });
  assert.equal(snapshot.observed.appliedTone, 'Gpt_62_Chat'); assert.equal(snapshot.observed.origin, 'DeepLeo');
  assert.equal(snapshot.observed.conversation.used, 4); assert.equal(snapshot.observed.expiresAt, '2026-11-18T12:00:00.000Z');
  // The raw conversation ID never reaches storage or the popup.
  assert.ok(!JSON.stringify([snapshot, store.data]).includes(A));
});

test('a model chosen on a new chat before its first message is applied and saved', async () => {
  const env = environment(createStore());
  const content = env.addContent(); await flush();
  assert.deepEqual(content.snapshot().newChat, { tone: null, workIQ: false });
  // Copilot opens the socket before the first send.
  const socket = new env.main.WebSocket(at(A)); await flush();
  assert.deepEqual(content.send({ type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_62_Sol_Reasoning' }), { ok: true });
  await flush();
  socket.send(chat()); await flush();
  assert.equal(toneSent(socket), 'Gpt_62_Sol_Reasoning');
  assert.equal(env.store.data.conversationTones[keyOf(A)].tone, 'Gpt_62_Sol_Reasoning');
  // Once the chat exists the new-chat path is closed.
  env.location.pathname = '/chat/conversation/' + A;
  assert.deepEqual(content.send({ type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: 'Gpt_62_Chat' }), { ok: false });
});

test('a chat saved on a retired model (GPT-6 Sol, Auto) falls back to the default', async () => {
  for (const tone of ['Gpt_5_5_Reasoning', 'Gpt_6_Sol_Reasoning', 'Magic']) {
    const env = environment(createStore({ conversationTones: { [keyOf(A)]: { tone, at: 2 } } }));
    env.addContent(); await flush();
    const socket = new env.main.WebSocket(at(A)); socket.send(chat()); await flush();
    assert.equal(toneSent(socket), 'Gpt_62_Chat', tone);
  }
});
