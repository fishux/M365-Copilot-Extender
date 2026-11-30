const { test } = require('node:test');
const assert = require('node:assert/strict');
const { environment, createStore, flush, endpoint, chat, A, B, at, keyOf, toneSent, reply } = require('./harness.cjs');
const badge = store => store.tabMessages.filter(message => message.type === 'M365_EXTENDER_TAB').at(-1);
const meter = entries => ({ throttling: { metering: Object.fromEntries(Object.entries(entries).map(([key, value]) => [key, { remainingAllowance: value }])) } });

test('a saved model applies only to its chat and follows changes from other tabs', async () => {
  // A saved lowercase tone is sent in Copilot's own casing.
  const store = createStore({ conversationTones: { [keyOf(A)]: { tone: 'gpt_62_sol_reasoning', at: 1 } } });
  const env = environment(store); env.addContent(); await flush();
  const a = new env.main.WebSocket(at(A)), b = new env.main.WebSocket(at(B));
  a.send(chat()); b.send(chat());
  // Held until the conversation lookup answers.
  assert.equal(a.sent.length, 0);
  await flush();
  assert.equal(toneSent(a), 'Gpt_62_Sol_Reasoning');
  assert.equal(toneSent(b), 'Gpt_6_Sol_Reasoning');
  await store.chrome.storage.local.set({ conversationTones: {} }); await flush();
  a.send(chat()); assert.equal(toneSent(a, 1), 'Gpt_6_Sol_Reasoning');
});

test('readings follow the chat shown in the page, while allowances stay account-wide', async () => {
  const env = environment(createStore(), { pathname: '/chat' });
  const content = env.addContent(); await flush();
  const a = new env.main.WebSocket(at(A)); a.send(chat()); await flush();
  reply(a, { throttling: { numUserMessagesInConversation: 7, maxNumUserMessagesInConversation: 600, metering: { GPT61SolQueryDaily: { remainingAllowance: 30 } } } });
  await flush();
  // Before Copilot navigates to the new thread, the just-sent chat is current.
  assert.equal(content.snapshot().observed.conversation.used, 7);
  env.location.pathname = `/chat/conversation/${A}`;
  const b = new env.main.WebSocket(at(B)); b.send(chat()); await flush();
  reply(b, { throttling: { numUserMessagesInConversation: 2, maxNumUserMessagesInConversation: 600, metering: { GPT61SolQueryDaily: { remainingAllowance: 29 } } } });
  await flush();
  // The page still shows A: its own capacity, the latest account allowance.
  assert.equal(content.snapshot().observed.conversation.used, 7);
  assert.equal(content.snapshot().observed.metering.GPT61SolQueryDaily, 29);
  env.location.pathname = `/chat/conversation/${B}`;
  assert.equal(content.snapshot().observed.conversation.used, 2);
  env.location.pathname = '/chat';
  assert.equal(content.snapshot().observed.conversation, undefined);
  assert.equal(content.snapshot().observed.metering.GPT61SolQueryDaily, 29);
  // Back on A, a new socket in the same chat keeps its readings.
  env.location.pathname = `/chat/conversation/${A}`;
  new env.main.WebSocket(at(A)).send(chat()); await flush();
  assert.equal(content.snapshot().observed.conversation.used, 7);
});

test('a lost conversation lookup fails open once with a tagged warning', async () => {
  const env = environment(createStore());
  env.addContent(); await flush();
  env.contents[0].crypto = { subtle: { digest: () => new Promise(() => {}) } };
  const socket = new env.main.WebSocket(at('33333333-cccc-4ccc-8ccc-333333333333'));
  socket.send(chat()); assert.equal(socket.sent.length, 0);
  env.timeout(1500);
  assert.equal(toneSent(socket), 'Gpt_6_Sol_Reasoning');
  assert.equal(env.messages.find(message => message.code === 'conversation-unavailable').socketId, 1);
  // Later turns are no longer held.
  socket.send(chat()); assert.equal(socket.sent.length, 2);
});

test('every hook warning carries its socket and conversation', async () => {
  const env = environment(); const socket = new env.main.WebSocket(at(A));
  socket.send(chat()); env.timeout(1500); // settings-unavailable
  const closing = new env.main.WebSocket(endpoint); closing.send(chat());
  closing.readyState = 3; env.timeout(1500); // settings-unavailable, connection-closed
  new env.main.WebSocket(endpoint).send(new Uint8Array([1])); // binary-unsupported
  const warnings = env.messages.filter(message => message.kind === 'warning');
  assert.deepEqual(new Set(warnings.map(message => message.code)), new Set(['settings-unavailable', 'connection-closed', 'binary-unsupported']));
  for (const message of warnings) assert.equal(typeof message.socketId, 'number');
  assert.equal(warnings.find(message => message.code === 'settings-unavailable').conversationId, A);
});

test('the tab sends the toolbar its model, badge, name and lowest allowance', async () => {
  const store = createStore({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_61_Sol_Reasoning', at: 1 } } });
  const env = environment(store, { pathname: `/chat/conversation/${A}` }); const content = env.addContent(); await flush();
  const socket = new env.main.WebSocket(at(A)); socket.send(chat()); await flush();
  reply(socket, meter({ GPT61SolQueryDaily: 18, GPT61SolQueryWeekly: 9 })); await flush();
  assert.deepEqual(badge(store), { type: 'M365_EXTENDER_TAB', tone: 'Gpt_61_Sol_Reasoning', badge: '6.1S', label: 'GPT-6.1 Sol', remaining: 9, workIQ: false });
  await store.chrome.storage.local.set({ conversationTones: { [keyOf(A)]: { tone: 'Magic', at: 3 } } }); await flush();
  assert.deepEqual(badge(store), { type: 'M365_EXTENDER_TAB', tone: 'Magic', badge: 'A', label: 'Auto', remaining: null, workIQ: false });
  // A popup snapshot carries the build and re-sends the toolbar state.
  const before = store.tabMessages.length;
  assert.equal(content.snapshot().build, 'source');
  assert.equal(store.tabMessages.length, before + 1);
});

test('Copilot\'s own menu switches the chat when it changes; a later popup choice wins until it changes again', async () => {
  const store = createStore({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_61_Sol_Reasoning', at: 1 } } });
  const env = environment(store, { pathname: `/chat/conversation/${A}` }); env.addContent(); await flush();
  const socket = new env.main.WebSocket(at(A)); await flush();
  const turn = async tone => { socket.send(chat(tone)); await flush(); return toneSent(socket, socket.sent.length - 1); };
  assert.equal(await turn('Gpt_61_Sol_Reasoning'), 'Gpt_61_Sol_Reasoning');
  // The menu now says GPT-6.2 Sol: the turn, the saved choice and the badge follow.
  assert.equal(await turn('Gpt_62_Sol_Reasoning'), 'Gpt_62_Sol_Reasoning');
  assert.equal(store.data.conversationTones[keyOf(A)].tone, 'Gpt_62_Sol_Reasoning');
  assert.equal(badge(store).tone, 'Gpt_62_Sol_Reasoning');
  await store.chrome.storage.local.set({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_61_Sol_Reasoning', at: Date.now() } } }); await flush();
  assert.equal(await turn('Gpt_62_Sol_Reasoning'), 'Gpt_61_Sol_Reasoning');
  // Models the extension doesn't offer are ignored; the menu's Gpt_6_Sol_Chat is GPT-6 Sol, the default.
  assert.equal(await turn('Claude_Opus'), 'Gpt_61_Sol_Reasoning');
  assert.equal(await turn('Gpt_6_Sol_Chat'), 'Gpt_6_Sol_Reasoning');
  assert.equal(store.data.conversationTones[keyOf(A)], undefined);
});

test('a new chat takes the menu\'s model unless the popup chose one; the menu\'s Auto is its starting point', async () => {
  const C = '33333333-cccc-4ccc-8ccc-333333333333';
  for (const [native, popupTone, expected] of [
    ['Gpt_62_Sol_Reasoning', undefined, 'Gpt_62_Sol_Reasoning'],
    ['Magic', undefined, 'Gpt_6_Sol_Reasoning'],
    ['Gpt_62_Sol_Reasoning', 'Gpt_61_Sol_Reasoning', 'Gpt_61_Sol_Reasoning'],
  ]) {
    const store = createStore();
    const env = environment(store, { pathname: '/chat' }); const content = env.addContent(); await flush();
    const socket = new env.main.WebSocket(at(C)); await flush();
    if (popupTone) assert.deepEqual(content.send({ type: 'M365_EXTENDER_NEW_CHAT_TONE', tone: popupTone }), { ok: true });
    await flush();
    socket.send(chat(native)); await flush();
    assert.equal(toneSent(socket), expected, `${native} / ${popupTone}`);
    assert.equal(store.data.conversationTones?.[keyOf(C)]?.tone, expected === 'Gpt_6_Sol_Reasoning' ? undefined : expected);
  }
});

test('a menu change made after a reload is noticed from the chat\'s saved readings', async () => {
  const store = createStore({ conversationTones: { [keyOf(A)]: { tone: 'Gpt_61_Sol_Reasoning', at: 1 } } });
  const first = environment(store, { pathname: `/chat/conversation/${A}` }); first.addContent(); await flush();
  new first.main.WebSocket(at(A)).send(chat('Gpt_61_Sol_Reasoning')); await flush();
  first.timeout(250);
  assert.equal(store.data.conversationReadings[keyOf(A)].menuTone, 'gpt_61_sol_reasoning');
  const second = environment(store, { pathname: `/chat/conversation/${A}` }); second.addContent(); await flush();
  const after = new second.main.WebSocket(at(A)); after.send(chat('Gpt_62_Sol_Reasoning')); await flush();
  assert.equal(toneSent(after), 'Gpt_62_Sol_Reasoning');
  assert.equal(store.data.conversationTones[keyOf(A)].tone, 'Gpt_62_Sol_Reasoning');
});

test('each budget keeps the time it was last reported', async () => {
  const store = createStore();
  const env = environment(store, { pathname: `/chat/conversation/${A}` }); const content = env.addContent(); await flush();
  const socket = new env.main.WebSocket(at(A)); socket.send(chat()); await flush();
  reply(socket, meter({ GPT61SolQueryWeekly: 73, GPT62SolQueryWeekly: 69 })); await flush();
  const first = content.snapshot().observed.meteringAt;
  await new Promise(resolve => setTimeout(resolve, 15));
  // An included-scenario reply carries GPT-6.2 Sol's keys only.
  socket.send(chat()); await flush();
  reply(socket, meter({ GPT62SolQueryWeekly: 68 })); await flush();
  const { metering, meteringAt, quotaAt } = content.snapshot().observed;
  assert.deepEqual(metering, { GPT61SolQueryWeekly: 73, GPT62SolQueryWeekly: 68 });
  assert.equal(meteringAt.GPT61SolQueryWeekly, first.GPT61SolQueryWeekly);
  assert.equal(meteringAt.GPT62SolQueryWeekly, quotaAt);
  assert.ok(quotaAt > first.GPT62SolQueryWeekly);
  assert.deepEqual(JSON.parse(JSON.stringify(store.data.usage.meteringAt)), meteringAt);
});
