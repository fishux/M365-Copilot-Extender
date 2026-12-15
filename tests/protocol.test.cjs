const { test } = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');
const { load, clone, chat, endpoint } = require('./harness.cjs');
const context = vm.createContext({ URL }); load(context, 'core.js');
const core = context.M365ExtenderCore;
const sentTone = result => JSON.parse(result.data.split('\x1e')[0]).arguments[0].tone;
const meter = entries => core.parseMetering(Object.fromEntries(Object.entries(entries).map(([key, value]) => [key, { remainingAllowance: value }])));

test('rewrite sets every model\'s tone on types 1 and 4 and leaves everything else alone', () => {
  for (const model of core.MODELS) for (const type of [1, 4]) {
    const result = core.rewrite(chat('Gpt_6_Sol_Chat', type), model.tone);
    const frame = JSON.parse(result.data.slice(0, -1));
    assert.equal(frame.arguments[0].tone, model.tone);
    assert.deepEqual(frame.arguments[0].message, { text: 'PRIVATE PROMPT' });
    assert.deepEqual(clone(result.tones), [model.tone]);
  }
  const other = '{}\x1e{"type":6}\x1e{"type":1,"target":"Metrics","arguments":[{}]}\x1enot-json\x1e';
  const mixed = core.rewrite(other + chat(), core.DEFAULT_TONE);
  assert.ok(mixed.data.startsWith(other)); assert.ok(mixed.data.endsWith('\x1e')); assert.equal(mixed.chats, 1);
  assert.equal(core.rewrite(other, core.DEFAULT_TONE).data, other);
  const binary = new Uint8Array([1, 2]); assert.equal(core.rewrite(binary, core.DEFAULT_TONE).data, binary);
  for (const args of [null, {}, [], [null], [[]]]) {
    const data = JSON.stringify({ type: 4, target: 'chat', arguments: args });
    assert.equal(core.rewrite(data, core.DEFAULT_TONE).data, data);
  }
  // Unknown tones change nothing but still count the chat (fail open).
  assert.equal(core.rewrite(chat(), 'bogus').data, chat());
  assert.equal(core.rewrite(chat(), null).chats, 1);
  // An equivalent tone in any casing stays byte-identical.
  assert.equal(core.rewrite(chat('gpt_62_chat'), 'Gpt_62_Chat').data, chat('gpt_62_chat'));
  assert.equal(core.modelFor('gpt_62_sol_reasoning').tone, 'Gpt_62_Sol_Reasoning');
});

test('connectionInfo accepts only Chathub sockets and returns no credentials', () => {
  const id = '3F2504E0-4F89-11D3-9A0C-0305E82C3301';
  assert.deepEqual(clone(core.connectionInfo(endpoint + '&conversationid=' + id)), { scenario: 'OfficeWebPaidCopilot', conversationId: id.toLowerCase(), workIQ: false });
  for (const bad of ['short', '../../etc', id + '<script>']) assert.equal(core.connectionInfo(endpoint + '&ConversationId=' + encodeURIComponent(bad)).conversationId, null);
  for (const url of ['wss://evil.example/m365Copilot/Chathub/a', 'wss://substrate.office.com.evil.example/m365Copilot/Chathub/a', 'wss://substrate.office.com/telemetry', 'invalid']) assert.equal(core.connectionInfo(url), null);
  const work = endpoint.replace('scenario=OfficeWebPaidCopilot', 'Agent=WORK&scenario=officeweb');
  assert.deepEqual(clone(core.connectionInfo(work)), { scenario: 'officeweb', conversationId: null, workIQ: true });
});

test('Work IQ requests send the model\'s own tone, and a model without Work IQ as the default', () => {
  const workChat = (tone = 'Magic') => JSON.stringify({ type: 4, target: 'chat', arguments: [{ tone, gpts: [{ id: 'bizchat-as-gpt-scenario' }] }] }) + '\x1e';
  // The built-in agent on the request is enough, even without a Work IQ connection.
  for (const tone of ['Gpt_62_Sol_Reasoning', 'Gpt_62_Chat']) {
    const result = core.rewrite(workChat(), tone);
    assert.equal(sentTone(result), tone); assert.deepEqual(clone(result.tones), [tone]); assert.equal(result.workIQ, true);
  }
  assert.equal(sentTone(core.rewrite(chat(), 'Gpt_61_Sol_Reasoning', true)), 'Gpt_61_Sol_Reasoning');
  // A model listed without Work IQ is sent as the default in a Work IQ chat.
  const custom = vm.createContext({ URL, M365ExtenderModels: [{ tone: 'Gpt_62_Chat', workIQ: true, default: true, label: 'GPT-6.2', badge: '6.2', budgetPrefix: null },
    { tone: 'No_Work_IQ', workIQ: false, label: 'No Work IQ', badge: 'N', budgetPrefix: null }] });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../src/core.js'), 'utf8'), custom);
  const fallback = custom.M365ExtenderCore.rewrite(workChat(), 'No_Work_IQ');
  assert.equal(sentTone(fallback), 'Gpt_62_Chat'); assert.deepEqual(clone(fallback.tones), ['Gpt_62_Chat']);
  assert.equal(sentTone(custom.M365ExtenderCore.rewrite(chat(), 'No_Work_IQ')), 'No_Work_IQ');
});

test('badge text adds W for Work IQ, dropping the dot only when four characters are taken', () => {
  assert.deepEqual(['6.2', '6.2S', '6.1S', 'A'].map(badge => core.badgeText(badge, true)), ['6.2W', '62SW', '61SW', 'AW']);
  assert.equal(core.badgeText('6.2S', false), '6.2S');
});

test('each budgeted model reads only its own Daily and Weekly keys', () => {
  // A premium paid-scenario map: separate GPT-6.2 and GPT-6.1 Sol budgets beside …Word keys.
  const paid = meter({ GPT61SolQueryDaily: 38, GPT61SolQueryWeekly: 73, GPT61SolQueryDailyWord: 40,
    GPT62SolQueryDaily: 0, GPT62SolQueryWeekly: 69, GPT62SolQueryWeeklyWord: 75, ClaudeOpusQueryDaily: 39, Bad: -1, Text: '40' });
  assert.equal(paid.Bad, undefined); assert.equal(paid.Text, undefined);
  assert.deepEqual(clone(core.allowanceFor('Gpt_62_Sol_Reasoning', paid)), { daily: 0, weekly: 69 });
  assert.deepEqual(clone(core.allowanceFor('Gpt_61_Sol_Reasoning', paid)), { daily: 38, weekly: 73 });
  assert.equal(core.lowestAllowance('Gpt_62_Sol_Reasoning', paid), 0);
  for (const tone of ['Gpt_62_Chat', 'Magic']) assert.equal(core.allowanceFor(tone, paid), null);
  // An included-scenario map has only GPT-6.2 Sol's keys: GPT-6.1 Sol stays unknown.
  assert.equal(core.allowanceFor('Gpt_61_Sol_Reasoning', meter({ GPT62SolQueryDaily: 39 })), null);
});

test('allowance times: the newest of a model\'s keys, and saved keys without one use the reading time', () => {
  assert.equal(core.allowanceAt('Gpt_62_Sol_Reasoning', { GPT62SolQueryDaily: 5, GPT62SolQueryWeekly: 9 }), 9);
  assert.equal(core.allowanceAt('Gpt_62_Chat', { GPT62SolQueryDaily: 5 }), null);
  assert.deepEqual(clone(core.meteringTimes({ GPT61SolQueryDaily: 400 }, { GPT61SolQueryDaily: 1, GPT62SolQueryDaily: 2 }, 500)), { GPT61SolQueryDaily: 400, GPT62SolQueryDaily: 500 });
});

test('readMetadata takes only allowlisted fields from final and streaming records', () => {
  const item = { conversationExpiryTime: '2026-11-18T22:30:00+10:00',
    throttling: { metering: { GPT61SolQueryWeekly: { remainingAllowance: 0 } }, numUserMessagesInConversation: 3, maxNumUserMessagesInConversation: 600 },
    result: { value: 'OutOfCredits', message: 'PRIVATE REFUSAL' }, messages: [{ author: 'bot', contentOrigin: 'BotConnection', text: 'PRIVATE REPLY' }] };
  const output = clone(core.readMetadata({ type: 2, item }));
  assert.deepEqual(output, [{ expiresAt: '2026-11-18T12:30:00.000Z', metering: { GPT61SolQueryWeekly: 0 }, conversation: { used: 3, limit: 600 }, result: 'OutOfCredits', origin: 'BotConnection', final: true }]);
  assert.ok(!JSON.stringify(output).includes('PRIVATE'));
  assert.equal(core.readMetadata({ type: 1, target: 'update', arguments: [item] })[0].final, false);
  assert.deepEqual(clone(core.readMetadata({ type: 2, item: { result: { value: 'Weird' } } })), [{ result: 'Other', final: true }]);
  assert.deepEqual(clone(core.readMetadata({ type: 1, target: 'update', arguments: [{ throttling: {}, conversationExpiryTime: 'invalid' }] })), []);
});

test('capacity uses server counts, handles zero and clamps over-limit readings', () => {
  const view = (used, limit) => core.conversationView({ used, limit });
  assert.deepEqual([view(0, 800).percent, view(720, 800).nearLimit, view(900, 800).percent, view(0, 0).percent], [0, true, 100, null]);
  assert.match(view(900, 800).capacityTitle, /^0 messages remaining/);
  for (const value of [undefined, { used: -1, limit: 600 }, { used: 4, limit: '600' }]) assert.equal(core.conversationView(value).capacity, 'Awaiting reply');
});

test('expiry needs an explicit timezone and a real date, and labels the time left', () => {
  assert.equal(core.parseExpiry('2026-11-18T12:30:00.1234567Z'), '2026-11-18T12:30:00.123Z');
  for (const value of [null, 123456, 'tomorrow', '2026-11-18', '2026-11-18T12:30:00', '2026-02-30T00:00:00Z']) assert.equal(core.parseExpiry(value), null);
  const now = Date.parse('2026-10-19T00:00:00Z');
  const label = value => core.conversationView(null, value, now);
  assert.deepEqual(['2026-10-19T00:10:00Z', '2026-10-20T00:00:00Z', '2026-11-18T00:00:00Z', '2026-10-18T00:00:00Z'].map(value => label(value).expiryText.split(' · ')[1]), ['<1h', '24h', '30d', 'Passed']);
  assert.equal(label(null).expiryText, 'Not reported');
  // Under a day left, or already passed, is flagged.
  assert.deepEqual(['2026-10-19T23:59:00Z', '2026-10-18T00:00:00Z', '2026-10-20T00:00:00Z', null].map(value => label(value).expiresSoon), [true, true, false, false]);
});

test('newest keeps the 2000 most recently touched entries', () => {
  const entries = Object.fromEntries(Array.from({ length: 2003 }, (_, index) => [`k${index}`, { at: index }]));
  const kept = core.newest({ ...entries, legacy: {} });
  assert.equal(Object.keys(kept).length, 2000);
  assert.ok(kept.k2002 && kept.k3 && !kept.k2 && !kept.legacy);
});
