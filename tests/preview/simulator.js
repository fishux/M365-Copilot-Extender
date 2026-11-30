const fixtureSocket = new WebSocket('wss://substrate.office.com/m365Copilot/Chathub/fixture?scenario=OfficeWebPaidCopilot&ConversationId=0f0e0d0c-0b0a-4908-8706-050403020100');
window.simulateReply = (daily = 32, weekly = 58, absent = false) => {
  fixtureSocket.send(JSON.stringify({ type: 4, target: 'chat', arguments: [{ tone: 'Magic', message: { text: 'Fixture' } }] }) + '\x1e');
  fixtureSocket.receive({ type: 2, item: {
    result: { value: daily === 0 ? 'OutOfCredits' : 'Success' },
    conversationExpiryTime: new Date(Date.now() + 30 * 86_400_000).toISOString(),
    throttling: { numUserMessagesInConversation: 4, maxNumUserMessagesInConversation: 600,
      // A paid-scenario map carries both budgets; GPT-6.2 Sol's stays at 38 / 70 here.
      ...(absent ? {} : { metering: { GPT61SolQueryDaily: { remainingAllowance: daily }, GPT61SolQueryWeekly: { remainingAllowance: weekly },
        GPT62SolQueryDaily: { remainingAllowance: 38 }, GPT62SolQueryWeekly: { remainingAllowance: 70 }, GPT62SolQueryWeeklyWord: { remainingAllowance: 75 } } }) },
    messages: [{ author: 'bot', contentOrigin: daily === 0 ? 'BotConnection' : 'DeepLeo', text: 'Simulated response' }]
  } });
};
document.getElementById('send').addEventListener('click', () => simulateReply());
document.getElementById('cap').addEventListener('click', () => simulateReply(0, 0));
document.getElementById('absent').addEventListener('click', () => simulateReply(32, 58, true));
window.simulateConversation = (used, limit, expiry) => fixtureSocket.receive({ type: 2, item: {
  throttling: { numUserMessagesInConversation: used, maxNumUserMessagesInConversation: limit },
  conversationExpiryTime: expiry
} });
