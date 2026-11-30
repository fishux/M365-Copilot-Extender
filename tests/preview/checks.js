const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
document.getElementById('checks').addEventListener('click', async () => {
  const result = document.getElementById('results'); const passed = [];
  const check = (condition, name) => { if (!condition) throw new Error(name); passed.push(name); };
  result.textContent = 'Running…';
  try {
    const copilot = document.getElementById('copilot').contentWindow;
    const popup = document.getElementById('popup').contentWindow;
    const popupRoot = popup.document.getElementById('panel').shadowRoot;
    const row = tone => popupRoot.querySelector(`.model-row[data-tone="${tone}"]`);
    const choose = tone => row(tone).querySelector('.pick').click();
    const status = () => popupRoot.querySelector('.status-text').textContent;
    const wire = () => copilot.document.getElementById('wire').textContent;
    // The allowance row of the model this chat uses.
    const allowance = period => popupRoot.querySelector(`.allowance-row.current .${period}`);
    await pause(1600);
    check(!copilot.document.querySelector('m365-copilot-extender'), 'No extension UI injected into Copilot');
    check(!popupRoot.querySelector('input, select, .collapse, .settings, .pin, .copy, .copy-all, .out-of-credits'), 'No dropdowns, pins, copy or out-of-credits controls');
    check(popupRoot.querySelectorAll('.model-row').length === 4, 'Four models always visible');
    check(popupRoot.querySelector('.warning').hidden, 'Matching builds raise no outdated-extension warning');
    check(!popupRoot.querySelector('.models').classList.contains('locked') && row('Gpt_6_Sol_Reasoning').classList.contains('active'), 'A new chat starts on the default and can be switched before its first message');
    copilot.simulateReply(); await pause(1600);
    check(wire().includes('Gpt_6_Sol_Reasoning'), 'First message uses the GPT-6 Sol default');
    check(status() === 'Last request sent via GPT-6 Sol', 'Success status names the model');
    check(!popupRoot.querySelector('.models').classList.contains('locked'), 'Models can be switched once the chat exists');
    choose('Gpt_62_Sol_Reasoning'); await pause(1600);
    check(Object.values(fixtureStore.data.conversationTones || {}).some(entry => entry.tone === 'Gpt_62_Sol_Reasoning'), 'Chat model is saved under a hashed key');
    check(row('Gpt_62_Sol_Reasoning').classList.contains('active') && status().endsWith('next: GPT-6.2 Sol'), 'Status shows the next model after switching');
    copilot.simulateReply(32, 58); await pause(1600);
    check(wire().includes('Gpt_62_Sol_Reasoning'), 'The chat keeps its chosen model');
    check(fixtureToolbar.tone === 'Gpt_62_Sol_Reasoning', 'Toolbar reports the chat model');
    check(status() === 'Last request sent via GPT-6.2 Sol', 'Status follows the routed model');
    choose('Gpt_61_Sol_Reasoning'); await pause(1600);
    copilot.simulateReply(0, 0); await pause(1600);
    check(allowance('daily').textContent === '0', 'Zero quota stays visible');
    check(status().includes('usage limit'), 'Quota refusal is surfaced');
    copilot.simulateReply(30, 50, true); await pause(1600);
    check(allowance('daily').textContent === '0' && !popupRoot.querySelector('.allowance-row.current').hidden, 'Missing quota preserves last reported allowance');
    check(popupRoot.querySelector('.capacity-count').textContent === '4 / 600 messages', 'Conversation capacity is visible');
    check(popupRoot.querySelector('.capacity-track').getAttribute('aria-valuemax') === '600', 'Capacity meter uses the server limit');
    copilot.simulateConversation(600, 600, new Date(Date.now() - 1000).toISOString()); await pause(1600);
    check(popupRoot.querySelector('.capacity-count').classList.contains('near-limit'), 'Full conversation is highlighted');
    check(popupRoot.querySelector('.expiry-value').textContent.endsWith('Passed'), 'Passed expiry is explicit');
    copilot.simulateConversation(undefined, undefined, 'invalid'); await pause(1600);
    check(!popupRoot.querySelector('.capacity-track').hidden && popupRoot.querySelector('.capacity-count').textContent === '600 / 600 messages', 'Missing capacity preserves last reading');
    check(popupRoot.querySelector('.expiry-value').textContent.endsWith('Passed'), 'Invalid expiry preserves last valid reading');
    copilot.simulateReply(32, 58); await pause(1600);
    check(allowance('daily').textContent === '32', 'Popup reads active-tab quota');
    copilot.simulateReply(18, 40); await pause(1600);
    check(allowance('daily').classList.contains('low') && fixtureToolbar.remaining === 18, 'Allowance of 20 or less is highlighted orange');
    copilot.simulateReply(9, 40); await pause(1600);
    check(allowance('daily').classList.contains('critical') && fixtureToolbar.remaining === 9, 'Allowance of 10 or less is highlighted red');
    check(fixtureStore.data.usage?.metering?.GPT61SolQueryDaily === 9, 'Last reported allowance is saved for every tab');
    check(popupRoot.querySelector('.allowance-row[data-tone="Gpt_62_Sol_Reasoning"]').hidden === false
      && popupRoot.querySelector('.allowance-row[data-tone="Gpt_62_Sol_Reasoning"] .weekly').textContent === '70'
      && popupRoot.querySelector('.allowance-row[data-tone="Gpt_61_Sol_Reasoning"] .weekly').textContent === '40'
      && popupRoot.querySelector('.allowance-row.current').dataset.tone === 'Gpt_61_Sol_Reasoning', 'Each model\'s allowance has its own row, with the chat\'s model marked');
    check(Object.values(fixtureStore.data.conversationReadings || {}).some(entry => entry.appliedTone === 'Gpt_61_Sol_Reasoning' && entry.conversation?.used === 4), 'Chat readings are saved per chat');
    check(!JSON.stringify(fixtureStore.data).includes('0f0e0d0c'), 'Raw conversation ID is not stored');
    choose('Gpt_6_Sol_Reasoning'); await pause(1600);
    check(Object.keys(fixtureStore.data.conversationTones || {}).length === 0, 'Choosing the default returns the chat to the default');
    copilot.simulateReply(32, 58); await pause(1600);
    check(wire().includes('Gpt_6_Sol_Reasoning'), 'The chat uses the default again');
    check(popupRoot.querySelector('.expiry-value').getAttribute('datetime') !== null, 'Popup receives server expiry');
    check(popupRoot.querySelector('.expiry-value').title.includes('not a guaranteed data deletion date'), 'Exact expiry explains its meaning');
    for (const key of ['2', 'ArrowDown']) popupRoot.querySelector('.card').dispatchEvent(new popup.KeyboardEvent('keydown', { key, bubbles: true }));
    await pause(400);
    check(!row('Gpt_61_Sol_Reasoning').classList.contains('active') && !popupRoot.querySelector('.work'), 'No keyboard shortcuts or work toggles');
    choose('Gpt_6_Sol_Reasoning'); await pause(1600);
    result.textContent = passed.length + ' UI checks passed · simulated transport'; result.dataset.status = 'passed';
  } catch (error) { result.textContent = 'FAILED: ' + error.message; result.dataset.status = 'failed'; }
});
