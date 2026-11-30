const store = window.parent.fixtureStore;
window.chrome = {
  storage: { local: { get: () => store.get(), set: patch => store.set(patch) }, onChanged: { addListener(listener) { store.listeners.push({ owner: window, listener }); } } },
  runtime: { id: 'fixture-extension', onMessage: { addListener(listener) { window.fixtureRespond = listener; } },
    // Toolbar state the background worker would receive; recorded for the checks.
    async sendMessage(message) {
      // The popup asks the worker for its build: answer with the packaged worker's id.
      if (message?.type === 'M365_EXTENDER_BUILD') {
        const source = await (await fetch('../../extension/background.js')).text();
        return { build: /shared\.build = "([0-9a-f]+)"/.exec(source)?.[1] };
      }
      window.parent.fixtureToolbar = message;
    } },
  tabs: { async query() { return [{ id: 1 }]; }, async sendMessage(id, message) {
    return new Promise((resolve, reject) => {
      const tab = window.parent.document.getElementById('copilot').contentWindow;
      if (!tab.fixtureRespond) return reject(new Error('No tab'));
      tab.fixtureRespond(message, { id: 'fixture-extension' }, resolve);
    });
  } }
};
