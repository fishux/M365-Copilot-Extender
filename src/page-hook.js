// @ts-check
/* Runs at document_start in the page's MAIN world. */
(() => {
  "use strict";
  const core = globalThis.M365ExtenderCore;
  const CHANNEL = "m365-copilot-extender-v1";
  const NativeWebSocket = window.WebSocket;
  const nativeSend = NativeWebSocket.prototype.send;
  const nativeAddEvent = EventTarget.prototype.addEventListener;
  const post = window.postMessage.bind(window);
  const origin = location.origin;
  /** @type {WeakMap<WebSocket, SocketState>} */
  const sockets = new WeakMap();
  /** @type {Set<WebSocket>} */
  const waiting = new Set();
  // Per-conversation overrides from the isolated script: conversationId -> tone,
  // or null when the conversation uses the default. Absent means "not yet known".
  /** @type {Map<string, string | null>} */
  const conversationTones = new Map();
  // The tone Copilot's own model menu last put in each conversation's requests
  // (lowercased). A change means the menu was used, and the menu's model wins.
  /** @type {Map<string, string | null>} */
  const menuTones = new Map();
  // New chats with no choice made in the popup: their first turn takes the menu's model.
  /** @type {Set<string>} */
  const menuDecides = new Set();
  // A model picked in Copilot's menu that the isolated script already saved for
  // the chat, as it saw the pick on the page. The menu change it causes at the
  // next send is then not a new choice, so a popup choice made since still wins.
  /** @type {Map<string, string>} */
  const menuSettled = new Map();
  // Copilot's menu starts every new chat on Auto, so Auto there isn't a choice.
  const MENU_DEFAULT = "magic";
  /** @type {string | null} */
  let selectedTone = null;
  let initialized = false;
  let nextSocketId = 0;

  function emit(kind, data = {}) {
    post({ channel: CHANNEL, direction: "from-page", kind, ...data }, origin);
  }

  /** @param {WebSocket} socket @returns {SocketState | null} */
  function watch(socket) {
    if (sockets.has(socket)) return sockets.get(socket) || null;
    const info = core.connectionInfo(socket.url);
    if (!info) return null;
    /** @type {SocketState} */
    const state = { ...info, socketId: ++nextSocketId, queue: [], timer: null };
    sockets.set(socket, state);
    emit("connection", { ...info, socketId: state.socketId });
    nativeAddEvent.call(socket, "message", event => {
      for (const frame of core.parseRecords(event.data)) {
        for (const metadata of core.readMetadata(frame)) {
          emit("metadata", { ...metadata, ...tag(state) });
        }
        if (frame.type === 3 && typeof frame.error === "string") emit("warning", { code: "request-rejected", ...tag(state) });
      }
    });
    nativeAddEvent.call(socket, "close", () => {
      clearTimeout(state.timer ?? undefined);
      state.queue = [];
      waiting.delete(socket);
    });
    return state;
  }

  /** @param {SocketState} state */
  const tag = state => ({ scenario: state.scenario, socketId: state.socketId, conversationId: state.conversationId });

  /** A chat must wait until both the default and this conversation's override are known. */
  function ready(state) {
    return initialized && (!state.conversationId || conversationTones.has(state.conversationId));
  }

  /** @param {SocketState} state */
  function toneFor(state) {
    return (state.conversationId && conversationTones.get(state.conversationId)) || selectedTone;
  }

  /**
   * The tone to send, given the one Copilot's own menu put in the request. The
   * chat's saved model is used unless the menu changed since the chat's last
   * turn (or set a new chat's first turn); then the menu's model is used and
   * reported, so it is saved for the chat as if it was picked in the popup.
   * @param {SocketState} state
   */
  const chooser = state => native => {
    const saved = toneFor(state), id = state.conversationId;
    if (!id) return saved;
    const menuTone = core.safeMenuTone(native);
    const previous = menuTones.get(id);
    menuTones.delete(id); menuTones.set(id, menuTone);
    for (const old of menuTones.keys()) { if (menuTones.size <= 200) break; menuTones.delete(old); }
    const model = core.nativeModelFor(native);
    const settled = menuSettled.get(id);
    const changed = (previous !== undefined ? previous !== menuTone : menuDecides.has(id) && menuTone !== MENU_DEFAULT) &&
      !(model && model.tone === settled);
    menuDecides.delete(id); menuSettled.delete(id);
    if (!changed || !model || model.tone === saved) return saved;
    conversationTones.set(id, model.tone);
    emit("menu-choice", { ...tag(state), tone: model.tone });
    return model.tone;
  };

  function sendNow(socket, state, data) {
    const rewritten = core.rewrite(data, chooser(state), state.workIQ);
    const result = nativeSend.call(socket, rewritten.data);
    if (rewritten.chats) emit("request", { ...tag(state), workIQ: rewritten.workIQ });
    if (rewritten.tones.length) {
      emit("applied", { ...tag(state), tone: rewritten.tones.at(-1), workIQ: rewritten.workIQ, menuTone: state.conversationId ? menuTones.get(state.conversationId) : null });
    }
    return result;
  }

  function flush(socket, state) {
    clearTimeout(state.timer ?? undefined);
    state.timer = null;
    waiting.delete(socket);
    const queue = state.queue.splice(0);
    if (socket.readyState !== NativeWebSocket.OPEN) {
      emit("warning", { code: "connection-closed", ...tag(state) });
      return;
    }
    for (const data of queue) {
      try { sendNow(socket, state, data); }
      catch { emit("warning", { code: "send-failed", ...tag(state) }); }
    }
  }

  function flushReady() {
    for (const socket of waiting) {
      const state = sockets.get(socket);
      if (state && ready(state)) flush(socket, state);
    }
  }

  window.addEventListener("message", event => {
    const message = event.data;
    if (event.source !== window || event.origin !== origin || message?.channel !== CHANNEL || message.direction !== "to-page") return;
    if (message.kind === "hello") emit("ready");
    if (message.kind === "configure" && (core.modelFor(message.tone) || message.tone === null)) {
      selectedTone = core.modelFor(message.tone)?.tone ?? null;
      initialized = true;
      emit("configured");
      flushReady();
    }
    if (message.kind === "conversation") {
      const id = core.safeConversationId(message.conversationId);
      if (!id || !(core.modelFor(message.tone) || message.tone === null)) return;
      conversationTones.set(id, core.modelFor(message.tone)?.tone ?? null);
      if (message.menuDecides === true) menuDecides.add(id); else menuDecides.delete(id);
      // The menu's last tone from an earlier page load, so a change made since is noticed.
      const menuTone = core.safeMenuTone(message.menuTone);
      if (menuTone && !menuTones.has(id)) menuTones.set(id, menuTone);
      const settled = core.modelFor(message.menuSettled)?.tone;
      if (settled) menuSettled.set(id, settled); else menuSettled.delete(id);
      flushReady();
    }
  });

  // Proxy preserves static constants, prototype, instanceof, and subclassing.
  window.WebSocket = new Proxy(NativeWebSocket, {
    construct(target, args, newTarget) {
      const socket = Reflect.construct(target, args, newTarget);
      try { watch(socket); } catch { /* Never prevent socket construction. */ }
      return socket;
    }
  });

  NativeWebSocket.prototype.send = function (data) {
    let state;
    try { state = watch(this); } catch { return nativeSend.call(this, data); }
    // Preserve native errors (including CONNECTING / invalid receiver).
    if (!state || this.readyState !== NativeWebSocket.OPEN) return nativeSend.call(this, data);
    // Once ready, skip this extra parse; sendNow parses each payload once.
    if (state.queue.length || (!ready(state) && core.parseRecords(data).some(core.isChat))) {
      const socketState = state;
      socketState.queue.push(data);
      waiting.add(this);
      if (!socketState.timer) {
        socketState.timer = setTimeout(() => {
          // Fail open after 1.5 s rather than breaking Copilot when storage fails.
          if (!initialized) {
            emit("warning", { code: "settings-unavailable", ...tag(socketState) });
            flush(this, socketState);
          } else {
            // Default known, conversation override not: send with the default,
            // and stop holding later turns until the override arrives.
            if (socketState.conversationId) conversationTones.set(socketState.conversationId, null);
            flush(this, socketState);
            emit("warning", { code: "conversation-unavailable", ...tag(socketState) });
          }
        }, 1500);
      }
      return undefined;
    }
    if (typeof data !== "string") emit("warning", { code: "binary-unsupported", ...tag(state) });
    return sendNow(this, state, data);
  };
  emit("ready");
})();
