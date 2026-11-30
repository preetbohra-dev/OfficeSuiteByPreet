import { executeMacro, type MacroSnapshot } from './macro';

// Macro code gets no network, storage or further workers.
for (const name of [
  'fetch',
  'XMLHttpRequest',
  'WebSocket',
  'EventSource',
  'importScripts',
  'Worker',
  'SharedWorker',
  'indexedDB',
  'caches',
  'BroadcastChannel',
]) {
  try {
    Object.defineProperty(globalThis, name, {
      value: undefined,
      configurable: false,
      writable: false,
    });
  } catch {
    // Already locked down.
  }
}

globalThis.onmessage = (e: MessageEvent<{ code: string; snapshot: MacroSnapshot }>) => {
  globalThis.postMessage(executeMacro(e.data.code, e.data.snapshot));
};
