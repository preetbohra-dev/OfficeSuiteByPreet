import { executeMacro, type MacroResult, type MacroSnapshot } from './macro';

/** Longest a macro may run before it is stopped. */
export const MACRO_TIME_LIMIT = 10_000;

/** Runs macro code in a separate Worker, stopping it after the time limit. */
export function runMacro(
  code: string,
  snapshot: MacroSnapshot,
  timeLimit = MACRO_TIME_LIMIT,
): Promise<MacroResult> {
  // Tests run without Workers; the code then runs here.
  if (typeof Worker === 'undefined') return Promise.resolve(executeMacro(code, snapshot));
  return new Promise((resolve) => {
    const worker = new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });
    const done = (result: MacroResult) => {
      clearTimeout(timer);
      worker.terminate();
      resolve(result);
    };
    const timer = setTimeout(
      () =>
        done({
          ops: [],
          log: [],
          error: `The macro ran longer than ${timeLimit / 1000} seconds and was stopped.`,
        }),
      timeLimit,
    );
    worker.onmessage = (e: MessageEvent<MacroResult>) => done(e.data);
    worker.onerror = (e) => {
      e.preventDefault();
      done({ ops: [], log: [], error: e.message || 'The macro failed.' });
    };
    worker.postMessage({ code, snapshot });
  });
}
