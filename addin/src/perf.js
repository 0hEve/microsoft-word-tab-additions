// Tiny timing recorder for the benchmark (scripts/bench.mjs). Always on: it only
// pushes numbers into an array, so it costs nothing a user could notice.
// Times are milliseconds since the panel's page started loading.

const records = [];

export const now = () => performance.now();

/** Records a point in time, e.g. "ready" or "tabs-shown". */
export function mark(name) {
  records.push({ name, at: now() });
}

/** Times an async step. Nested spans show up as "outer/inner" in the results. */
// Panel work runs one step at a time (see run() in app.js), so one stack is enough.
let stack = [];
export async function span(name, fn) {
  const full = stack.length ? stack[stack.length - 1] + "/" + name : name;
  const prev = stack;
  stack = [...stack, full];
  const start = now();
  try {
    return await fn();
  } finally {
    records.push({ name: full, at: start, ms: now() - start });
    stack = prev;
  }
}

/** Everything recorded so far (from index `from`). */
export function list(from = 0) {
  return records.slice(from);
}

export const count = () => records.length;
