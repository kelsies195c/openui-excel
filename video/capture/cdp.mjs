// Minimal CDP client over the rig's remote-debugging port.
export async function target(sub, port = 9333) {
  const list = await (await fetch(`http://127.0.0.1:${port}/json/list`)).json();
  const t = list.find((x) => x.url.includes(sub) && (x.type === 'page' || x.type === 'iframe'));
  if (!t) throw new Error('no target ' + sub);
  const ws = new WebSocket(t.webSocketDebuggerUrl);
  await new Promise((r, j) => { ws.addEventListener('open', r); ws.addEventListener('error', j); });
  let id = 0;
  const pending = new Map();
  const listeners = new Map();
  ws.addEventListener('message', (m) => {
    const d = JSON.parse(m.data);
    if (d.id && pending.has(d.id)) {
      const [res, rej] = pending.get(d.id);
      pending.delete(d.id);
      d.error ? rej(new Error(d.error.message)) : res(d.result);
    } else if (d.method) (listeners.get(d.method) || []).forEach((f) => f(d.params));
  });
  const send = (method, params = {}) => new Promise((res, rej) => { const i = ++id; pending.set(i, [res, rej]); ws.send(JSON.stringify({id: i, method, params})); });
  const on = (method, f) => { listeners.set(method, [...(listeners.get(method) || []), f]); };
  const evaluate = async (expression) => {
    const r = await send('Runtime.evaluate', {expression, awaitPromise: true, returnByValue: true});
    if (r.exceptionDetails) throw new Error(r.exceptionDetails.exception?.description || r.exceptionDetails.text);
    return r.result.value;
  };
  return {send, on, evaluate, close: () => ws.close()};
}
export const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
