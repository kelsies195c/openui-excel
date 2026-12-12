import * as D from './d.mjs';
// Polls the pane until idle, marking status changes; returns final status.
export async function watch(maxS = 150) {
  let last = '';
  const t0 = Date.now();
  await D.sleep(300);
  while (Date.now() - t0 < maxS * 1000) {
    const s = JSON.parse(await D.paneEval(`JSON.stringify({busy: document.querySelector('.draw').disabled, s: document.getElementById('status')?.textContent || ''})`));
    if (s.s !== last) { await D.mark('status', {text: s.s}); last = s.s; console.log(((Date.now() - t0) / 1000).toFixed(1), s.s); }
    if (!s.busy) return s;
    await D.sleep(200);
  }
  throw new Error('timeout');
}
