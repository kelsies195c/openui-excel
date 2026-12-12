// Beat-script helpers that talk to daemon.mjs.
export const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
export async function cmd(c) {
  const r = await fetch('http://127.0.0.1:9411/cmd', {method: 'POST', body: JSON.stringify(c)});
  const t = await r.text();
  if (!r.ok) throw new Error(t);
  return JSON.parse(t);
}
export const paneEval = (js) => cmd({op: 'eval', t: 'pane', js});
export const xlEval = (js) => cmd({op: 'eval', t: 'xl', js});
export const mark = (id, extra = {}) => cmd({op: 'mark', id, ...extra});
export const click = (p, glide = 650, label = '') => cmd({op: 'click', x: p.x, y: p.y, glide, label});
export const key = (name, modifiers = 0) => cmd({op: 'key', name, modifiers});
export const type = (text, cps = 16) => cmd({op: 'type', text, cps, via: 'keys'});
export const typePane = (text, cps = 16) => cmd({op: 'type', text, cps, via: 'pane'});

// The grid's top-left corner (cell A1) in page CSS px with the sheet scrolled to the top.
const GX = 42.5, GY = 145, K = 4 / 3;
export async function cellRect(sheet, addr) {
  const r = JSON.parse(await paneEval(`Excel.run(async c => { const ws = ${sheet ? `c.workbook.worksheets.getItem(${JSON.stringify(sheet)})` : 'c.workbook.worksheets.getActiveWorksheet()'}; const r = ws.getRange(${JSON.stringify(addr)}); r.load('left,top,width,height'); await c.sync(); return JSON.stringify([r.left, r.top, r.width, r.height]); })`));
  return {x: GX + r[0] * K, y: GY + r[1] * K, w: r[2] * K, h: r[3] * K};
}
export async function cell(sheet, addr, dx = 0.5, dy = 0.5) {
  const r = await cellRect(sheet, addr);
  return {x: r.x + r.w * dx, y: r.y + r.h * dy};
}
// An element of the task pane, by selector or by exact text of a button.
export async function paneEl(sel) {
  const pr = JSON.parse(await xlEval(`JSON.stringify((()=>{const r=[...document.querySelectorAll('iframe')].find(f=>f.src.includes('localhost:3000')).getBoundingClientRect(); return [r.x,r.y,r.width,r.height]})())`));
  const er = JSON.parse(await paneEval(`JSON.stringify((() => { const s = ${JSON.stringify(sel)}; const e = s.startsWith('text=') ? [...document.querySelectorAll('button,summary,label')].find(b => b.textContent.trim() === s.slice(5)) : document.querySelector(s); if (!e) return null; const r = e.getBoundingClientRect(); return [r.x, r.y, r.width, r.height]; })())`));
  if (!er) throw new Error('no element ' + sel);
  return {x: pr[0] + er[0] + er[2] / 2, y: pr[1] + er[1] + er[3] / 2, rect: [pr[0] + er[0], pr[1] + er[1], er[2], er[3]], pane: pr};
}
export async function sheetTab(name) {
  const r = JSON.parse(await xlEval(`JSON.stringify((() => { const e = [...document.querySelectorAll('[role=tab], button, span')].filter(e => e.textContent.trim() === ${JSON.stringify(name)} && e.getBoundingClientRect().y > 900).pop(); if (!e) return null; const r = e.getBoundingClientRect(); return [r.x, r.y, r.width, r.height]; })())`));
  if (!r) throw new Error('no tab ' + name);
  return {x: r[0] + r[2] / 2, y: r[1] + r[3] / 2};
}
export async function waitIdle(maxS = 120) {
  for (let i = 0; i < maxS * 4; i++) {
    const s = JSON.parse(await paneEval(`JSON.stringify({busy: document.querySelector('.draw').disabled, s: document.getElementById('status')?.textContent})`));
    if (!s.busy) return s;
    await sleep(250);
  }
  throw new Error('timeout');
}
export const run = (js) => paneEval(`Excel.run(async c => { ${js} })`);
