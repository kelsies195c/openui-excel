// Holds the CDP sessions for the whole capture (the device-metrics override lives as long as the
// session) and takes commands over a local HTTP port. POST /cmd with JSON {op, ...}.
import http from 'http';
import fs from 'fs';
import {target, sleep} from './cdp.mjs';

const CSS = fs.readFileSync(new URL('./hide.css', import.meta.url), 'utf8');
const pg = await target('excel.cloud.microsoft');
let xl = await target('xlviewerinternal');
let pane = await target('localhost:3000');
await pg.send('Page.enable');
await pg.send('Emulation.setDeviceMetricsOverride', {width: 1920, height: 1080, deviceScaleFactor: 2, mobile: false});
const hide = () => xl.evaluate(`(() => { let s=document.getElementById('oxs-hide'); if(!s){s=document.createElement('style'); s.id='oxs-hide'; (document.head||document.documentElement).appendChild(s);} s.textContent=${JSON.stringify(CSS)}; return 'ok'; })()`);
await hide();

let rec = null; // {dir, n, ts: fd, ev: fd}
let mouse = {x: 960, y: 600};
const now = () => Date.now() / 1000;
const log = (o) => { if (rec) fs.appendFileSync(`${rec.dir}/events.jsonl`, JSON.stringify({t: now(), ...o}) + '\n'); };

pg.on('Page.screencastFrame', (p) => {
  pg.send('Page.screencastFrameAck', {sessionId: p.sessionId}).catch(() => {});
  if (!rec) return;
  const n = rec.n++;
  fs.writeFileSync(`${rec.dir}/f${String(n).padStart(6, '0')}.jpg`, Buffer.from(p.data, 'base64'));
  fs.appendFileSync(`${rec.dir}/frames.txt`, `${n} ${p.metadata.timestamp}\n`);
});

const T = {pg, xl, pane};
async function mouseTo(x, y) {
  await pg.send('Input.dispatchMouseEvent', {type: 'mouseMoved', x, y, button: 'none', buttons: 0});
  mouse = {x, y};
}
async function click(x, y, glide = 600, label = '') {
  log({type: 'glide', from: mouse, to: {x, y}, dur: glide / 1000, label});
  // the real pointer moves in a few steps so hover states follow
  const steps = Math.max(1, Math.round(glide / 60));
  const from = {...mouse};
  for (let i = 1; i <= steps; i++) {
    const k = i / steps; const e = k < 0.5 ? 2 * k * k : 1 - Math.pow(-2 * k + 2, 2) / 2;
    await mouseTo(from.x + (x - from.x) * e, from.y + (y - from.y) * e);
    await sleep(glide / steps);
  }
  log({type: 'press', x, y, label});
  await pg.send('Input.dispatchMouseEvent', {type: 'mousePressed', x, y, button: 'left', buttons: 1, clickCount: 1, pointerType: 'mouse'});
  await sleep(90);
  await pg.send('Input.dispatchMouseEvent', {type: 'mouseReleased', x, y, button: 'left', buttons: 0, clickCount: 1, pointerType: 'mouse'});
}
const KEYS = {
  Enter: {key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, text: '\r'},
  Escape: {key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27},
  ArrowDown: {key: 'ArrowDown', code: 'ArrowDown', windowsVirtualKeyCode: 40},
  ArrowUp: {key: 'ArrowUp', code: 'ArrowUp', windowsVirtualKeyCode: 38},
  End: {key: 'End', code: 'End', windowsVirtualKeyCode: 35},
  Home: {key: 'Home', code: 'Home', windowsVirtualKeyCode: 36},
  Tab: {key: 'Tab', code: 'Tab', windowsVirtualKeyCode: 9},
  Backspace: {key: 'Backspace', code: 'Backspace', windowsVirtualKeyCode: 8},
  Delete: {key: 'Delete', code: 'Delete', windowsVirtualKeyCode: 46},
  F2: {key: 'F2', code: 'F2', windowsVirtualKeyCode: 113},
};
async function key(name, modifiers = 0) {
  const k = KEYS[name] || {key: name, code: 'Key' + name.toUpperCase(), windowsVirtualKeyCode: name.toUpperCase().charCodeAt(0)};
  log({type: 'key', key: name, modifiers});
  await pg.send('Input.dispatchKeyEvent', {type: k.text && !modifiers ? 'keyDown' : 'rawKeyDown', modifiers, ...k, text: modifiers ? undefined : k.text});
  await pg.send('Input.dispatchKeyEvent', {type: 'keyUp', modifiers, ...k});
}
function charKey(ch) {
  const up = ch.toUpperCase();
  if (/[0-9]/.test(ch)) return {key: ch, code: 'Digit' + ch, windowsVirtualKeyCode: ch.charCodeAt(0), text: ch};
  if (/[a-z]/i.test(ch)) return {key: ch, code: 'Key' + up, windowsVirtualKeyCode: up.charCodeAt(0), text: ch};
  const m = {' ': ['Space', 32], '.': ['Period', 190], ',': ['Comma', 188], '-': ['Minus', 189], '=': ['Equal', 187]};
  const [code, vk] = m[ch] || ['', 0];
  return {key: ch, code, windowsVirtualKeyCode: vk, text: ch};
}
async function type(text, cps = 18, via = 'pg') {
  log({type: 'type', text, via});
  for (const ch of text) {
    if (via === 'keys') { const k = charKey(ch); await pg.send('Input.dispatchKeyEvent', {type: 'keyDown', ...k}); await pg.send('Input.dispatchKeyEvent', {type: 'keyUp', ...k, text: undefined}); }
    else await T[via].send('Input.insertText', {text: ch});
    await sleep(1000 / cps * (ch === ' ' ? 1.4 : 0.8 + Math.random() * 0.4));
  }
}

const ops = {
  async eval({t = 'pane', js}) { return T[t].evaluate(js); },
  async reconnect() { try { pane.close(); } catch {} ; pane = await target('localhost:3000'); T.pane = pane; try { xl.close(); } catch {} ; xl = await target('xlviewerinternal'); T.xl = xl; await hide(); return 'ok'; },
  async hide() { return hide(); },
  async click({x, y, glide, label}) { await click(x, y, glide, label); return 'ok'; },
  async move({x, y}) { await mouseTo(x, y); return 'ok'; },
  async key({name, modifiers}) { await key(name, modifiers); return 'ok'; },
  async type({text, cps, via}) { await type(text, cps, via); return 'ok'; },
  async mark({id, ...rest}) { log({type: 'mark', id, ...rest}); return 'ok'; },
  async start({name}) {
    const dir = `${process.env.CAPTURE_DIR || '/tmp/openui-excel-story/capture'}/${name}`;
    fs.rmSync(dir, {recursive: true, force: true}); fs.mkdirSync(dir, {recursive: true});
    rec = {dir, n: 0};
    log({type: 'start', mouse});
    await pg.send('Page.startScreencast', {format: 'jpeg', quality: 92, everyNthFrame: 1});
    return dir;
  },
  async stop() { await pg.send('Page.stopScreencast'); log({type: 'stop'}); const d = rec?.dir; rec = null; return d; },
  async shot({path, clip}) { const s = await pg.send('Page.captureScreenshot', {format: 'jpeg', quality: 85, ...(clip ? {clip: {...clip, scale: 1}} : {})}); fs.writeFileSync(path, Buffer.from(s.data, 'base64')); return path; },
  async wait({ms}) { await sleep(ms); return 'ok'; },
  async release() { await pg.send('Emulation.clearDeviceMetricsOverride'); return 'cleared'; },
  async quit() { setTimeout(() => process.exit(0), 100); return 'bye'; },
};

http.createServer((req, res) => {
  let body = '';
  req.on('data', (c) => (body += c));
  req.on('end', async () => {
    try {
      const cmds = JSON.parse(body);
      const out = [];
      for (const c of Array.isArray(cmds) ? cmds : [cmds]) out.push(await ops[c.op](c));
      res.end(JSON.stringify(out.length === 1 ? out[0] : out));
    } catch (e) { res.statusCode = 500; res.end('ERR ' + e.message); }
  });
}).listen(9411, '127.0.0.1', () => console.log('daemon on 9411, pid', process.pid));
