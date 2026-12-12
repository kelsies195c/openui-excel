// Plays one beat of the story in the real Excel on the web workbook and records it.
//
//   node video/capture/daemon.mjs &            # holds the CDP sessions (Chrome with --remote-debugging-port=9333,
//                                              # Excel on the web with the add-in pane open)
//   node video/capture/beats.mjs loan          # then years, data, follow, donut, objects
//
// The daemon sets a 1920x1080 viewport (device scale 2), hides the account control and Copilot's
// floating button with hide.css, and writes the screencast frames plus events.jsonl per beat.
// Every action is a real input event (mouse, keys) or a real model call through the pane; the
// model is live, so a beat may need a retake (delete the sheet it drew first). Workbook state the
// beats expect: Sheet1 active and at A1 (loan), OpenUI <n> with the loan (years), Data at A1
// (data), the new dashboard (follow, donut), and a dashboard with a Region dropdown at A8 whose
// filter is a named Select statement (objects; inline Selects inside a Stack get no binding yet).
import * as D from './d.mjs';
import {watch} from './watch.mjs';

const beat = process.argv[2];
const arg = process.argv[3];
const selected = () => D.run(`const r = c.workbook.getSelectedRange(); r.load('address'); await c.sync(); return r.address;`);

const beats = {
  async loan() {
    await D.mark('pane', {rect: (await D.paneEl('#app')).pane});
    await D.sleep(1200);
    await D.click(await D.paneEl('#prompt'), 700, 'prompt');
    await D.sleep(300);
    await D.typePane(arg || 'A loan calculator with amount, rate and years', 15);
    await D.sleep(500);
    await D.click(await D.paneEl('.draw'), 600, 'draw');
    await D.mark('draw');
    await D.mark('done', {text: (await watch()).s});
    await D.sleep(2500);
  },
  async years() {
    await D.sleep(900);
    await D.click(await D.cell(null, 'I4', 0.25), 800, 'years');
    await D.sleep(500);
    await D.type('15', 5);
    await D.sleep(350);
    await D.key('Enter');
    await D.mark('enter');
    await D.sleep(2200);
    await D.click(await D.cell(null, 'A7', 0.4), 800, 'payment');
    await D.mark('formula');
    await D.sleep(2800);
  },
  async data() {
    await D.sleep(900);
    await D.click(await D.cell(null, 'A1'), 700, 'A1');
    await D.sleep(350);
    await D.key('End', 10); // Ctrl+Shift+End
    await D.mark('selected');
    await D.sleep(1400);
    console.log(await selected());
    await D.click(await D.paneEl('.tab[data-tab=create]'), 650, 'create');
    await D.sleep(700);
    await D.click(await D.paneEl('#prompt'), 600, 'prompt');
    await D.sleep(250);
    await D.typePane(arg || 'Dashboard of this', 14);
    await D.sleep(450);
    await D.click(await D.paneEl('.draw'), 550, 'draw');
    await D.mark('draw');
    await D.mark('done', {text: (await watch(180)).s});
    await D.sleep(3000);
  },
  async follow() {
    const dash = arg || 'OpenUI 3';
    await D.sleep(1500);
    await D.click(await D.sheetTab('Data'), 800, 'data-tab');
    await D.sleep(900);
    await D.click(await D.cell('Data', 'E2', 0.6), 750, 'E2');
    await D.sleep(400);
    await D.type('2400', 6);
    await D.sleep(300);
    await D.key('Enter');
    await D.mark('edited');
    await D.sleep(1100);
    await D.click(await D.sheetTab(dash), 800, 'dash-tab');
    await D.sleep(3200);
  },
  async donut() {
    await D.sleep(900);
    await D.click(await D.paneEl('.tab[data-tab=create]'), 650, 'create');
    await D.sleep(500);
    await D.click(await D.paneEl('#mode-edit'), 650, 'mode-edit');
    await D.sleep(700);
    await D.click(await D.paneEl('#prompt'), 600, 'prompt');
    await D.sleep(250);
    await D.typePane(arg || 'Make the first chart, Revenue by Region, a donut', 15);
    await D.sleep(450);
    await D.click(await D.paneEl('.draw'), 550, 'draw');
    await D.mark('draw');
    await D.mark('done', {text: (await watch(180)).s});
    await D.sleep(3000);
  },
  async objects() {
    await D.sleep(900);
    const r = await D.cellRect(null, arg || 'A8');
    await D.click({x: r.x + r.w * 0.3, y: r.y + r.h / 2}, 750, 'select');
    await D.sleep(500);
    await D.key('ArrowDown', 1); // Alt+Down opens the validation list
    await D.mark('list-open');
    await D.sleep(900);
    await D.click({x: r.x + 40, y: r.y + r.h + 36.5}, 600, 'west'); // second list entry
    await D.mark('picked');
    await D.sleep(2400);
    const tot = JSON.parse(await D.run(`const r = c.workbook.worksheets.getActiveWorksheet().getRange('A20:A70'); r.load('values'); await c.sync(); return JSON.stringify(r.values.findIndex(v => v[0] === 'Total') + 20);`));
    await D.click(await D.cell(null, 'E' + tot, 0.6), 800, 'total');
    await D.mark('total');
    await D.sleep(2800);
  },
};

if (!beats[beat]) {
  console.error(`usage: beats.mjs ${Object.keys(beats).join('|')} [argument]`);
  process.exit(2);
}
if (beat === 'donut' || beat === 'data' || beat === 'loan') await D.paneEval(`(document.getElementById('prompt').value = '', 1)`);
console.log('recording to', await D.cmd({op: 'start', name: beat}));
try {
  await beats[beat]();
} finally {
  await D.cmd({op: 'stop'});
}
