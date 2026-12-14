/* ui_att_both.js — 考勤差异 + 考勤统计结果同时上传：结果区先三张卡/明细，最后是统计结果两块 */
const fs = require('fs');
const path = require('path');
const WS = process.env.NODE_PATH_WORKSPACE || 'C:/Users/liujx121/.workbuddy/binaries/node/workspace/node_modules';
const { JSDOM } = require(path.join(WS, 'jsdom'));

const root = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'dist/人力工具集成平台.html'), 'utf8');
const dom = new JSDOM(html, { runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true });
const win = dom.window, doc = win.document;
win.URL.createObjectURL = () => 'blob:test/1';
win.URL.revokeObjectURL = () => { };
win.HTMLAnchorElement.prototype.click = function () { };

const sleep = ms => new Promise(r => setTimeout(r, ms));
async function waitFor(fn, timeout) {
  const t0 = Date.now();
  while (Date.now() - t0 < (timeout || 20000)) { if (fn()) return true; await sleep(60); }
  return false;
}
let failed = 0;
function assert(c, m) { console.log((c ? '✓ ' : '✗ ') + m); if (!c) failed++; }

function dropInto(zone, p) {
  const buf = fs.readFileSync(p);
  const f = new win.File([new Uint8Array(buf)], path.basename(p),
    { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const ev = new win.Event('drop', { bubbles: true, cancelable: true });
  ev.dataTransfer = { files: [f] };
  doc.querySelector('#drop-' + zone).dispatchEvent(ev);
}

(async () => {
  await sleep(500);
  dropInto('shr', path.join(__dirname, '钟公庙蝶城10月外包考勤.xlsx'));
  dropInto('rm', path.join(__dirname, '钟公庙蝶城10月RM考勤.xlsx'));
  dropInto('roster', path.join(__dirname, '人员花名册10月.xlsx'));
  dropInto('summary', path.join(__dirname, '统计-异常样例.xlsx'));
  await sleep(800);
  doc.querySelector('#btnAttRun').click();
  assert(await waitFor(() => doc.querySelector('#sumFaultCard'), 60000), '同时上传时统计块也渲染');
  await sleep(300);
  const box = doc.querySelector('#attResults');
  const cards = Array.from(box.querySelectorAll('.module-card'));
  assert(cards.length === 4, '结果区 4 张 module-card（外包/机师岗/数据汇总/统计汇总），实际 ' + cards.length);
  assert(cards[cards.length - 1].id === 'sumStatCard', '统计汇总卡在最后');
  assert(!!box.querySelector('#sumFaultCard') && !!box.querySelector('#sumNoAttCard'), '工时差异 + 在职未出勤两块都在');
  const order = ['#sumStatCard', '#sumFaultCard', '#sumNoAttCard'].map(s => {
    const el = box.querySelector(s); return el ? Array.prototype.indexOf.call(box.children, el) : -1;
  });
  assert(order[0] < order[1] && order[1] < order[2], '顺序：汇总卡 → 工时差异 → 在职未出勤');
  // 分页仍可点
  const pg = box.querySelector('#sumFaultCard .pg-btn[data-sum-page="1"]');
  if (pg) {
    const before = box.querySelector('#sumFaultCard tbody tr').textContent;
    pg.click();
    assert(await waitFor(() => box.querySelector('#sumFaultCard tbody tr').textContent !== before), '混合场景下分页可切换');
  }
  const errs = [];
  win.addEventListener('error', e => errs.push(e.message));
  assert(!errs.length, '无 JS 报错');
  console.log(failed ? '\n失败 ' + failed + ' 项' : '\n全部通过');
  process.exit(failed ? 1 : 0);
})();
