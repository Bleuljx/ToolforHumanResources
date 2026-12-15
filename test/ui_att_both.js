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
  assert(await waitFor(() => doc.querySelector('[data-subtab="2"]'), 60000), '同时上传时工时差异标签页也渲染');
  await sleep(300);
  const box = doc.querySelector('#attResults');
  const cards = Array.from(box.querySelectorAll('.module-card'));
  assert(cards.length === 4, '结果区 4 张 module-card，实际 ' + cards.length);
  const cardTitles = cards.map(c => c.querySelector('.mc-title').textContent);
  assert(cardTitles.join('|') === '外包考勤结果|机师岗RM考勤结果|考勤统计结果|数据汇总', '卡片顺序：' + cardTitles.join(' → '));
  assert(!cards[2].querySelector('.mc-sub') && !/合并 \d+ 人 · 花名册/.test(cards[2].textContent), '统计卡不再显示花名册小字');
  assert(/\.module-cards\.four\{grid-template-columns:minmax\(0,0\.85fr\)/.test(html), '四卡宽度按内容分配（右侧两卡更宽）');
  const tabs = Array.from(box.querySelectorAll('[data-subtab]')).map(t => t.dataset.subtab);
  assert(tabs.join(',') === '0,1,2,3', '四个标签页含统计结果在职未出勤明细');
  assert(!!box.querySelector('#subWrap2 .sum-pager') && !!box.querySelector('#subWrap3') && !box.querySelector('#sumNoAttCard'), '两块都在标签页里，独立卡已移除');
  assert(/0 人/.test(box.querySelector('[data-subtab="3"]').textContent), '不同蝶城的花名册不计入统计未出勤（实际 ' + box.querySelector('[data-subtab="3"]').textContent + '）');
  assert(!!doc.querySelector('#periodField') && !!doc.querySelector('#periodPop'), '自定义核算时间控件存在');
  // 标签切换 + 分页
  box.querySelector('[data-subtab="2"]').click();
  const pg = box.querySelector('#subWrap2 .pg-btn[data-sub-page="1"]');
  if (pg) {
    const before = box.querySelector('#subWrap2 tbody tr').textContent;
    pg.click();
    assert(await waitFor(() => box.querySelector('#subWrap2 tbody tr').textContent !== before), '混合场景下标签页分页可切换');
  }
  const errs = [];
  win.addEventListener('error', e => errs.push(e.message));
  assert(!errs.length, '无 JS 报错');
  console.log(failed ? '\n失败 ' + failed + ' 项' : '\n全部通过');
  process.exit(failed ? 1 : 0);
})();
