/* ui_clean_theory.js — SHR 导入时清洗理论工时=0 的记录 */
const fs = require('fs');
const path = require('path');
const WS = process.env.NODE_PATH_WORKSPACE || 'C:/Users/liujx121/.workbuddy/binaries/node/workspace/node_modules';
const { JSDOM } = require(path.join(WS, 'jsdom'));

const root = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'dist/人力工具集成平台.html'), 'utf8');
const dom = new JSDOM(html, { runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true });
const win = dom.window, doc = win.document;
const sleep = ms => new Promise(r => setTimeout(r, ms));
async function waitFor(fn, timeout) {
  const t0 = Date.now();
  while (Date.now() - t0 < (timeout || 10000)) { if (fn()) return true; await sleep(60); }
  return false;
}
let failed = 0;
function assert(c, m) { console.log((c ? '✓ ' : '✗ ') + m); if (!c) failed++; }

(async () => {
  await sleep(500);
  const buf = fs.readFileSync(path.join(__dirname, '统计-SHR理论0样例.xlsx'));
  const f = new win.File([new Uint8Array(buf)], '统计-SHR理论0样例.xlsx',
    { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const ev = new win.Event('drop', { bubbles: true, cancelable: true });
  ev.dataTransfer = { files: [f] };
  doc.querySelector('#drop-shr').dispatchEvent(ev);

  assert(await waitFor(() => doc.querySelectorAll('#list-shr .file-item').length === 1), 'SHR 文件进入上传框');
  await sleep(250);
  const meta = doc.querySelector('#list-shr .att-file-meta').textContent;
  console.log('   ↳ ' + meta);
  assert(/· 2 行 ·/.test(meta), '3 行里理论工时=0 的 1 行被剔除，只剩 2 行');
  assert(/已清洗理论工时=0 的 1 行/.test(meta), '卡片显示清洗条数');
  assert(!/· 3 行 ·/.test(meta), '未把被清洗行计入记录数');

  console.log(failed ? '\n失败 ' + failed + ' 项' : '\n全部通过');
  process.exit(failed ? 1 : 0);
})();
