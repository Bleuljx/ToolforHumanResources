/* ui_roster_reload.js — 回归：刷新后从 sessionStorage 重建的全局花名册，日期不能丢
 * 之前问题：日期单元格被重建为 Excel 数字序列号（如 46358），考勤按字符串解析失败 →
 * 入职/离职日期全空 → 在职无出勤把 2025 年就离职的人也算进去。
 */
const fs = require('fs');
const path = require('path');
const WS = 'C:/Users/liujx121/.workbuddy/binaries/node/workspace/node_modules';
const { JSDOM } = require(path.join(WS, 'jsdom'));
const root = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'dist/人力工具集成平台.html'), 'utf8');
const sleep = ms => new Promise(r => setTimeout(r, ms));
async function waitFor(fn, t) { const t0 = Date.now(); while (Date.now() - t0 < (t || 20000)) { if (fn()) return true; await sleep(60); } return false; }
let failed = 0;
function assert(c, m) { console.log((c ? '✓ ' : '✗ ') + m); if (!c) failed++; }

(async () => {
  /* 1) 花名册总览上传一份花名册（含日期列），拿到 sessionStorage 载荷 */
  const dom1 = new JSDOM(html, { runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true });
  const w1 = dom1.window, d1 = w1.document;
  await sleep(500);
  const buf = fs.readFileSync(path.join(__dirname, '统计-花名册样例.xlsx'));
  const f = new w1.File([new Uint8Array(buf)], '花名册.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const ev = new w1.Event('drop', { bubbles: true, cancelable: true });
  ev.dataTransfer = { files: [f] };
  d1.querySelector('#rosterDrop').dispatchEvent(ev);
  assert(await waitFor(() => w1.GlobalRoster.has(), 15000), '花名册总览识别到花名册');
  const ss = w1.sessionStorage.getItem('salaryTool.globalRoster.v1');
  assert(!!ss && ss.length > 100, 'sessionStorage 已暂存花名册');

  /* 2) 新页面（刷新场景）+ 全局花名册 → 考勤模块解析出的日期必须还在 */
  const dom2 = new JSDOM(html, {
    runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true,
    beforeParse(w) { w.sessionStorage.setItem('salaryTool.globalRoster.v1', ss); }
  });
  const w2 = dom2.window, d2 = w2.document;
  await sleep(600);
  const nav = d2.querySelector('[data-view="attendance"]');
  if (nav) nav.click();
  await sleep(600);
  const wb = w2.GlobalRoster.getWorkbook();
  const aoa = w2.XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' });
  const hs = aoa[0].map(x => String(x || '').trim()).filter(Boolean);
  const map = w2.AttCore.guessRosterMap(hs);
  const rows = w2.AttCore.parseRoster(wb, map);
  const withHire = rows.filter(r => /^\d{4}-\d{2}-\d{2}$/.test(r.hire)).length;
  const packed = JSON.parse(ss);
  const li = packed.keys.indexOf('leave');
  const expLeave = packed.rows.filter(a => a[li]).length;
  const withLeave = rows.filter(r => /^\d{4}-\d{2}-\d{2}$/.test(r.leave)).length;
  assert(rows.length > 0, '重建后的花名册能解析出员工行（' + rows.length + ' 行）');
  assert(withHire === rows.length, '刷新后入职日期全部保留（' + withHire + '/' + rows.length + '）');
  assert(withLeave === expLeave, '刷新后离职日期保留（' + withLeave + '/' + expLeave + ' 行有离职日期）');

  /* 3) 页面字段映射里，面试日期列能自动对上 */
  const mapTxt = Array.from(d2.querySelectorAll('#rosterPanel select')).map(s => s.dataset.rmap + '=' + s.value).join(', ');
  assert(/hire=/.test(mapTxt) && /leave=/.test(mapTxt), '考勤模块自动识别到入职/离职列：' + mapTxt);

  console.log(failed ? '\n有 ' + failed + ' 项失败' : '\n全部通过');
  process.exit(failed ? 1 : 0);
})();
