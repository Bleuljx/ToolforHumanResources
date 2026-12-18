/* ui_ins.js — 花名册总览：共享支持中心无项目不算异常；保险险种无雇主责任险算异常；五险核对名单分页 */
const fs = require('fs');
const path = require('path');
const WS = 'C:/Users/liujx121/.workbuddy/binaries/node/workspace/node_modules';
const { JSDOM } = require(path.join(WS, 'jsdom'));
const XLSX = require(path.join(__dirname, '..', 'vendor', 'xlsx.js'));
const root = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'dist/人力工具集成平台.html'), 'utf8');
const sleep = ms => new Promise(r => setTimeout(r, ms));
async function waitFor(fn, t) { const t0 = Date.now(); while (Date.now() - t0 < (t || 20000)) { if (fn()) return true; await sleep(60); } return false; }
let failed = 0;
function assert(c, m) { console.log((c ? '✓ ' : '✗ ') + m); if (!c) failed++; }

const headers = ['员工姓名', '最新所属组织名称', '战图项目名称', '员工编码', '供应商名称', '最新职位名称',
  '本次入职日期', '离职日期', '手机号码', '工种', '入职来源', '用工关系', '联系电话',
  '购买保险', '保险险种', '身份证地址', '现居住地', '通信地址', '在职状态'];
const A = '生育保险；工伤保险；失业保险；医疗保险；养老保险；雇主责任险';
const B = '养老保险；医疗保险；失业保险；工伤保险；生育保险；雇主责任险';
function person(id, ins, org, project, buy) {
  return ['测试' + id, org || '某某调度中心', project === undefined ? '项目P' : project, id, '测试供应商', '操作员',
    '2024-01-01', '', '13800001001', '操作工', '社会招聘', '劳务外包', '13900001002',
    buy === undefined ? '是' : buy, ins, '浙江省杭州市', '杭州市', '杭州市', '在职'];
}
const aoa = [headers];
for (let i = 1; i <= 25; i++) aoa.push(person('B' + String(i).padStart(2, '0'), i % 2 ? A : B));
aoa.push(person('C01', '雇主责任险'));                       // 只有雇主责任险，不进五险名单
aoa.push(person('C02', '团体意外险'));                       // 买了保险但没雇主责任险 → 异常
aoa.push(person('C03', '雇主责任险', '共享支持中心', ''));   // 共享支持中心无项目 → 不算异常
aoa.push(person('C04', '', '某某调度中心', '项目P', '否'));  // 没买保险 → 不重复报险种异常
const ws = XLSX.utils.aoa_to_sheet(aoa);
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, ws, '人员花名册');
const xlsxPath = path.join(__dirname, 'ins_sample.xlsx');
fs.writeFileSync(xlsxPath, XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));

(async () => {
  const dom = new JSDOM(html, {
    runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true,
    beforeParse(w) { w.localStorage.setItem('salaryTool.supplierMap.v1', JSON.stringify([{ sup: '测试供应商', relations: ['劳务外包'] }])); }
  });
  const w = dom.window, d = w.document;
  const jsErrors = [];
  w.addEventListener('error', e => jsErrors.push(e.message || 'error'));
  await sleep(600);

  const buf = fs.readFileSync(xlsxPath);
  const f = new w.File([new Uint8Array(buf)], '花名册.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const ev = new w.Event('drop', { bubbles: true, cancelable: true });
  ev.dataTransfer = { files: [f] };
  d.querySelector('#rosterDrop').dispatchEvent(ev);
  assert(await waitFor(() => d.querySelector('#insCount') && d.querySelector('#insCount').textContent === '25 人', 15000),
    '识别到保险险种列，五险核对名单 25 人');

  const insTxt = d.querySelector('#insList').textContent;
  assert(d.querySelectorAll('#insList tbody tr').length === 20, '五险名单第一页 20 条');
  assert(/共 25 人 · 第 1\/2 页/.test(insTxt), '五险名单分页信息正确');
  assert(insTxt.indexOf('生育保险；工伤保险；失业保险；医疗保险；养老保险；雇主责任险') >= 0,
    '险种顺序不限，展示按标准顺序重排');
  assert(insTxt.indexOf('雇主责任险；') < 0 && insTxt.indexOf('；雇主责任险；') < 0,
    '名单里没有只买雇主责任险的人');

  const next = d.querySelector('#insList .pg-btn[data-ins-page="1"]');
  assert(!!next, '存在第 2 页按钮');
  if (next) {
    next.click();
    await sleep(100);
    assert(d.querySelectorAll('#insList tbody tr').length === 5, '第二页 5 条');
  }

  const faults = d.querySelector('#rosterFaults').textContent;
  const faultRows = Array.from(d.querySelectorAll('#rosterFaults tbody tr'));
  const rowOf = id => faultRows.find(r => r.children[0] && r.children[0].textContent.trim() === id);
  const r2 = rowOf('C02'), r3 = rowOf('C03'), r4 = rowOf('C04');
  assert(!!r2 && /保险险种未选雇主责任险/.test(r2.textContent), '买保险但险种无雇主责任险 → 异常');
  assert(!r3 || !/共享支持中心/.test(r3.textContent), '共享支持中心没有战图项目 → 不再算异常');
  assert(!r4 || !/保险险种未选雇主责任险/.test(r4.textContent), '没买保险的人不重复报险种异常');
  assert(!!d.querySelector('#btnInsExport'), '五险名单导出按钮存在');
  assert(jsErrors.length === 0, '无 JS 报错' + (jsErrors.length ? '：' + jsErrors.join(';') : ''));

  console.log(failed ? '\n有 ' + failed + ' 项失败' : '\n全部通过');
  process.exit(failed ? 1 : 0);
})();
