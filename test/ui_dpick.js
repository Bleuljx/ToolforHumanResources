/* ui_dpick.js — jsdom：全工具日期控件统一为方案 A 自绘日历（核算时间 / 核算周期 / 业务日期×2） */
const fs = require('fs');
const path = require('path');
const WS = process.env.NODE_PATH_WORKSPACE || 'C:/Users/liujx121/.workbuddy/binaries/node/workspace/node_modules';
const { JSDOM } = require(path.join(WS, 'jsdom'));

const root = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'dist/人力工具集成平台.html'), 'utf8');
const dom = new JSDOM(html, { runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true });
const win = dom.window, doc = win.document;

const sleep = ms => new Promise(r => setTimeout(r, ms));
let failed = 0;
function assert(c, m) { console.log((c ? '✓ ' : '✗ ') + m); if (!c) failed++; }

function text(el) { return el ? el.textContent.trim() : ''; }

(async () => {
  await sleep(600);

  /* 0. 全页面不再有原生 date 控件 */
  assert(doc.querySelectorAll('input[type="date"]').length === 0, '页面无原生 input[type=date]');
  assert(!!win.DPicker && !!doc.querySelectorAll('.dp').length, 'DPicker 组件已加载，页面共 ' + doc.querySelectorAll('.dp').length + ' 个日历控件');

  /* 1. 超7天未出勤：核算周期区间日历 */
  const idleHost = doc.querySelector('#idlePeriodPicker');
  assert(!!idleHost && !!idleHost.querySelector('.dp-field'), '超7天未出勤：核算周期为方案 A 日历框');
  assert(!!idleHost.closest('.idle-f-period'), '周期字段占 2 列（单排一行，不再拆两个输入框）');
  idleHost.querySelector('.dp-field').click();
  assert(idleHost.querySelector('.dp').classList.contains('open'), '点击整框弹出日历');
  const days = idleHost.querySelectorAll('.dp-day');
  assert(days.length >= 28, '日历渲染出 ' + days.length + ' 个日期格');
  days[0].click();
  const days2 = idleHost.querySelectorAll('.dp-day');   // 点第一下后日历重绘，需重新取
  days2[14].click();
  const is = doc.querySelector('#idlePStart').value, ie = doc.querySelector('#idlePEnd').value;
  assert(/^\d{4}-\d{2}-\d{2}$/.test(is) && /^\d{4}-\d{2}-\d{2}$/.test(ie) && is < ie, '选完起止后隐藏域同步：' + is + ' ~ ' + ie);
  assert(!idleHost.querySelector('.dp').classList.contains('open'), '选完自动收起');
  assert(text(idleHost.querySelector('.dp-start')) === is && text(idleHost.querySelector('.dp-end')) === ie, '字段显示与选中一致');
  // 「按数据填」后字段同步（不导入数据时只验证 toast 提示，不崩）
  doc.querySelector('#btnIdleDataEnd').click();
  await sleep(80);
  assert(/先导入|已按数据填/.test(text(doc.querySelector('#toast'))), '按数据填按钮仍可用（' + text(doc.querySelector('#toast')) + '）');

  /* 2. 薪资报送 · 导入模板业务日期（单选） */
  const impHost = doc.querySelector('#impDatePicker');
  assert(!!impHost && !!impHost.querySelector('.dp-field'), '导入模板：业务日期为方案 A 日历框');
  const impField = impHost.querySelector('.dp-field');
  impField.click();
  assert(impHost.querySelector('.dp').classList.contains('open'), '导入模板：点击整框弹出日历');
  assert(impHost.querySelectorAll('.dp-day').length >= 28, '导入模板：日历渲染日期格');
  assert(text(impHost.querySelector('.dp-start')) !== '', '导入模板：字段有显示文本（选择日期或已选值）');
  const impDay = impHost.querySelector('.dp-day:not(.se):nth-child(10)') || impHost.querySelector('.dp-day');
  const picked = impDay.dataset.day;
  impDay.click();
  assert(doc.querySelector('#impDate').value === picked, '导入模板：选一天后隐藏域 #impDate = ' + picked);
  assert(text(impHost.querySelector('.dp-start')) === picked, '导入模板：字段显示 ' + picked);
  assert(!impHost.querySelector('.dp').classList.contains('open'), '导入模板：单选后自动收起');
  await sleep(250);
  assert(!!JSON.parse(win.localStorage.getItem('salaryTool.cfg.v1') || '{}').importCfg, '导入模板：业务日期已写入配置');

  /* 3. 薪资报送 · 宽表业务日期（单选） */
  const wideHost = doc.querySelector('#wideDatePicker');
  assert(!!wideHost && !!wideHost.querySelector('.dp-field'), '宽表：业务日期为方案 A 日历框');
  wideHost.querySelector('.dp-field').click();
  const wideDay = wideHost.querySelector('.dp-day:not(.se):nth-child(12)') || wideHost.querySelector('.dp-day');
  const wp = wideDay.dataset.day;
  wideDay.click();
  assert(doc.querySelector('#wideDate').value === wp, '宽表：选一天后隐藏域 #wideDate = ' + wp);
  assert(text(wideHost.querySelector('.dp-start')) === wp, '宽表：字段显示 ' + wp);
  await sleep(250);   // saveConfig 有 150ms 防抖
  const wideCfg = JSON.parse(win.localStorage.getItem('salaryTool.cfg.v1') || '{}').wideCfg;
  assert(!!wideCfg && wideCfg.date === wp, '宽表：业务日期已写入配置');

  /* 4. 点外面关闭 */
  impField.click();
  assert(impHost.querySelector('.dp').classList.contains('open'), '再次打开导入模板日历');
  doc.body.dispatchEvent(new win.MouseEvent('mousedown', { bubbles: true }));
  assert(!impHost.querySelector('.dp').classList.contains('open'), '点击日历外部自动收起');

  console.log(failed ? '\n失败 ' + failed + ' 项' : '\n全部通过');
  process.exit(failed ? 1 : 0);
})();
