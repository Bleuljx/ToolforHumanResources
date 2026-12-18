/* perf_real.js — 真实花名册：刷新到首页耗时 + 五险名单/异常结果核对 */
const fs = require('fs');
const path = require('path');
const WS = 'C:/Users/liujx121/.workbuddy/binaries/node/workspace/node_modules';
const { JSDOM } = require(path.join(WS, 'jsdom'));
const root = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'dist/人力工具集成平台.html'), 'utf8');
const sleep = ms => new Promise(r => setTimeout(r, ms));
async function waitFor(fn, t) { const t0 = Date.now(); while (Date.now() - t0 < (t || 30000)) { if (fn()) return true; await sleep(40); } return false; }
const real = 'C:/Users/liujx121/Downloads/人员花名册_20200101-20270131 (3).xlsx';

(async () => {
  // 1) 首次上传真实花名册，拿到 sessionStorage 载荷
  const t0 = Date.now();
  const dom1 = new JSDOM(html, { runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true });
  const w1 = dom1.window, d1 = w1.document;
  await waitFor(() => d1.querySelector('#insList'), 20000);
  console.log('空页面到首页就绪：' + (Date.now() - t0) + ' ms');
  const buf = fs.readFileSync(real);
  const f = new w1.File([new Uint8Array(buf)], '花名册.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const ev = new w1.Event('drop', { bubbles: true, cancelable: true });
  ev.dataTransfer = { files: [f] };
  d1.querySelector('#rosterDrop').dispatchEvent(ev);
  await waitFor(() => w1.sessionStorage.getItem('salaryTool.globalRoster.v1'), 60000);
  console.log('真实花名册上传后：五险名单 ' + d1.querySelector('#insCount').textContent +
    '，异常 ' + d1.querySelector('#faultCount').textContent);
  const ss = w1.sessionStorage.getItem('salaryTool.globalRoster.v1');
  console.log('sessionStorage 载荷：' + (ss ? ss.length : 0) + ' 字符');
  const g = w1.GlobalRoster.get();
  const raw = g.raw || [];
  const yes = raw.filter(r => String(r.ins || '').trim() === '是');
  const bad = yes.filter(r => String(r.insTypes || '').indexOf('雇主责任险') < 0);
  console.log('调试：购买保险=是 ' + yes.length + ' 人，其中险种无雇主责任险 ' + bad.length + ' 人');
  console.log('调试：样例 ' + JSON.stringify(yes.slice(0, 2).map(r => ({ ins: r.ins, insTypes: r.insTypes }))));
  const scoped = raw.filter(r => !r.leave || r.status === '在职');
  const scopedBad = scoped.filter(r => String(r.ins || '').trim() === '是' && String(r.insTypes || '').indexOf('雇主责任险') < 0);
  console.log('调试：在职范围内购买=是且险种无雇主责任险 ' + scopedBad.length + ' 人');
  const faultTxt = d1.querySelector('#rosterFaults').textContent;
  console.log('含「保险险种未选雇主责任险」：' + (faultTxt.match(/保险险种未选雇主责任险/g) || []).length + ' 条');
  const shareHits = (faultTxt.match(/[^\n]{0,40}共享支持中心[^\n]{0,60}/g) || []);
  console.log('含「共享支持中心」异常：' + shareHits.length + ' 条 ' + JSON.stringify(shareHits.slice(0, 2)));

  // 2) 刷新场景：带 session 重新打开到首页
  const t2 = Date.now();
  const dom2 = new JSDOM(html, {
    runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true,
    beforeParse(w) { w.sessionStorage.setItem('salaryTool.globalRoster.v1', ss); }
  });
  const d2 = dom2.window.document;
  await waitFor(() => d2.querySelector('#insCount') && d2.querySelector('#insCount').textContent === '45 人', 30000);
  console.log('带花名册刷新到首页就绪：' + (Date.now() - t2) + ' ms，五险名单 ' + d2.querySelector('#insCount').textContent);
  process.exit(0);
})();
