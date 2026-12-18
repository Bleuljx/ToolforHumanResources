/* ui_dlist.js — datalist 点整个输入框展开；文案精简；五险名单居中 */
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
  const dom = new JSDOM(html, { runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true });
  const w = dom.window, d = w.document;
  await sleep(600);
  const buf = fs.readFileSync(path.join(__dirname, 'ins_sample.xlsx'));
  const f = new w.File([new Uint8Array(buf)], '花名册.xlsx', { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const ev = new w.Event('drop', { bubbles: true, cancelable: true });
  ev.dataTransfer = { files: [f] };
  d.querySelector('#rosterDrop').dispatchEvent(ev);
  assert(await waitFor(() => w.GlobalRoster.has(), 15000), '花名册已上传');

  // 1) 点整个供应商输入框展开
  const sup = d.querySelector('.sup-name');
  assert(!!sup && !!sup.getAttribute('list'), '供应商输入框带 datalist');
  sup.click();
  await sleep(80);
  const pop = d.querySelector('.dlist-pop');
  assert(!!pop && pop.style.display === 'block', '点击输入框（不是小标）弹出下拉');
  assert(!!pop && pop.textContent.indexOf('测试供应商') >= 0, '下拉里列出花名册解析出的供应商');

  // 2) 点选项写回并触发 change
  const opt = Array.from(pop.querySelectorAll('.dlist-opt')).find(o => o.getAttribute('data-val') === '测试供应商');
  assert(!!opt, '存在「测试供应商」选项');
  if (opt) {
    opt.dispatchEvent(new w.MouseEvent('mousedown', { bubbles: true }));
    await sleep(80);
    assert(sup.value === '测试供应商', '点选项后输入框写回值');
    const sm = JSON.parse(w.localStorage.getItem('salaryTool.supplierMap.v1') || '[]');
    assert(sm[0] && sm[0].sup === '测试供应商', 'change 事件照常触发并保存映射');
  }

  // 3) 用工关系框、薪资报送的薪酬项目框同样可点整框展开
  const rel = d.querySelector('.sup-rel');
  rel.click(); await sleep(60);
  assert(d.querySelector('.dlist-pop').style.display === 'block', '用工关系框点击整框展开');
  const probe = d.createElement('input');
  probe.setAttribute('list', 'optList');
  d.body.appendChild(probe);
  probe.click(); await sleep(60);
  assert(d.querySelector('.dlist-pop').style.display === 'block' &&
    d.querySelector('.dlist-pop').textContent.length > 100, '其他 datalist 输入框（薪酬项目）点击整框展开');

  // 4) 文案与居中
  assert(d.body.textContent.indexOf('这是必填项') < 0, '供应商说明里去掉了「这是必填项」');
  const t = d.querySelector('#insList table');
  assert(!!t && t.classList.contains('ins-table'), '五险名单表格带居中样式类');

  console.log(failed ? '\n有 ' + failed + ' 项失败' : '\n全部通过');
  process.exit(failed ? 1 : 0);
})();
