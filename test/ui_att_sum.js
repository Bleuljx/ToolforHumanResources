/* ui_att_sum.js — jsdom：考勤统计结果（第4框）→ 汇总小卡 + 分页工时差异明细 + 分页在职未出勤 */
const fs = require('fs');
const path = require('path');
const WS = process.env.NODE_PATH_WORKSPACE || 'C:/Users/liujx121/.workbuddy/binaries/node/workspace/node_modules';
const { JSDOM } = require(path.join(WS, 'jsdom'));

const root = path.join(__dirname, '..');
const html = fs.readFileSync(path.join(root, 'dist/人力工具集成平台.html'), 'utf8');
const outDir = path.join(__dirname, 'att_sum_out');
if (!fs.existsSync(outDir)) fs.mkdirSync(outDir, { recursive: true });
else fs.readdirSync(outDir).forEach(f => { try { fs.unlinkSync(path.join(outDir, f)); } catch (e) { } });

const dom = new JSDOM(html, { runScripts: 'dangerously', url: 'https://local.test/', pretendToBeVisual: true });
const win = dom.window, doc = win.document;

const blobs = [], downloads = [];
win.URL.createObjectURL = function (b) { blobs.push(b); return 'blob:test/' + blobs.length; };
win.URL.revokeObjectURL = function () { };
win.HTMLAnchorElement.prototype.click = function () {
  downloads.push({ name: this.download, blob: blobs[parseInt(String(this.href).split('/').pop(), 10) - 1] });
};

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

  dropInto('summary', path.join(__dirname, '统计-异常样例.xlsx'));
  dropInto('roster', path.join(__dirname, '统计-花名册样例.xlsx'));
  assert(await waitFor(() => doc.querySelectorAll('#list-summary .file-item').length === 1), '统计结果文件进入第 4 框');
  assert(await waitFor(() => /识别到 62 名员工/.test(doc.querySelector('#list-roster').textContent)), '花名册识别 62 人（含 2 名其他蝶城）');
  await sleep(300);

  doc.querySelector('#btnAttRun').click();
  assert(await waitFor(() => doc.querySelector('[data-subtab="2"]')), '生成后出现工时差异明细标签页');
  await sleep(400);

  /* ① 汇总卡：与三个模块大卡同样结构 */
  const card = doc.querySelector('#sumStatCard');
  assert(!!card, '存在汇总卡 #sumStatCard');
  assert(!!card && card.classList.contains('module-card'), '汇总卡用 module-card 样式');
  assert(/^考勤统计结果$/.test(card.querySelector('.mc-title').textContent), '卡片标题为「考勤统计结果」');
  assert(!!card.querySelector('#btnSumStatDl'), '卡片内有下载按钮');
  const stats = Array.from(card.querySelectorAll('.mc-stat')).map(x => x.textContent);
  assert(stats.length === 4, '卡片数字 4 项：' + stats.join(' | '));
  assert(/^45合并人数$/.test(stats[0]), '合并人数 45');
  assert(/^30问题汇总$/.test(stats[1]), '问题汇总 30');
  assert(/^15在职未出勤$/.test(stats[2]), '在职未出勤 15（同蝶城 60 人 - 45 人都在统计结果里；其他蝶城 2 人已排除）');
  assert(!!card.querySelector('.mc-stats'), '数字区用 mc-stats 样式（不再是大卡片里的旧 rc-stats）');

  /* ② 工时差异明细：并入标签页 + 自适应列宽 + 分页 */
  const ftab = doc.querySelector('[data-subtab="2"]');
  assert(/工时差异明细/.test(ftab.textContent), '第三个标签是「工时差异明细」');
  assert(!doc.querySelector('#sumStd') && !doc.querySelector('#sumTol'), '标准工时/容差输入已移除');
  assert(!/改完点「开始生成」重新统计/.test(doc.querySelector('#attResults').textContent), '不再有重新统计提示');
  ftab.click();
  const fwrap = doc.querySelector('#subWrap2');
  assert(!!fwrap, '工时差异明细挂在标签页容器 #subWrap2');
  const tbl = fwrap.querySelector('table');
  assert(!!tbl && tbl.classList.contains('auto'), '明细表使用 auto 列宽（table-layout:auto）');
  assert(/att-table\.auto\{table-layout:auto\}/.test(html), 'CSS 里有 .att-table.auto{table-layout:auto}');
  const heads = Array.from(tbl.querySelectorAll('thead th')).map(t => t.textContent);
  assert(heads.join(',') === '工号,姓名,蝶城,项目,月份,异常类型,说明', '表头列：' + heads.join(','));
  assert(!!tbl.querySelector('td.wrap-col'), '说明列可换行（不被截断）');
  assert(fwrap.querySelectorAll('tbody tr').length <= 20, '每页最多 20 行');
  const pager = fwrap.querySelector('.sum-pager');
  assert(!!pager, '明细表带分页条');
  const total = Number((pager.querySelector('.pg-info').textContent.match(/共 (\d+) 条/) || [])[1]);
  console.log('   ↳ 工时差异共 ' + total + ' 条');
  if (total > 20) {
    const firstBefore = fwrap.querySelector('tbody tr').textContent;
    const pageBtns = Array.from(fwrap.querySelectorAll('.pg-btn')).filter(b => b.textContent === '2');
    assert(pageBtns.length === 1, '有第 2 页按钮');
    pageBtns[0].click();
    assert(await waitFor(() => fwrap.querySelector('tbody tr').textContent !== firstBefore), '翻页后内容变化');
    assert(/第 2\//.test(fwrap.querySelector('.pg-info').textContent), '分页信息显示第 2 页');
  }

  /* ③ 核算时间：自定义日历控件（整框可点、单排） */
  const field = doc.querySelector('#periodField');
  assert(!!field && !!doc.querySelector('#periodPop'), '配置区有自定义日期区间控件');
  const now = new Date();
  const p2 = n => n < 10 ? '0' + n : '' + n;
  const first = now.getFullYear() + '-' + p2(now.getMonth() + 1) + '-01';
  const today = now.getFullYear() + '-' + p2(now.getMonth() + 1) + '-' + p2(now.getDate());
  const st0 = doc.querySelector('#dpStartTxt').textContent, en0 = doc.querySelector('#dpEndTxt').textContent;
  assert(st0 === first && en0 === today, '默认 ' + st0 + ' ~ ' + en0);
  assert(/class="dp-field"/.test(html) && /border-radius:var\(--dp-r\)/.test(html), '自定义圆角控件样式');
  assert(!/input type="date" id="periodStart"/.test(html), '不再使用浏览器原生 date 输入框');
  assert(/\.period-row\{[^}]*flex-wrap:wrap/.test(html) === false, '不再有会换行的旧 period-row');
  field.click();
  assert(doc.querySelector('#periodPicker').classList.contains('open'), '点击整个日期框弹出日历');
  assert(/年\d+月/.test(doc.querySelector('.dp-title').textContent), '日历显示年月标题');
  assert(doc.querySelectorAll('#periodPop .dp-day').length >= 28, '日历渲染出日期格子');
  const seCount = doc.querySelectorAll('#periodPop .dp-day.se, #periodPop .dp-day.in').length;
  assert(seCount >= 2, '当前区间在日历上有高亮（' + seCount + ' 天）');
  // 关掉再开：状态正常
  field.click();
  assert(!doc.querySelector('#periodPicker').classList.contains('open'), '再次点击收起日历');

  /* ④ 统计结果在职未出勤：第 4 个分页标签 + 剔除工具 */
  assert(!doc.querySelector('#sumNoAttCard'), '独立在职未出勤卡已移除');
  const ntab = doc.querySelector('[data-subtab="3"]');
  assert(!!ntab && /统计结果在职未出勤明细/.test(ntab.textContent), '第 4 个标签是「统计结果在职未出勤明细」');
  ntab.click();
  const nwrap = doc.querySelector('#subWrap3');
  assert(!!nwrap.querySelector('.sum-pager'), '统计结果在职未出勤带分页');
  assert(nwrap.querySelectorAll('tbody tr').length <= 20, '每页最多 20 行');
  const nm2 = nwrap.querySelector('.pg-info').textContent.match(/共 (\d+)/);
  const nTotalBefore = nm2 ? Number(nm2[1]) : 0;
  console.log('   ↳ 统计结果在职未出勤共 ' + nTotalBefore + ' 人');
  assert(nTotalBefore === 15, '同蝶城口径下 15 人');
  assert(!nwrap.textContent.includes('外城甲') && !nwrap.textContent.includes('外城乙'), '其他蝶城人员不计入');
  if (nTotalBefore > 1) {
    const nameCell = nwrap.querySelector('tbody tr td:nth-child(2)');
    const nm = nameCell ? nameCell.textContent : '';
    const ex = doc.querySelector('#sumExclInput');
    assert(!!ex, '标签页内保留剔除输入框');
    ex.value = nm;
    ex.dispatchEvent(new win.Event('input', { bubbles: true }));
    await sleep(150);
    assert(!nwrap.textContent.includes(nm), '剔除 ' + nm + ' 后该人从表里消失');
    const statTxt = card.querySelector('#sumNoAttCount').parentElement.textContent; assert(new RegExp('^' + (nTotalBefore - 1) + '在职未出勤$').test(statTxt), '卡片数字同步减少（实际 ' + statTxt + '）');
    ex.value = ''; ex.dispatchEvent(new win.Event('input', { bubbles: true }));
    await sleep(150);
  }
  // 用日历把核算时间改到 2023-12：反复点「上个月」，再点 1 号和 31 号
  field.click();
  let guard = 0;
  while (!/^2023年12月$/.test(doc.querySelector('.dp-title').textContent) && guard++ < 60) {
    doc.querySelector('#periodPop .dp-nav[data-nav="-1"]').click();
  }
  assert(/^2023年12月$/.test(doc.querySelector('.dp-title').textContent), '日历可翻到 2023年12月');
  doc.querySelector('#periodPop .dp-day[data-day="2023-12-01"]').click();
  assert(doc.querySelector('#dpStartTxt').textContent === '2023-12-01', '点第一下选中开始日并即时预览');
  doc.querySelector('#periodPop .dp-day[data-day="2023-12-31"]').click();
  await sleep(300);
  assert(!doc.querySelector('#periodPicker').classList.contains('open'), '选完结束日自动收起日历');
  assert(doc.querySelector('#dpStartTxt').textContent === '2023-12-01' && doc.querySelector('#dpEndTxt').textContent === '2023-12-31',
    '字段显示新区间 2023-12-01 → 2023-12-31');
  const after = doc.querySelector('#sumNoAttCount').parentElement.textContent;
  assert(/^0在职未出勤$/.test(after), '核算时间改到入职前后在职未出勤归零（实际 ' + after + '）');
  // 用「本月」快捷恢复
  field.click();
  doc.querySelector('#periodPop .dp-preset[data-preset="this"]').click();
  await sleep(300);
  assert(doc.querySelector('#dpStartTxt').textContent === first && doc.querySelector('#dpEndTxt').textContent === today,
    '「本月」快捷恢复本月1号~今天');

  /* ④ 下载 */
  doc.querySelector('#btnSumStatDl').click();
  assert(await waitFor(() => downloads.length === 1, 30000), '点击下载产生文件');
  if (downloads[0]) {
    const ab = await downloads[0].blob.arrayBuffer();
    const fp = path.join(outDir, downloads[0].name);
    fs.writeFileSync(fp, Buffer.from(ab));
    const st = fs.statSync(fp);
    assert(st.size > 5000, '导出文件 ' + downloads[0].name + ' 大小 ' + (st.size / 1024).toFixed(0) + ' KB');
  }

  console.log(failed ? '\n失败 ' + failed + ' 项' : '\n全部通过');
  process.exit(failed ? 1 : 0);
})();
