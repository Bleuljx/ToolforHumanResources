/* ============================================================
 * att-app.js — 考勤处理模块界面
 * 三个上传区（外包SHR / RM / 花名册）+ 花名册映射 + 外包考勤岗位剔除 + 生成与下载
 * ============================================================ */
(function () {
  'use strict';

  var XLSX = window.XLSX;
  var A = window.AttCore;
  var W = window.XlsxWriter;
  var Z = window.ZipUtil;
  var CFG_KEY = 'salaryTool.att.v1';
  var FILE_ID = 0;

  var state = {
    shr: [],        // [{id, name, buffer, parsed, sheetName}]
    rm: [],
    roster: null,   // {id, name, buffer, wb, rows, headers}
    cfg: null,
    results: null,  // {files:[{name,blob,city}], cities, summary, problems}
    postOptions: [],  // 外包考勤里出现的岗位名（下拉多选候选）
    seenPosts: {},    // 已自动带入过「机师」岗位，避免用户取消后被重新加回
    rosterGuessed: false,
    /* 考勤统计结果处理（第 4 个上传框） */
    summary: [],        // [{id,name,buffer,parsed:{headers,rows,sheet}}]
    sumRes: null,       // {mergedRows, keptHeaders, faults, noRec, monthLabel}
    sumExcl: '',        // 剔除输入框（工号/姓名，逗号分隔）
    sumExclPosts: {},   // 勾选要剔除的岗位
    sumBlob: null,      // 统计结果 Excel
    subPages: [0, 0, 0, 0] // 结果区四个标签页的分页
  };

  /* ---------------- 小工具 ---------------- */
  function $(sel, ctx) { return (ctx || document).querySelector(sel); }
  function $$(sel, ctx) { return Array.prototype.slice.call((ctx || document).querySelectorAll(sel)); }
  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  var toastTimer = null;
  function toast(msg, type) {
    var t = $('#toast');
    t.textContent = msg;
    t.className = 'toast show' + (type ? ' ' + type : '');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.className = 'toast'; }, 2600);
  }

  function deepMerge(base, extra) {
    var out = JSON.parse(JSON.stringify(base));
    if (!extra) return out;
    Object.keys(extra).forEach(function (k) {
      if (extra[k] && typeof extra[k] === 'object' && !Array.isArray(extra[k]) &&
          out[k] && typeof out[k] === 'object' && !Array.isArray(out[k])) out[k] = deepMerge(out[k], extra[k]);
      else out[k] = extra[k];
    });
    return out;
  }
  function loadCfg() {
    try { return deepMerge(A.DEFAULT_CONFIG, JSON.parse(localStorage.getItem(CFG_KEY) || '{}')); }
    catch (e) { return JSON.parse(JSON.stringify(A.DEFAULT_CONFIG)); }
  }
  var saveTimer = null;
  function saveCfg() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(function () {
      try { localStorage.setItem(CFG_KEY, JSON.stringify(state.cfg)); } catch (e) { /* 忽略 */ }
    }, 200);
  }

  function downloadBlob(blob, name) {
    if (window.navigator && window.navigator.msSaveOrOpenBlob) { window.navigator.msSaveOrOpenBlob(blob, name); return; }
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 800);
  }

  /* ---------------- 文件接收 ---------------- */

  function addFiles(zone, fileList) {
    var files = Array.prototype.slice.call(fileList).filter(function (f) { return /\.(xlsx|xlsm|xls)$/i.test(f.name); });
    if (!files.length) { toast('请选择 .xlsx / .xlsm / .xls 文件', 'warn'); return; }
    var pending = files.length;
    files.forEach(function (f) {
      var reader = new FileReader();
      reader.onload = function () {
        var buf = reader.result;
        if (zone === 'roster') {
          var wb;
          try { wb = XLSX.read(new Uint8Array(buf), { type: 'array', cellDates: true }); }
          catch (e) { toast('花名册解析失败：' + f.name, 'warn'); done(); return; }
          state.roster = { id: ++FILE_ID, name: f.name, buffer: buf, wb: wb, rows: [], headers: [] };
          state.rosterDismissed = false;
          refreshRoster();
        } else if (zone === 'summary') {
          var sp;
          try {
            var ws2 = XLSX.read(new Uint8Array(buf), { type: 'array', cellDates: true });
            sp = parseSummaryFile(ws2, f.name);
          } catch (e) { sp = { error: '解析失败：' + e.message, headers: [], rows: [] }; }
          state.summary.push({ id: ++FILE_ID, name: f.name, buffer: buf, parsed: sp });
        } else {
          var parsed;
          try {
            var w = XLSX.read(new Uint8Array(buf), { type: 'array', cellDates: true });
            parsed = A.parseAttFile(w, f.name, zone);
          } catch (e) { parsed = { fileName: f.name, type: zone, error: '解析失败：' + e.message, headers: [], rows: [] }; }
          state[zone].push({ id: ++FILE_ID, name: f.name, buffer: buf, parsed: parsed });
          refreshMachine();
        }
        done();
      };
      reader.readAsArrayBuffer(f);
    });
    function done() { if (--pending === 0) renderAll(); }
  }

  function removeItem(zone, id) {
    if (zone === 'roster') { state.roster = null; state.rosterDismissed = true; }
    else state[zone] = state[zone].filter(function (x) { return x.id !== id; });
    refreshMachine();
    renderAll();
  }

  /* 全局花名册兜底：本模块没传花名册、用户没主动清空过时，用总览页的全局花名册 */
  function applyGlobalRoster() {
    if (!window.GlobalRoster || !window.GlobalRoster.has()) return;
    if (state.roster) return;
    if (state.rosterDismissed) return;
    var wb = window.GlobalRoster.getWorkbook();
    if (!wb) return;
    state.roster = { id: ++FILE_ID, name: window.GlobalRoster.getName(), buffer: null, wb: wb, rows: [], headers: [], fromGlobal: true };
    state.rosterGuessed = false;
    refreshRoster();
  }

  /* ---------------- 花名册映射 ---------------- */

  function rosterHeaders() {
    if (!state.roster || !state.roster.wb) return [];
    var ws = state.roster.wb.Sheets[state.roster.wb.SheetNames[0]];
    if (!ws || !ws['!ref']) return [];
    var range = ws['!ref'];
    var colN = range.match(/:([A-Z]+)/)[1], n = 0;
    for (var i = 0; i < colN.length; i++) n = n * 26 + colN.charCodeAt(i) - 64;
    var endRowM = range.match(/(\d+):[A-Z]+(\d+)$/);
    var endRow = endRowM ? Number(endRowM[2]) : 1;
    var out = [];
    for (var r = 1; r <= Math.min(6, endRow); r++) {
      var vals = [];
      for (var c = 1; c <= n; c++) {
        var addr = String.fromCharCode(64 + Math.min(c, 26)) + r;
        var cell = ws[addr];
        vals.push(cell ? String(cell.v != null ? cell.v : cell.w || '').trim() : '');
      }
      var hits = 0;
      A.ROSTER_FIELDS.forEach(function (f) {
        if (vals.indexOf(f.label) >= 0 || f.aliases.some(function (a) { return vals.indexOf(a) >= 0; })) hits++;
      });
      if (hits >= 2) return vals.filter(function (v) { return v; });
    }
    return [];
  }

  function refreshRoster() {
    if (!state.roster) return;
    var hs = rosterHeaders();
    state.roster.headers = hs;
    if (!state.rosterGuessed) {
      var guess = A.guessRosterMap(hs);
      Object.keys(guess).forEach(function (k) { state.cfg.rosterMap[k] = guess[k]; });
      state.rosterGuessed = true;
      saveCfg();
    }
    reparseRoster();
  }

  function reparseRoster() {
    if (!state.roster || !state.roster.wb) return;
    try { state.roster.rows = A.parseRoster(state.roster.wb, state.cfg.rosterMap); }
    catch (e) { state.roster.rows = []; }
  }

  /* ---------------- 剔除岗位候选 ---------------- */

  function refreshMachine() {
    var posts = {}, order = [];
    state.shr.forEach(function (f) {
      (f.parsed.rows || []).forEach(function (r) {
        var p = r.post || '';
        if (!p || posts[p]) return;
        posts[p] = true; order.push(p);
      });
    });
    state.postOptions = order.sort(function (a, b) { return a.localeCompare(b, 'zh'); });
    var shifts = state.cfg.machineShifts || (state.cfg.machineShifts = []);
    // 首次出现的岗位名含「机师」时自动带入（用户手动取消后不再自动加回）
    state.postOptions.forEach(function (p) {
      if (state.seenPosts[p]) return;
      state.seenPosts[p] = 1;
      if (p.indexOf('机师') >= 0 && shifts.indexOf(p) < 0) shifts.push(p);
    });
    saveCfg();
  }

  /* ---------------- 渲染 ---------------- */

  function renderAll() {
    renderZones();
    renderRosterPanel();
    renderMachinePanel();
    renderPeriodPanel();
    renderPeriod();
  }

  function zoneHtml(zone, title, sub, multiple) {
    var list = zone === 'roster' ? (state.roster ? [state.roster] : []) : (state[zone] || []);
    var h = '<div class="att-zone"><div class="drop" id="drop-' + zone + '">' +
      '<button type="button" class="zone-clear" data-clear="' + zone + '" title="清空本框所有文件"' +
      (list.length ? '' : ' disabled') + '>清空</button>' +
      '<div class="d-main">' + title + '</div><div class="d-sub">' + sub + '</div>' +
      '<input type="file" id="picker-' + zone + '" accept=".xlsx,.xlsm,.xls"' + (multiple ? ' multiple' : '') + ' class="hidden"></div>' +
      '<div class="file-list" id="list-' + zone + '">';
    list.forEach(function (item) {
      var err = item.parsed && item.parsed.error;
      var info = '';
      if (zone === 'roster') {
        info = item.rows.length ? '识别到 ' + item.rows.length + ' 名员工' : '尚未配置字段映射';
      } else if (zone === 'summary') {
        info = err ? ('⚠ ' + esc(err))
          : ('工作表「' + esc(item.parsed.sheet) + '」· ' + item.parsed.rows.length + ' 行 · ' + item.parsed.headers.length + ' 列');
      } else {
        info = err ? ('⚠ ' + esc(err)) : ('工作表「' + esc(item.parsed.sheetName) + '」· ' + item.parsed.rows.length + ' 行 · 蝶城：' + esc(item.parsed.city) +
          (item.parsed.cleanedZeroTheory ? ' · 已清洗理论工时=0 的 ' + item.parsed.cleanedZeroTheory + ' 行' : ''));
      }
      h += '<div class="file-item"><div class="fi-head"><div class="fi-name"><span class="fi-dot" style="background:' +
        (err ? 'var(--red)' : 'var(--green)') + '"></span><span class="fi-nm">' + esc(item.name) + '</span>' +
        (item.fromGlobal ? '<span class="fi-global">全局</span>' : '') + '</div>' +
        '<button class="btn-ghost" data-remove="' + zone + ':' + item.id + '">移除</button></div>' +
        '<div class="att-file-meta">' + info + '</div></div>';
    });
    h += '</div></div>';
    return h;
  }

  function renderZones() {
    var box = $('#attZones');
    if (!box) return;
    box.innerHTML =
      zoneHtml('shr', '外包考勤（SHR）', '含「SHR员工考勤」工作表的原始导出', true) +
      zoneHtml('rm', '机师岗 RM 考勤', '原始导出，取第 1 张工作表', true) +
      zoneHtml('roster', '人员花名册', '全量人员一张表（用于匹配项目/在职）', false) +
      zoneHtml('summary', '考勤统计结果', 'SHRid/工号 + 计薪天数 + 工时，支持多份一起传', true);
    ['shr', 'rm', 'roster', 'summary'].forEach(function (zone) {
      (function (zone) {
        var drop = $('#drop-' + zone), picker = $('#picker-' + zone);
        drop.addEventListener('click', function (e) {
          if (e.target.closest('[data-clear]')) return;
          if (e.target === drop || !e.target.closest('input')) picker.click();
        });
        picker.addEventListener('change', function () { addFiles(zone, picker.files); picker.value = ''; });
        drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('drag'); });
        drop.addEventListener('dragleave', function () { drop.classList.remove('drag'); });
        drop.addEventListener('drop', function (e) {
          e.preventDefault(); drop.classList.remove('drag');
          addFiles(zone, e.dataTransfer.files);
        });
      })(zone);
    });
    $$('[data-remove]', box).forEach(function (b) {
      b.addEventListener('click', function () {
        var p = b.dataset.remove.split(':');
        removeItem(p[0], Number(p[1]));
      });
    });
    $$('[data-clear]', box).forEach(function (b) {
      b.addEventListener('click', function (e) { e.stopPropagation(); clearZone(b.dataset.clear); });
    });
  }

  function clearZone(zone) {
    if (zone === 'roster') { state.roster = null; state.rosterDismissed = true; }
    else if (zone === 'summary') { state.summary = []; state.sumRes = null; state.sumBlob = null; }
    else state[zone] = [];
    refreshMachine();
    renderAll();
    renderResults();
    toast('已清空「' + ({ shr: '外包考勤（SHR）', rm: '机师岗 RM 考勤', roster: '人员花名册', summary: '考勤统计结果' }[zone] || zone) + '」', 'ok');
  }

  function renderRosterPanel() {
    var box = $('#rosterPanel');
    if (!box) return;
    if (!state.roster) { box.innerHTML = ''; return; }
    var hs = state.roster.headers;
    // 紧凑 2 列网格：标签在上、下拉在下，不再用表格和「说明」列
    var h = '<div class="sec-h">花名册字段映射' +
      tip('六个字段分别对应花名册里的哪一列，工具自动识别；猜错用下拉改。各字段作用见用户手册。') +
      '</div><div class="rmap-grid">';
    A.ROSTER_FIELDS.forEach(function (f) {
      var cur = state.cfg.rosterMap[f.key] || '';
      h += '<label class="rmap-item"><span>' + esc(f.label) + '</span>' +
        '<select data-rmap="' + f.key + '"><option value="">（自动识别）</option>' +
        hs.map(function (x) { return '<option value="' + esc(x) + '"' + (x === cur ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') +
        '</select></label>';
    });
    h += '</div><div class="rmap-foot">已识别 <b>' + state.roster.rows.length + '</b> 名员工</div>';
    box.innerHTML = h;
    $$('[data-rmap]', box).forEach(function (sel) {
      sel.addEventListener('change', function () {
        state.cfg.rosterMap[sel.dataset.rmap] = sel.value;
        saveCfg();
        reparseRoster();
        renderAll();
      });
    });
  }

  /* ⓘ 说明气泡：标题旁的极简提示，详细规则见用户手册；纯 CSS 悬浮，气泡不吃鼠标事件 */
  function tip(t, alignR) {
    return '<i class="itip' + (alignR ? ' align-r' : '') + '" data-tip="' + esc(t) + '">i</i>';
  }

  /* 岗位复选框 → 写回 cfg.machineShifts 并保存 */
  function syncFromChecks() {
    var box = $('#machinePanel');
    if (!box) return;
    var cbs = $$('[data-post]', box);
    state.cfg.machineShifts = cbs.filter(function (c) { return c.checked; })
      .map(function (c) { return state.postOptions[Number(c.dataset.post)]; });
    saveCfg();
  }

  function bindExtra(sel, key) {
    var inp = $(sel, $('#machinePanel'));
    if (inp) inp.addEventListener('input', function () {
      state.cfg[key] = inp.value;
      saveCfg();
    });
  }

  /* 外包考勤岗位剔除：复选框横排（全选/全不选按钮在标题行）+ 两个独立输入框 */
  function renderMachinePanel() {
    var box = $('#machinePanel');
    if (!box) return;
    var selSet = {};
    (state.cfg.machineShifts || []).forEach(function (p) { selSet[p] = 1; });
    var posts = state.postOptions;
    var h = '<div class="sec-h">外包考勤岗位剔除' +
        tip('勾选的岗位、以及下方两个输入框里的岗位名 / 员工姓名，会从外包考勤中剔除；机师岗 RM 不受影响。含「机师」的岗位会自动勾选。详细规则见用户手册。', true) +
        '<span class="ex-ops">' +
          '<button type="button" class="ex-tog" id="machineAll"' + (posts.length ? '' : ' disabled') + '>全选</button>' +
          '<button type="button" class="ex-tog" id="machineNone"' + (posts.length ? '' : ' disabled') + '>全不选</button>' +
        '</span></div>' +
      '<div class="ex-checks" id="machineChecks">' +
          (posts.length
            ? posts.map(function (p, i) {
                return '<label class="ex-check"><input type="checkbox" data-post="' + i + '"' +
                  (selSet[p] ? ' checked' : '') + '><span title="' + esc(p) + '">' + esc(p) + '</span></label>';
              }).join('') : '') +
      '</div>' +
        '<label class="ex-fld"><span>其他岗位名' + tip('补充清单里没有的岗位名，多个用逗号 / 空格 / 顿号分隔；按岗位整行剔除，详见用户手册。') + '</span>' +
          '<input id="machineExtraPosts" class="ex-input" type="text" placeholder="如：布草主管、环境主管" value="' +
          esc(state.cfg.machineExtraPosts || '') + '"></label>' +
        '<label class="ex-fld"><span>员工姓名' + tip('按姓名剔除指定员工，多个用逗号 / 空格 / 顿号分隔；只影响外包考勤，详见用户手册。') + '</span>' +
          '<input id="machineExtraNames" class="ex-input" type="text" placeholder="如：张三 李四" value="' +
          esc(state.cfg.machineExtraNames || '') + '"></label>' +
      '</div>';
    box.innerHTML = h;
    $$('[data-post]', box).forEach(function (cb) {
      cb.addEventListener('change', syncFromChecks);
    });
    var allBtn = $('#machineAll', box);
    if (allBtn) allBtn.addEventListener('click', function () {
      $$('[data-post]', box).forEach(function (cb) { cb.checked = true; });
      syncFromChecks();
    });
    var noneBtn = $('#machineNone', box);
    if (noneBtn) noneBtn.addEventListener('click', function () {
      $$('[data-post]', box).forEach(function (cb) { cb.checked = false; });
      syncFromChecks();
    });
    bindExtra('#machineExtraPosts', 'machineExtraPosts');
    bindExtra('#machineExtraNames', 'machineExtraNames');
  }

  /* 核算时间：圆角日期区间，默认本月 1 号 ~ 今天；改动后即时重算统计结果 */
  function padDate(n) { return n < 10 ? '0' + n : '' + n; }
  function ensurePeriod() {
    var cfg = state.cfg || (state.cfg = {});
    var d = new Date(), y = d.getFullYear(), m = d.getMonth() + 1;
    if (!cfg.periodStart) cfg.periodStart = y + '-' + padDate(m) + '-01';
    if (!cfg.periodEnd) cfg.periodEnd = y + '-' + padDate(m) + '-' + padDate(d.getDate());
  }

  /* 自定义日期区间选择器：点击整框弹出日历，先点开始日、再点结束日 */
  var dp = { y: 0, m: 0, picking: null, open: false, docBound: false };

  function fmtYmd(y, m, d) { return y + '-' + padDate(m) + '-' + padDate(d); }
  function parseYmd(s) {
    var m = String(s || '').match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    return m ? { y: +m[1], m: +m[2], d: +m[3] } : null;
  }

  var DP_CAL_ICON = '<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3.5" y="5" width="17" height="15.5" rx="3"></rect><path d="M8 3v4M16 3v4M3.5 10h17"></path></svg>';
  var DP_CARET = '<svg width="12" height="12" viewBox="0 0 12 12" fill="none"><path d="M2.5 4.5L6 8l3.5-3.5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  var DP_PREV = '<svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M8.5 3L4.5 7l4 4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  var DP_NEXT = '<svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M5.5 3l4 4-4 4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';

  function dpRange() {
    var s = state.cfg.periodStart, e = state.cfg.periodEnd;
    if (!s || !e || e < s) { var t = s; s = e; e = t; }
    return { s: s, e: e };
  }

  /* 日历主体：周一开头，区间高亮，今天描边 */
  function dpCalHtml() {
    var y = dp.y, m = dp.m;
    var rg = dpRange();
    var curS = dp.picking || rg.s;
    var curE = dp.picking || rg.e;
    var today = parseYmd(fmtYmd(new Date().getFullYear(), new Date().getMonth() + 1, new Date().getDate()));
    var first = new Date(y, m - 1, 1);
    var offset = (first.getDay() + 6) % 7;            // 周一起始
    var days = new Date(y, m, 0).getDate();

    var h = '<div class="dp-head">' +
      '<button type="button" class="dp-nav" data-nav="-1" title="上个月">' + DP_PREV + '</button>' +
      '<div class="dp-title">' + y + '年' + m + '月</div>' +
      '<button type="button" class="dp-nav" data-nav="1" title="下个月">' + DP_NEXT + '</button>' +
      '</div>' +
      '<div class="dp-week"><span>一</span><span>二</span><span>三</span><span>四</span><span>五</span><span>六</span><span>日</span></div>' +
      '<div class="dp-grid">';
    var i;
    for (i = 0; i < offset; i++) h += '<span class="dp-empty"></span>';
    for (i = 1; i <= days; i++) {
      var ds = fmtYmd(y, m, i);
      var cls = 'dp-day';
      if (ds === curS || ds === curE) cls += ' se';
      else if (ds > curS && ds < curE) cls += ' in';
      if (today && ds === fmtYmd(today.y, today.m, today.d)) cls += ' today';
      h += '<button type="button" class="' + cls + '" data-day="' + ds + '">' + i + '</button>';
    }
    h += '</div>' +
      '<div class="dp-foot">' +
      '<button type="button" class="dp-preset" data-preset="this">本月</button>' +
      '<button type="button" class="dp-preset" data-preset="last">上月</button>' +
      '</div>';
    return h;
  }

  function dpPaintField(root) {
    var rg = dpRange();
    var a = root.querySelector('#dpStartTxt'), b = root.querySelector('#dpEndTxt');
    if (a) a.textContent = rg.s || '开始日期';
    if (b) b.textContent = rg.e || '结束日期';
  }

  function dpApply(s, e) {
    if (e < s) { var t = s; s = e; e = t; }
    var cfg = state.cfg;
    if (cfg.periodStart === s && cfg.periodEnd === e) { dpClose(); return; }
    cfg.periodStart = s;
    cfg.periodEnd = e;
    saveCfg();
    dpPickingReset();
    var root = $('#periodPanel .dp');
    if (root) dpPaintField(root);
    dpClose();
    if (state.summary.length && state.sumRes) {
      state.sumRes = computeSummaryResult();
      state.subPages = [0, 0, 0, 0];
      renderResults();
    }
  }

  function dpPickingReset() {
    dp.picking = null;
  }

  function dpOpenPop() {
    var root = $('#periodPanel .dp');
    if (!root) return;
    var p = parseYmd(state.cfg.periodStart) || parseYmd(fmtYmd(new Date().getFullYear(), new Date().getMonth() + 1, 1));
    dp.y = p.y; dp.m = p.m;
    dp.picking = null;
    dp.open = true;
    root.classList.add('open');
    var pop = root.querySelector('.dp-pop');
    if (pop) pop.innerHTML = dpCalHtml();
    if (!dp.docBound) {
      dp.docBound = true;
      document.addEventListener('mousedown', dpDocDown, true);
      document.addEventListener('keydown', dpDocKey, true);
    }
  }

  function dpClose() {
    var root = $('#periodPanel .dp');
    if (root) {
      root.classList.remove('open');
      dpPaintField(root);   // 只选了开始日就关掉：字段恢复成已生效的区间
    }
    dp.open = false;
    dp.picking = null;
  }

  function dpDocDown(e) {
    var root = $('#periodPanel .dp');
    if (!root || !dp.open) return;
    if (!root.contains(e.target)) dpClose();
  }
  function dpDocKey(e) {
    if (e.key === 'Escape' && dp.open) dpClose();
  }

  function renderPeriodPanel() {
    var box = $('#periodPanel');
    if (!box) return;
    ensurePeriod();
    dp.open = false; dp.picking = null;
    var rg = dpRange();
    box.innerHTML = '<div class="sec-h">核算时间</div>' +
      '<div class="dp" id="periodPicker">' +
      '<div class="dp-field" id="periodField" role="button" tabindex="0">' +
      '<span class="dp-cal">' + DP_CAL_ICON + '</span>' +
      '<span class="dp-dates"><span id="dpStartTxt">' + esc(rg.s) + '</span>' +
      '<span class="dp-dash">→</span><span id="dpEndTxt">' + esc(rg.e) + '</span></span>' +
      '<span class="dp-caret">' + DP_CARET + '</span>' +
      '</div>' +
      '<div class="dp-pop" id="periodPop"></div>' +
      '</div>';

    var root = $('#periodPicker', box);
    var field = $('#periodField', box);
    var pop = $('#periodPop', box);

    field.addEventListener('click', function () {
      if (dp.open) dpClose(); else dpOpenPop();
    });
    field.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); field.click(); }
    });

    pop.addEventListener('click', function (e) {
      var t = e.target.closest ? e.target.closest('button') : null;
      if (!t) return;
      if (t.dataset.nav) {
        var ny = dp.y, nm = dp.m + Number(t.dataset.nav);
        if (nm < 1) { nm = 12; ny--; } else if (nm > 12) { nm = 1; ny++; }
        dp.y = ny; dp.m = nm;
        pop.innerHTML = dpCalHtml();
        return;
      }
      if (t.dataset.preset) {
        var now = new Date();
        if (t.dataset.preset === 'this') {
          dpApply(fmtYmd(now.getFullYear(), now.getMonth() + 1, 1),
            fmtYmd(now.getFullYear(), now.getMonth() + 1, now.getDate()));
        } else {
          var ly = now.getFullYear(), lm = now.getMonth();   // 上月（getMonth 为 0 基）
          if (lm < 1) { lm = 12; ly--; }
          dpApply(fmtYmd(ly, lm, 1), fmtYmd(ly, lm, new Date(ly, lm, 0).getDate()));
        }
        return;
      }
      if (t.dataset.day) {
        var d = t.dataset.day;
        if (!dp.picking) {
          dp.picking = d;
          pop.innerHTML = dpCalHtml();
          // 只选了开始日：字段上即时预览
          var a = root.querySelector('#dpStartTxt'), b = root.querySelector('#dpEndTxt');
          if (a) a.textContent = d;
          if (b) b.textContent = d;
        } else {
          var s = dp.picking, en = d;
          if (en < s) { var tmp = s; s = en; en = tmp; }
          dpApply(s, en);
        }
      }
    });
  }

  function renderPeriod() {
    var box = $('#attPeriod');
    if (!box) return;
    var cities = {}, multiAny = false;
    ['shr', 'rm'].forEach(function (zone) {
      state[zone].forEach(function (f) {
        if (!f.parsed || f.parsed.error) return;
        // 蝶城优先取源表蝶城列/花名册匹配，而不是文件名
        var inf;
        try { inf = A.inferFileCityFor(f.parsed, state.roster ? state.roster.rows : []); }
        catch (e) { inf = { city: f.parsed.city, multi: false }; }
        if (inf.multi) multiAny = true;
        cities[inf.city] = (cities[inf.city] || 0) + 1;
      });
    });
    var keys = Object.keys(cities);
    if (!keys.length) { box.innerHTML = '<span class="sub">上传考勤文件后自动按蝶城分组处理</span>'; return; }
    box.innerHTML = '<span class="sub">将生成 ' + keys.length + ' 个蝶城结果：' +
      keys.map(function (k) { return esc(k) + '（' + cities[k] + ' 个文件）'; }).join('、') +
      (multiAny ? '；含多蝶城的文件会按每条记录的蝶城自动拆分归组' : '') + '</span>';
  }

  /* ================= 考勤统计结果处理 =================
   * 数据源：第 4 个上传框（考勤统计结果）
   * 产出：一个 Excel，三张表 —— 统计明细（保留原有列，去掉中心城市/所属城市）
   *       / 问题汇总（工时异常） / 在职未出勤（可按工号姓名剔除、按岗位剔除） */

  var SUM_DROP = ['中心城市', '所属城市'];

  function snum(v) { var n = Number(v); return isFinite(n) ? n : 0; }
  function sround(n) { return Math.round(snum(n) * 100) / 100; }
  function sday(d) {
    if (!d) return '';
    if (typeof d === 'string') return d.slice(0, 10);
    try { return d.getFullYear() + '-' + (d.getMonth() < 9 ? '0' : '') + (d.getMonth() + 1) + '-' + (d.getDate() < 10 ? '0' : '') + d.getDate(); }
    catch (e) { return ''; }
  }

  /* 按列名找下标：先精确、再包含 */
  function hIdx(headers, names) {
    var i, j, h;
    for (i = 0; i < headers.length; i++) {
      h = String(headers[i] == null ? '' : headers[i]).replace(/\s/g, '');
      for (j = 0; j < names.length; j++) if (h === String(names[j]).replace(/\s/g, '')) return i;
    }
    for (i = 0; i < headers.length; i++) {
      h = String(headers[i] == null ? '' : headers[i]).replace(/\s/g, '');
      for (j = 0; j < names.length; j++) if (h && h.indexOf(String(names[j]).replace(/\s/g, '')) >= 0) return i;
    }
    return -1;
  }

  var SUM_ID_NAMES = ['SHRid', 'SHRID', '工号', '员工编码', '员工编号', '人员编码', '员工工号'];

  function sumNumKey(label) {
    var t = String(label || '').replace(/\s/g, '');
    if (t === '计薪天数' || t === '应出勤天数') return 0;
    if (t.indexOf('应服务工时') >= 0) return 1;
    if (t.indexOf('实际服务工时') >= 0 || t === '实际工时') return 2;
    return -1;
  }

  /* 解析考勤统计结果：保留原始表头与原始行，导出时才能"原有列全保留" */
  function parseSummaryFile(wb, fname) {
    var best = null;
    (wb.SheetNames || []).forEach(function (sn) {
      var aoa;
      try { aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: false, defval: '', blankrows: false }); }
      catch (e) { return; }
      var limit = Math.min(aoa.length, 12);
      for (var i = 0; i < limit; i++) {
        var row = (aoa[i] || []).map(function (x) { return String(x == null ? '' : x).trim(); });
        var nonEmpty = row.filter(Boolean).length;
        if (nonEmpty < 3) continue;
        if (hIdx(row, SUM_ID_NAMES) < 0) continue;
        if (hIdx(row, ['计薪天数', '应出勤天数']) < 0) continue;
        if (!best || nonEmpty > best.n) best = { aoa: aoa, hIdx: i, headers: row, n: nonEmpty, sheet: sn };
      }
    });
    if (!best) return { error: '没找到表头（需要「SHRid / 工号」和「计薪天数」列）', headers: [], rows: [], sheet: '' };
    var rows = [];
    for (var r = best.hIdx + 1; r < best.aoa.length; r++) {
      var row2 = best.aoa[r] || [];
      var has = false;
      for (var c = 0; c < row2.length; c++) {
        if (String(row2[c] == null ? '' : row2[c]).trim() !== '') { has = true; break; }
      }
      if (has) rows.push(row2);
    }
    return { sheet: best.sheet, headers: best.headers, rows: rows, fileName: fname };
  }

  /* 花名册里的 工号 → 职位名称（在职未出勤表要显示岗位，用于"按岗位剔除"） */
  function rosterPosMap() {
    if (!state.roster || !state.roster.wb) return {};
    if (state._posMapFor === state.roster.wb) return state._posMap;
    var out = {};
    var wb = state.roster.wb;
    (wb.SheetNames || []).slice(0, 1).forEach(function (sn) {
      var aoa;
      try { aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: false, defval: '', blankrows: false }); }
      catch (e) { return; }
      var hi = -1, ic = -1, ip = -1;
      for (var i = 0; i < Math.min(aoa.length, 8); i++) {
        var row = (aoa[i] || []).map(function (x) { return String(x == null ? '' : x).trim(); });
        var c1 = hIdx(row, ['员工编码', '工号', '员工编号', '人员编码']);
        var p1 = hIdx(row, ['最新职位名称', '职位名称', '岗位名称', '岗位']);
        if (c1 >= 0 && p1 >= 0) { hi = i; ic = c1; ip = p1; break; }
      }
      if (hi < 0) return;
      for (var r = hi + 1; r < aoa.length; r++) {
        var rr = aoa[r] || [];
        var code = String(rr[ic] == null ? '' : rr[ic]).trim().toUpperCase();
        if (!code) continue;
        out[code] = String(rr[ip] == null ? '' : rr[ip]).trim();
      }
    });
    state._posMapFor = state.roster.wb;
    state._posMap = out;
    return out;
  }

  function computeSummaryResult() {
    if (!state.summary.length) return null;
    var headers = null;
    state.summary.forEach(function (f) { if (!headers && f.parsed && !f.parsed.error) headers = f.parsed.headers; });
    if (!headers) return null;

    /* 保留列：原有全部列，去掉中心城市 / 所属城市 */
    var kept = [], keptNum = [];
    headers.forEach(function (h) {
      var t = String(h == null ? '' : h).trim();
      if (!t) return;
      if (SUM_DROP.indexOf(t) >= 0) return;
      kept.push(t); keptNum.push(sumNumKey(t));
    });
    if (!kept.length) return null;

    /* 按工号合并：数字列求和，其余列取第一个非空值 */
    var byId = {}, order = [];
    state.summary.forEach(function (f) {
      var p = f.parsed;
      if (!p || p.error || !p.rows) return;
      var idCol = hIdx(p.headers, SUM_ID_NAMES);
      if (idCol < 0) return;
      var idxMap = kept.map(function (label) { return hIdx(p.headers, [label]); });
      p.rows.forEach(function (row) {
        var id = String(row[idCol] == null ? '' : row[idCol]).trim().toUpperCase();
        if (!id) return;
        var o = byId[id];
        if (!o) {
          o = byId[id] = { cells: kept.map(function (_, k) { return keptNum[k] >= 0 ? 0 : ''; }) };
          order.push(id);
        }
        for (var k = 0; k < kept.length; k++) {
          var idx = idxMap[k];
          var raw = idx >= 0 ? row[idx] : '';
          if (keptNum[k] >= 0) o.cells[k] += snum(raw);
          else if (o.cells[k] === '' && raw != null && String(raw).trim() !== '') o.cells[k] = String(raw).trim();
        }
      });
    });
    var mergedRows = order.map(function (id) {
      var cells = byId[id].cells.slice();
      for (var k = 0; k < cells.length; k++) if (keptNum[k] >= 0) cells[k] = sround(cells[k]);
      return cells;
    });

    var K = {
      id: hIdx(kept, SUM_ID_NAMES),
      name: hIdx(kept, ['姓名', '员工姓名']),
      city: hIdx(kept, ['蝶城']),
      project: hIdx(kept, ['战图项目名称', '项目']),
      month: hIdx(kept, ['月份', '考勤月份']),
      pay: hIdx(kept, ['计薪天数', '应出勤天数']),
      should: hIdx(kept, ['应服务工时']),
      actual: hIdx(kept, ['实际服务工时', '实际工时'])
    };
    function pick(row, i) { return i >= 0 ? row[i] : ''; }

    /* 标准工时固定 8 小时/天、容差 2 小时（界面不再暴露配置输入） */
    var std = 8, tol = 2;

    /* 问题汇总：只看工时异常（计薪 0 有工时 / 工时与天数对不上） */
    var faults = [];
    mergedRows.forEach(function (row) {
      var pay = snum(pick(row, K.pay)), actual = snum(pick(row, K.actual)), should = snum(pick(row, K.should));
      var base = {
        id: String(pick(row, K.id) || ''), name: String(pick(row, K.name) || ''),
        city: String(pick(row, K.city) || ''), project: String(pick(row, K.project) || ''),
        month: String(pick(row, K.month) || ''), pay: pay, should: should, actual: actual
      };
      if (pay === 0 && actual > 0) {
        faults.push({ type: '计薪天数为0但有工时', desc: '计薪天数 0，实际服务工时 ' + sround(actual) + ' 小时', o: base });
      } else if (pay > 0) {
        var per = sround(actual / pay);
        if (Math.abs(per - std) > tol + 1e-9) {
          faults.push({ type: '工时与天数对不上', desc: '计薪 ' + sround(pay) + ' 天、实际 ' + sround(actual) + ' 小时，折合 ' + per + ' 小时/天（标准 ' + std + '，容差 ' + tol + '）', o: base });
        }
      }
    });

    /* 在职未出勤：与数据汇总同口径 —— 同蝶城 + 核算时间在职，且统计结果里没有这个工号 */
    ensurePeriod();
    var pStart = state.cfg.periodStart || '', pEnd = state.cfg.periodEnd || '';
    var monthLabel = pStart.slice(0, 7);
    var citySet = {}, cityKeys = [];
    mergedRows.forEach(function (row) {
      var c = String(pick(row, K.city) || '').trim();
      if (c && !citySet[c]) { citySet[c] = 1; cityKeys.push(c); }
    });
    function cityHit(a, b) {
      var x = String(a || '').replace(/\s/g, '').toLowerCase();
      var y = String(b || '').replace(/\s/g, '').toLowerCase();
      return !!x && !!y && (x.indexOf(y) >= 0 || y.indexOf(x) >= 0);
    }

    var noRec = [];
    if (state.roster && state.roster.rows && state.roster.rows.length) {
      var posMap = rosterPosMap();
      var ids = {};
      mergedRows.forEach(function (row) { var id = String(pick(row, K.id) || '').toUpperCase(); if (id) ids[id] = 1; });
      state.roster.rows.forEach(function (e) {
        var code = String(e.code || '').trim().toUpperCase();
        if (!code || ids[code]) return;
        if (cityKeys.length) {
          var hit = false;
          for (var ci = 0; ci < cityKeys.length; ci++) {
            if (cityHit(e.city, cityKeys[ci])) { hit = true; break; }
          }
          if (!hit) return;                                   // 只比统计结果里出现的蝶城
        }
        var join = sday(e.hire), leave = sday(e.leave);
        if (pEnd && join && join > pEnd) return;              // 核算期结束后入职
        if (pStart && leave && leave < pStart) return;        // 核算期开始前离职
        noRec.push({ id: code, name: e.name || '', city: e.city || '', project: e.project || '',
          pos: posMap[code] || '', join: join, leave: leave, month: monthLabel });
      });
      noRec.sort(function (a, b) { return (a.pos || '').localeCompare(b.pos || '', 'zh') || a.id.localeCompare(b.id); });
    }

    return { kept: kept, mergedRows: mergedRows, faults: faults, noRec: noRec, monthLabel: monthLabel,
      rosterName: state.roster ? state.roster.name : '' };
  }

  function sumExclList() {
    return String(state.sumExcl || '').split(/[,，、;；\s]+/).map(function (x) { return x.trim().toUpperCase(); }).filter(Boolean);
  }
  function sumNoRecFiltered() {
    var r = state.sumRes;
    if (!r) return [];
    var keys = sumExclList();
    var posts = state.sumExclPosts || {};
    return r.noRec.filter(function (x) {
      if (x.pos && posts[x.pos]) return false;
      if (keys.length) {
        var id = String(x.id || '').toUpperCase(), nm = String(x.name || '').toUpperCase();
        for (var i = 0; i < keys.length; i++) if (keys[i] === id || (nm && keys[i] === nm)) return false;
      }
      return true;
    });
  }

  /* ---------- 结果区通用分页：三个标签页 + 在职未出勤卡 ---------- */
  var SUM_PAGE_SIZE = 20;
  var subDefs = [];   // [{label, unit, headers, rows, wrapLast, empty}]

  function sumPageClamp(total, page) {
    var pages = Math.max(1, Math.ceil(total / SUM_PAGE_SIZE));
    page = Number(page) || 0;
    if (page < 0) page = 0;
    if (page > pages - 1) page = pages - 1;
    return page;
  }

  function pagerHtml(total, page, attr, idx) {
    var pages = Math.max(1, Math.ceil(total / SUM_PAGE_SIZE));
    page = sumPageClamp(total, page);
    var h = '', i;
    var from = Math.max(0, page - 4), to = Math.min(pages - 1, page + 4);
    function btn(p, text, cls) {
      return '<button type="button" class="pg-btn' + (cls || '') + '" ' + attr + '="' + p + '">' + (text == null ? p + 1 : text) + '</button>';
    }
    if (from > 0) {
      h += btn(0, 1);
      if (from > 1) h += '<span class="pg-gap">…</span>';
    }
    for (i = from; i <= to; i++) h += btn(i, i + 1, i === page ? ' on' : '');
    if (to < pages - 1) {
      if (to < pages - 2) h += '<span class="pg-gap">…</span>';
      h += btn(pages - 1, pages);
    }
    return '<div class="sum-pager">' +
      '<span class="pg-info">共 ' + total + ' 条 · 第 ' + (page + 1) + '/' + pages + ' 页</span>' +
      '<div class="pg-btns">' +
      '<button type="button" class="pg-btn pg-nav" ' + attr + '="' + (page - 1) + '"' + (page <= 0 ? ' disabled' : '') + '>上一页</button>' +
      h +
      '<button type="button" class="pg-btn pg-nav" ' + attr + '="' + (page + 1) + '"' + (page >= pages - 1 ? ' disabled' : '') + '>下一页</button>' +
      '</div></div>';
  }

  /* 标签页表格：def={headers,rows,wrapLast,empty}，行是数组 */
  function subTableHtml(idx) {
    var def = subDefs[idx];
    if (!def) return '';
    if (!def.rows.length) return '<div class="att-empty">' + esc(def.empty || '没有数据') + '</div>';
    var page = sumPageClamp(def.rows.length, state.subPages[idx]);
    state.subPages[idx] = page;
    var rows = def.rows.slice(page * SUM_PAGE_SIZE, page * SUM_PAGE_SIZE + SUM_PAGE_SIZE);
    var h = '<div class="sum-tbl-wrap"><table class="att-table auto"><thead><tr>' +
      def.headers.map(function (x, i) {
        return '<th' + (def.wrapLast && i === def.headers.length - 1 ? ' class="wrap-col"' : '') + '>' + esc(x) + '</th>';
      }).join('') + '</tr></thead><tbody>';
    rows.forEach(function (r) {
      h += '<tr>' + r.map(function (v, i) {
        var t = v == null || v === '' ? '—' : v;
        return '<td' + (def.wrapLast && i === r.length - 1 ? ' class="wrap-col"' : '') + '>' + esc(t) + '</td>';
      }).join('') + '</tr>';
    });
    return h + '</tbody></table></div>' + pagerHtml(def.rows.length, page, 'data-sub-page', idx);
  }

  function paintSub(idx) {
    var wrap = $('#subWrap' + idx);
    if (!wrap || !subDefs[idx]) return;
    wrap.innerHTML = subTableHtml(idx);
    $$('[data-sub-page]', wrap).forEach(function (b) {
      b.addEventListener('click', function () {
        state.subPages[idx] = Number(b.dataset.subPage);
        paintSub(idx);
      });
    });
  }

  function buildSubDefs(noAttAll, projAll) {
    var faults = state.sumRes ? state.sumRes.faults.map(function (f) {
      return [f.o.id, f.o.name, f.o.city, f.o.project, f.o.month, f.type, f.desc];
    }) : [];
    subDefs = [
      { label: '在职无出勤人员明细', unit: '人', headers: ['蝶城', '姓名', '员工编码', '项目', '入职日期', '离职日期'],
        rows: noAttAll || [], empty: '无在职无出勤人员' },
      { label: '打卡项目与系统不一致', unit: '条', headers: ['员工编码', '蝶城', '打卡项目', '员工姓名', '系统项目', '岗位', '不一致时间段', '不一致天数'],
        rows: projAll || [], empty: '无打卡项目与系统不一致人员' },
      { label: '工时差异明细', unit: '条', headers: ['工号', '姓名', '蝶城', '项目', '月份', '异常类型', '说明'],
        rows: faults, wrapLast: true, empty: '没有工时异常' },
      { label: '统计结果在职未出勤明细', unit: '人',
        headers: ['工号', '姓名', '职位名称', '蝶城', '项目', '月份', '入职日期', '离职日期'],
        rows: sumNoRecRows(), empty: '没有在职未出勤人员' }
    ];
  }

  function sumNoRecRows() {
    return sumNoRecFiltered().map(function (x) {
      return [x.id, x.name, x.pos, x.city, x.project, x.month, x.join, x.leave];
    });
  }

  /* 第 4 个标签页的剔除工具：只影响导出的 Excel */
  function sumNoAttToolsHtml() {
    var r = state.sumRes;
    if (!r) return '';
    var posts = {};
    r.noRec.forEach(function (x) { if (x.pos) posts[x.pos] = (posts[x.pos] || 0) + 1; });
    var postList = Object.keys(posts).sort(function (a, b) { return posts[b] - posts[a]; });
    return '<div class="sum-tools">' +
      '<span class="sum-tools-h">剔除</span>' +
      '<input type="text" id="sumExclInput" class="sum-excl" placeholder="工号或姓名，多个用逗号分隔" value="' + esc(state.sumExcl) + '">' +
      (postList.length ? '<span class="sum-tools-h">岗位</span>' +
        postList.map(function (p) {
          return '<button type="button" class="sum-chip' + (state.sumExclPosts[p] ? ' on' : '') + '" data-post="' + esc(p) + '">' + esc(p) + '</button>';
        }).join('') : '') +
      '</div>';
  }

  function subTabsHtml(showAttTabs) {
    var tabs = [];
    if (showAttTabs) tabs = tabs.concat([0, 1]);
    if (state.sumRes) tabs.push(2, 3);
    var h = '<div class="sub-head"><div class="subtabs">';
    tabs.forEach(function (i, k) {
      h += '<button type="button" class="subtab' + (k === 0 ? ' on' : '') + '" data-subtab="' + i + '">' +
        subDefs[i].label + '<span class="n">' + subDefs[i].rows.length + ' ' + subDefs[i].unit + '</span></button>';
    });
    h += '</div>' + ((subDefs[0].rows.length || subDefs[1].rows.length)
      ? '<button class="btn btn-line" id="btnNoAtt">下载明细.xlsx</button>' : '') + '</div>';
    tabs.forEach(function (i, k) {
      h += '<div class="subpane" data-subpane="' + i + '"' + (k ? ' style="display:none"' : '') + '>' +
        (i === 3 ? sumNoAttToolsHtml() : '') + '<div id="subWrap' + i + '"></div></div>';
    });
    return h;
  }

  function bindSubArea(box) {
    $$('[data-subtab]', box).forEach(function (t) {
      t.addEventListener('click', function () {
        var idx = t.dataset.subtab;
        $$('[data-subtab]', box).forEach(function (x) { x.classList.toggle('on', x === t); });
        $$('.subpane', box).forEach(function (p) { p.style.display = p.dataset.subpane === idx ? '' : 'none'; });
      });
    });
    subDefs.forEach(function (_, i) { paintSub(i); });
    var ex = $('#sumExclInput', box);
    if (ex) ex.addEventListener('input', function () { state.sumExcl = ex.value; refreshSumNoAtt(); });
    $$('.sum-chip', box).forEach(function (c) {
      c.addEventListener('click', function () {
        var p = c.dataset.post;
        if (state.sumExclPosts[p]) delete state.sumExclPosts[p]; else state.sumExclPosts[p] = 1;
        c.classList.toggle('on', !!state.sumExclPosts[p]);
        refreshSumNoAtt();
      });
    });
  }

  /* 考勤统计结果卡：与外包/RM/数据汇总并排的第 4 张卡 */
  function sumCardHtml() {
    var r = state.sumRes;
    if (!r) return '';
    var noAtt = sumNoRecFiltered();
    return '<div class="module-card" id="sumStatCard">' +
      '<div class="mc-head"><span class="mc-title">考勤统计结果</span>' +
      '<button class="btn" id="btnSumStatDl">下载考勤统计结果.xlsx</button></div>' +
      '<div class="mc-stats">' +
      '<div class="mc-stat"><b>' + r.mergedRows.length + '</b><span>合并人数</span></div>' +
      '<div class="mc-stat"><b>' + r.faults.length + '</b><span>问题汇总</span></div>' +
      '<div class="mc-stat"><b id="sumNoAttCount">' + noAtt.length + '</b><span>在职未出勤</span></div>' +
      '<div class="mc-stat"><b>1</b><span>已生成文件数</span></div>' +
      '</div></div>';
  }

  /* 剔除条件变化后：重绘第 4 个标签页 + 同步卡片上的数字 */
  function refreshSumNoAtt() {
    if (!state.sumRes || !subDefs[3]) return;
    state.subPages[3] = 0;
    subDefs[3].rows = sumNoRecRows();
    paintSub(3);
    var n = subDefs[3].rows.length;
    var c = $('#sumNoAttCount'); if (c) c.textContent = n;
    var t = $('[data-subtab="3"] .n'); if (t) t.textContent = n + ' 人';
  }

  function bindSumBlock(box) {
    var dl = $('#btnSumStatDl', box);
    if (dl) dl.addEventListener('click', function () {
      if (!state.sumRes) { toast('请先点「开始生成」', 'warn'); return; }
      // 按当前剔除条件重新生成，保证下载的文件和页面看到的一致
      var r2 = state.sumRes, noAtt = sumNoRecFiltered();
      dl.disabled = true; dl.textContent = '导出中…';
      W.build({ zipImpl: Z, sheets: buildSummarySheets(r2, noAtt) }).then(function (bytes) {
        var blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        state.sumBlob = blob;
        downloadBlob(blob, state.sumFileName || '考勤统计结果.xlsx');
        toast('已导出：合并 ' + r2.mergedRows.length + ' 人，问题 ' + r2.faults.length + ' 条，在职未出勤 ' + noAtt.length + ' 人', 'ok');
      }).catch(function (e) { toast('导出失败：' + e.message, 'warn'); })
        .then(function () { dl.disabled = false; dl.textContent = '下载考勤统计结果.xlsx'; });
    });
  }

  /* 一个 Excel 三张表：统计明细（原有列）/ 问题汇总 / 在职未出勤 */
  function buildSummarySheets(r, noAtt) {
    var sheets = [];
    var numCol = r.kept.map(sumNumKey);
    sheets.push({
      name: '考勤统计结果明细',
      header: r.kept.slice(),
      rows: r.mergedRows.map(function (cells) {
        return cells.map(function (v, k) { return numCol[k] >= 0 ? (v === '' ? 0 : snum(v)) : v; });
      }),
      cols: r.kept.map(function (label) {
        var t = String(label);
        if (/姓名|工号|月份|计薪天数|工时|天数/.test(t)) return 12;
        if (/项目|组织|供应商/.test(t)) return 22;
        return 16;
      }),
      headerStyle: 7, dataStyle: 2, freeze: { x: 0, y: 1 }, autoFilter: true, rowHeight: 24
    });
    sheets.push({
      name: '问题汇总',
      header: ['工号', '姓名', '蝶城', '项目', '月份', '异常类型', '说明', '计薪天数', '应服务工时', '实际服务工时'],
      rows: r.faults.length ? r.faults.map(function (f) {
        return [f.o.id, f.o.name, f.o.city, f.o.project, f.o.month, f.type, f.desc, f.o.pay, f.o.should, f.o.actual];
      }) : [['', '', '', '', '', '', '未发现工时异常', '', '', '']],
      cols: [16, 12, 16, 22, 12, 20, 52, 12, 14, 14],
      headerStyle: 7, dataStyle: 2, freeze: { x: 0, y: 1 }, autoFilter: true, rowHeight: 24
    });
    sheets.push({
      name: '在职未出勤',
      header: ['工号', '姓名', '职位名称', '蝶城', '项目', '月份', '入职日期', '离职日期'],
      rows: noAtt.length ? noAtt.map(function (x) {
        return [x.id, x.name, x.pos, x.city, x.project, x.month, x.join, x.leave];
      }) : [['', '', '', '', '', '', '', '没有在职未出勤人员']],
      cols: [16, 12, 18, 16, 22, 12, 14, 14],
      headerStyle: 7, dataStyle: 2, freeze: { x: 0, y: 1 }, autoFilter: true, rowHeight: 24
    });
    return sheets;
  }

  /* ---------------- 生成 ---------------- */

  function run() {
    var hasAtt = state.shr.length || state.rm.length;
    if (!hasAtt && !state.summary.length) {
      toast('请先上传考勤文件或考勤统计结果', 'warn');
      return;
    }
    if (hasAtt) {
      if (!state.roster) { toast('请先上传人员花名册（补项目、算在职无出勤都依赖它）', 'warn'); return; }
      if (!state.roster.rows.length) { toast('花名册未识别到员工行，请检查字段映射', 'warn'); return; }
    } else if (state.summary.some(function (f) { return f.parsed && f.parsed.error; })) {
      toast('考勤统计结果解析失败，请检查表头', 'warn');
      return;
    }

    var btn = $('#btnAttRun');
    btn.disabled = true;
    btn.textContent = '生成中…';

    setTimeout(function () {
      doRun().catch(function (e) {
        toast('生成失败：' + e.message, 'warn');
        console.error(e);
      }).then(function () {
        btn.disabled = false;
        btn.textContent = '开始生成';
      });
    }, 30);
  }

  // 让出主线程一次：浏览器有机会重绘进度文字，避免大文件处理时弹「页面无响应」
  function yieldUI() { return new Promise(function (res) { setTimeout(res, 0); }); }

  function doRun() {
    var btn = $('#btnAttRun');
    var files2 = [];
    var chain = Promise.resolve();

    if (state.shr.length || state.rm.length) {
      chain = chain.then(function () { return buildAttendanceFiles(btn); })
        .then(function (arr) { files2 = files2.concat(arr); });
    } else {
      state.results = null;
    }

    if (state.summary.length) {
      chain = chain.then(function () { return buildSumFile(btn); })
        .then(function (f) { if (f) files2.push(f); });
    }

    return chain.then(function () {
      var base = state.results || { cities: [], summary: { statRows: [], detailRows: [], noAttendance: [] }, problems: [] };
      base.files = (base.files || []).filter(function (f) { return f.kind !== 'sumstat'; }).concat(
        files2.filter(function (f) { return f.kind === 'sumstat'; }));
      // 考勤模块生成了新结果时以新结果为准；只跑统计结果时保留统计卡
      if (!(state.shr.length || state.rm.length)) {
        base = { files: files2, cities: [], summary: { statRows: [], detailRows: [], noAttendance: [] }, problems: [] };
      }
      state.results = base;
      renderResults();
      var n = base.files.length;
      toast('生成完成：' + n + ' 个文件', 'ok');
      return base.files;
    });
  }

  /* 考勤差异（原有逻辑）：返回文件数组，并写入 state.results 的统计部分 */
  function buildAttendanceFiles(btn) {
    var files = [];
    state.shr.forEach(function (f) { files.push({ type: 'shr', parsed: f.parsed }); });
    state.rm.forEach(function (f) { files.push({ type: 'rm', parsed: f.parsed }); });

    var res = A.processAll(files, state.roster.rows, state.cfg);
    var specs = [];
    res.cities.forEach(function (c) {
      A.cityFileSpecs(c).forEach(function (f) {
        specs.push({ name: f.name, city: c.city, kind: 'city', sheets: f.sheets });
      });
    });
    var months = res.cities.map(function (c) { return c.monthLabel; }).filter(function (x) { return x; });
    var monthLabel = months.length ? months.sort()[0] : '';
    specs.push({ name: '【考勤差异】' + monthLabel + '差异数据汇总.xlsx', city: '', kind: 'summary', sheets: A.summarySpecs(res.summary, res.cities) });

    // 逐个生成：每个文件之间让出主线程，按钮显示进度
    return specs.reduce(function (chain2, sp, i) {
      return chain2.then(function (arr) {
        btn.textContent = '生成中 ' + (i + 1) + '/' + specs.length;
        return yieldUI().then(function () {
          return W.build({
            zipImpl: Z, sheets: sp.sheets,
            onProgress: function (done, total) {
              btn.textContent = '生成中 ' + (i + 1) + '/' + specs.length + ' (' + done + '/' + total + ')';
            }
          }).then(function (bytes) { arr.push(bytes); return arr; });
        });
      });
    }, Promise.resolve([])).then(function (arr) {
      var out = arr.map(function (bytes, i) {
        return {
          name: specs[i].name, kind: specs[i].kind, city: specs[i].city,
          blob: new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
        };
      });
      state.results = { files: out, cities: res.cities, summary: res.summary, problems: res.problems };
      return out;
    });
  }

  /* 考勤统计结果：一个 Excel 三张表 */
  function buildSumFile(btn) {
    var r = computeSummaryResult();
    if (!r) { toast('考勤统计结果里没有识别到有效记录', 'warn'); return Promise.resolve(null); }
    state.sumRes = r;
    state.subPages = [0, 0, 0, 0];
    var noAtt = sumNoRecFiltered();
    btn.textContent = '生成中 统计结果';
    return yieldUI().then(function () {
      return W.build({ zipImpl: Z, sheets: buildSummarySheets(r, noAtt) });
    }).then(function (bytes) {
      var now = new Date();
      var stamp = '' + now.getFullYear() + (now.getMonth() < 9 ? '0' : '') + (now.getMonth() + 1) +
        (now.getDate() < 10 ? '0' : '') + now.getDate() + (now.getHours() < 10 ? '0' : '') + now.getHours() + (now.getMinutes() < 10 ? '0' : '') + now.getMinutes();
      state.sumBlob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      state.sumFileName = '考勤统计结果-' + stamp + '.xlsx';
      return { name: state.sumFileName, kind: 'sumstat', city: '', blob: state.sumBlob };
    });
  }

  /* ---------------- 结果渲染 ---------------- */

  function renderResults() {
    var box = $('#attResults');
    if (!state.results) { box.innerHTML = ''; return; }
    var r = state.results;
    var h = '';

    /* 三个模块的文件分组 */
    var outFiles = [], rmFiles = [], sumFiles = [];
    r.files.forEach(function (f, i) {
      var item = { f: f, i: i };
      if (f.kind === 'sumstat') return;            // 考勤统计结果单独一块，不混进考勤差异分组
      if (f.kind === 'summary') sumFiles.push(item);
      else if (f.name.indexOf('机师岗') >= 0) rmFiles.push(item);
      else outFiles.push(item);
    });

    /* 只跑了「考勤统计结果」、没传 SHR/RM 时，仍用同样的卡片 + 分页标签页布局 */
    if (!outFiles.length && !rmFiles.length && !sumFiles.length) {
      buildSubDefs([], []);
      box.innerHTML = '<div class="module-cards sum-card-row">' + sumCardHtml() + '</div>' +
        subTabsHtml(false);
      bindSumBlock(box);
      bindSubArea(box);
      return;
    }

    /* 各组差异数：外包=shr差异、机师岗=rm差异 */
    var outDiff = 0, rmDiff = 0, outStat = 0, rmStat = 0, outDed = 0, rmDed = 0;
    r.cities.forEach(function (c) {
      // 用 姓名|日期 集合区分差异行属于外包还是机师岗（避免逐行 O(n²) 扫描）
      var shrKey = {}, rmKey = {};
      (c.shrRows || []).forEach(function (s) { shrKey[s[0] + '|' + s[3]] = 1; });
      (c.rmRows || []).forEach(function (s) { rmKey[s[1] + '|' + s[3]] = 1; });
      (c.diffRows || []).forEach(function (x) {
        var k = x[0] + '|' + x[3];
        if (shrKey[k]) outDiff++;
        else if (rmKey[k]) rmDiff++;
      });
      outStat += c.statRows.length;
      rmStat += (c.statRowsRm || []).length;
      outDed += roundDed(c.statRows);
      rmDed += roundDed(c.statRowsRm || []);
    });
    outDed = Math.round(outDed * 100) / 100;
    rmDed = Math.round(rmDed * 100) / 100;

    function fileListTip(items) {
      if (!items.length) return '';
      return '<div class="filelist-tip">' + items.map(function (x) {
        return '<div>' + esc(x.f.name) + '</div>';
      }).join('') + '</div>';
    }
    /* 一张模块大卡：标题 + 下载按钮 + 数字统计区。
       文件清单挂在「数字统计区」悬浮，不在标题下再显示「N 个文件」小字；
       气泡本身不接收鼠标事件，避免盖住鼠标引起 显示/隐藏 来回闪烁。 */
    function bigCard(title, items, stats, btnLabel, dlAttr, showList) {
      var tip = showList ? fileListTip(items) : '';
      h += '<div class="module-card"><div class="mc-head">' +
        '<span class="mc-title">' + title + '</span>' +
        '<button class="btn" ' + dlAttr + '>' + btnLabel + '</button></div>' +
        '<div class="mc-stats' + (tip ? ' filelist-host' : '') + '">' + stats.map(function (s) {
          return '<div class="mc-stat"><b' + (tip && s[2] ? ' class="mc-file-num"' : '') + '>' + s[0] +
            '</b><span>' + s[1] + '</span></div>';
        }).join('') + tip + '</div></div>';
    }
    h += '<div class="module-cards' + (state.sumRes ? ' four' : '') + '">';
    bigCard('外包考勤结果', outFiles,
      [['' + outDiff, '考勤差异数'], ['' + outFiles.length, '已生成文件数', true]],
      '下载外包考勤', 'data-att-group="out"', true);
    bigCard('机师岗RM考勤结果', rmFiles,
      [['' + rmDiff, '考勤差异数'], ['' + rmFiles.length, '已生成文件数', true]],
      '下载机师岗RM考勤', 'data-att-group="rm"', true);
    if (state.sumRes) h += sumCardHtml();
    var sumStat = r.summary || { statRows: [], detailRows: [], noAttendance: [] };
    // 数据汇总固定只有 1 个文件，不再显示文件数，也不挂文件清单
    bigCard('数据汇总', sumFiles,
      [['' + sumStat.statRows.length, '统计行数'], ['' + sumStat.detailRows.length, '迟到早退明细'],
       ['' + (sumStat.statRows.length + sumStat.detailRows.length + sumStat.noAttendance.length), '人员合计'],
       ['' + A.statDed(sumStat.statRows), '扣款合计（元）'], ['' + sumStat.noAttendance.length, '在职无出勤']],
      '下载汇总结果', 'data-att-group="sum"', false);
    h += '</div>';

    /* 在职无出勤 + 打卡项目与系统不一致：网页标签页切换，下载合并成一个文件按标题分 sheet */
    var T = { rows: 0, diff: 0, stat: 0, ded: 0, noAtt: 0 };
    r.cities.forEach(function (c) {
      T.rows += c.shrRows.length + c.rmRows.length;
      T.diff += c.diffRows.length;
      T.stat += c.statRows.length + (c.statRowsRm || []).length;
      T.ded += roundDed(c.statRows) + roundDed(c.statRowsRm || []);
      T.noAtt += c.noAttendance.length;
    });
    T.ded = Math.round(T.ded * 100) / 100;
    var noAttAll = [];
    r.cities.forEach(function (c) {
      c.noAttendance.forEach(function (a) { noAttAll.push(a); });
    });
    var projAll = [];
    r.cities.forEach(function (c) {
      (c.projMismatch || []).forEach(function (a) { projAll.push(a); });
    });

    /* 在职无出勤 / 项目不一致 / 工时差异明细：统一标签页、统一分页 */
    buildSubDefs(noAttAll, projAll);
    h += subTabsHtml(true);

    /* 问题清单放最后（只显示系统计算产生的问题），按类目标签页切换 */
    if (r.problems.length) {
      var CATS = ['人员匹配异常', '计算异常'];
      var groups = CATS.map(function (cat) {
        return { cat: cat, items: r.problems.filter(function (p) { return (p.cat || '计算异常') === cat; }) };
      }).filter(function (g) { return g.items.length; });
      var probItem = function (p) {
        return '<div class="att-prob-item sev-' + p.sev + '">' +
          '<span class="badge ' + (p.sev === 'error' ? 'bad' : p.sev === 'warn' ? 'warn' : 'gray') + '">' +
          (p.sev === 'error' ? '错误' : p.sev === 'warn' ? '提示' : '信息') + '</span> ' +
          (p.city ? '[' + esc(p.city) + '] ' : '') + esc(p.msg) + '</div>';
      };
      h += '<div class="result-card"><div class="rc-head"><div><span class="rc-city">问题清单</span>' +
        '<span class="rc-file">' + r.problems.length + ' 条</span></div>' +
        '<div class="rc-actions"><button class="btn btn-line" id="btnAttProblems">下载问题清单.xlsx</button></div></div>';
      if (groups.length > 1) {
        h += '<div class="att-tabs">' + groups.map(function (g, i) {
          return '<button type="button" class="att-tab' + (i === 0 ? ' on' : '') + '" data-atttab="' + i + '">' +
            esc(g.cat) + ' ' + g.items.length + '</button>';
        }).join('') + '</div>';
        h += groups.map(function (g, i) {
          return '<div class="att-problems att-pane" data-paneproblems="' + i + '"' + (i ? ' style="display:none"' : '') + '>' +
            g.items.slice(0, 30).map(probItem).join('') +
            (g.items.length > 30 ? '<div class="att-prob-item">…其余 ' + (g.items.length - 30) + ' 条见下载的问题清单</div>' : '') +
            '</div>';
        }).join('');
      } else {
        h += '<div class="att-problems">' +
          groups[0].items.slice(0, 30).map(probItem).join('') +
          (groups[0].items.length > 30 ? '<div class="att-prob-item">…其余 ' + (groups[0].items.length - 30) + ' 条见下载的问题清单</div>' : '') +
          '</div>';
      }
      h += '</div>';
    }

    box.innerHTML = h;
    bindSumBlock(box);
    bindSubArea(box);

    $$('[data-att-dl]', box).forEach(function (b) {
      b.addEventListener('click', function () {
        var f = r.files[Number(b.dataset.attDl)];
        if (f) downloadBlob(f.blob, f.name);
      });
    });
    // 三大模块批量下载（非 zip，逐个触发浏览器下载，按钮显示 1/N 进度）
    $$('[data-att-group]', box).forEach(function (b) {
      b.addEventListener('click', function () {
        var grp = b.dataset.attGroup;
        var items = grp === 'out' ? outFiles : grp === 'rm' ? rmFiles : sumFiles;
        if (!items.length) { toast('该模块没有可下载的文件', 'warn'); return; }
        toast('浏览器可能询问「是否允许多个文件下载」，请点允许，约 ' + items.length + ' 个文件', 'warn');
        var orig = b.textContent, i = 0;
        b.disabled = true;
        function next() {
          if (i >= items.length) { b.textContent = orig; b.disabled = false; return; }
          b.textContent = '下载中 ' + (i + 1) + '/' + items.length;
          downloadBlob(items[i].f.blob, items[i].f.name);
          i++;
          setTimeout(next, 120);   // 间隔触发，避免浏览器把连续下载当作误操作拦截
        }
        next();
      });
    });
    $$('.att-tab', box).forEach(function (t) {
      t.addEventListener('click', function () {
        var idx = t.dataset.atttab;
        $$('.att-tab', box).forEach(function (x) { x.classList.toggle('on', x === t); });
        $$('.att-pane', box).forEach(function (p) { p.style.display = p.dataset.paneproblems === idx ? '' : 'none'; });
      });
    });

    var pb = $('#btnAttProblems');
    if (pb) pb.addEventListener('click', function () { downloadProblems(r.problems); });
    var nb = $('#btnNoAtt');
    if (nb) nb.addEventListener('click', function () {
      W.build({
        zipImpl: Z,
        sheets: [{
          name: '在职无出勤人员明细',
          header: ['蝶城', '姓名', '员工编码', '项目', '入职日期', '离职日期'],
          rows: noAttAll,
          cols: [22, 10, 14, 16, 12, 12], headerStyle: 5, dataStyle: 2
        }, {
          name: '打卡项目与系统不一致',
          header: ['员工编码', '蝶城', '打卡项目', '员工姓名', '系统项目', '岗位', '不一致时间段', '不一致天数'],
          rows: projAll,
          cols: [14, 14, 16, 10, 16, 12, 14, 10], headerStyle: 5, dataStyle: 2
        }]
      }).then(function (bytes) {
        downloadBlob(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), '在职无出勤人员明细.xlsx');
      });
    });
  }

  function roundDed(statRows) {
    // 统一走 AttCore：自动兼容「蝶城统计表 14 列」与「汇总总表 15 列（带蝶城）」
    return A.statDed(statRows);
  }

  function downloadProblems(problems) {
    var LV = { error: '错误', warn: '提示', info: '信息' };
    var CATS = ['人员匹配异常', '计算异常'];
    var sheets = CATS.map(function (cat) {
      var rows = problems.filter(function (p) { return (p.cat || '计算异常') === cat; });
      return {
        name: cat, header: ['蝶城', '工作表', '员工姓名', '说明', '级别'],
        rows: rows.map(function (p) { return [p.city, p.sheet, p.name, p.msg, LV[p.sev] || p.sev]; }),
        cols: [12, 14, 10, 80, 8], headerStyle: 5, dataStyle: 2
      };
    });
    W.build({ zipImpl: Z, sheets: sheets }).then(function (bytes) {
      downloadBlob(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), '考勤问题清单.xlsx');
    });
  }

  /* ---------------- 事件绑定 ---------------- */

  function bind() {
    $('#btnAttRun').addEventListener('click', run);
    var zb = $('#btnAttZipTop');
    if (zb) zb.addEventListener('click', function () {
      var r = state.results;
      if (!r || !r.files.length) { toast('请先点击「开始生成」', 'warn'); return; }
      var orig = zb.textContent, done = 0, total = r.files.length;
      zb.disabled = true;
      zb.textContent = '打包中 0/' + total;
      // 逐个读取+打包进度，避免大文件打包时看起来卡死
      var entries = [];
      function next(i) {
        if (i >= total) {
          zb.textContent = '压缩中…';
          return Z.zip(entries, function (d, t) { zb.textContent = '压缩中 ' + d + '/' + t; }).then(function (u8) {
            downloadBlob(new Blob([u8], { type: 'application/zip' }), '考勤处理结果.zip');
            zb.textContent = orig; zb.disabled = false;
          });
        }
        var f = r.files[i];
        zb.textContent = '打包中 ' + (i + 1) + '/' + total;
        return f.blob.arrayBuffer().then(function (ab) {
          entries.push({ name: f.name, data: new Uint8Array(ab) });
          return next(i + 1);
        });
      }
      next(0).catch(function (e) { toast('打包失败：' + e.message, 'warn'); zb.textContent = orig; zb.disabled = false; });
    });
  }

  /* ---------------- 初始化 ---------------- */

  document.addEventListener('DOMContentLoaded', function () {
    if (!$('#viewAttendance')) return;
    state.cfg = loadCfg();
    bind();
    renderAll();
  });

  window.AttApp = {
    onShow: function () { state.cfg = loadCfg(); applyGlobalRoster(); renderAll(); },
    onGlobalRoster: function () { state.rosterDismissed = false; state.roster = null; applyGlobalRoster(); renderAll(); }
  };
})();
