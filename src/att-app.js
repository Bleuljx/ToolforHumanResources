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
    sumFaultPage: 0,    // 工时差异明细分页
    sumNoAttPage: 0     // 在职未出勤分页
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
        info = err ? ('⚠ ' + esc(err)) : ('工作表「' + esc(item.parsed.sheetName) + '」· ' + item.parsed.rows.length + ' 行 · 蝶城：' + esc(item.parsed.city));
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
  function monthRange(label) {
    var m = String(label || '').match(/(\d{4})\D?(\d{1,2})/);
    if (!m) return null;
    var y = +m[1], mo = +m[2] - 1;
    return {
      start: new Date(y, mo, 1), end: new Date(y, mo + 1, 0),
      label: m[1] + '-' + (+m[2] < 10 ? '0' + (+m[2]) : m[2])
    };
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

    var cfg = state.cfg || {};
    var std = snum(cfg.sumStd) || 8;
    var tol = cfg.sumTol == null || cfg.sumTol === '' ? 2 : snum(cfg.sumTol);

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

    /* 在职未出勤：花名册本期在职，但统计结果里没有这个工号 */
    var counts = {}, monthLabel = '';
    mergedRows.forEach(function (row) {
      var m = String(pick(row, K.month) || '');
      if (m) counts[m] = (counts[m] || 0) + 1;
    });
    Object.keys(counts).forEach(function (m) { if (!monthLabel || counts[m] > counts[monthLabel]) monthLabel = m; });
    var mr = monthRange(monthLabel);
    var pStart = mr ? sday(mr.start) : '', pEnd = mr ? sday(mr.end) : '';
    if (mr) monthLabel = mr.label;

    var noRec = [];
    if (state.roster && state.roster.rows && state.roster.rows.length) {
      var posMap = rosterPosMap();
      var ids = {};
      mergedRows.forEach(function (row) { var id = String(pick(row, K.id) || '').toUpperCase(); if (id) ids[id] = 1; });
      state.roster.rows.forEach(function (e) {
        var code = String(e.code || '').trim().toUpperCase();
        if (!code || ids[code]) return;
        var join = sday(e.hire), leave = sday(e.leave);
        if (pStart && join && join > pEnd) return;
        if (pStart && leave && leave < pStart) return;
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

  /* ---------- 分页：两张明细表共用 ---------- */
  var SUM_PAGE_SIZE = 20;

  function sumPageClamp(total, page) {
    var pages = Math.max(1, Math.ceil(total / SUM_PAGE_SIZE));
    page = Number(page) || 0;
    if (page < 0) page = 0;
    if (page > pages - 1) page = pages - 1;
    return page;
  }

  function sumPager(total, page) {
    var pages = Math.max(1, Math.ceil(total / SUM_PAGE_SIZE));
    page = sumPageClamp(total, page);
    var h = '', i;
    var from = Math.max(0, page - 4), to = Math.min(pages - 1, page + 4);
    if (from > 0) {
      h += '<button type="button" class="pg-btn" data-sum-page="0">1</button>';
      if (from > 1) h += '<span class="pg-gap">…</span>';
    }
    for (i = from; i <= to; i++) {
      h += '<button type="button" class="pg-btn' + (i === page ? ' on' : '') + '" data-sum-page="' + i + '">' + (i + 1) + '</button>';
    }
    if (to < pages - 1) {
      if (to < pages - 2) h += '<span class="pg-gap">…</span>';
      h += '<button type="button" class="pg-btn" data-sum-page="' + (pages - 1) + '">' + pages + '</button>';
    }
    return '<div class="sum-pager">' +
      '<span class="pg-info">共 ' + total + ' 条 · 第 ' + (page + 1) + '/' + pages + ' 页</span>' +
      '<div class="pg-btns">' +
      '<button type="button" class="pg-btn pg-nav" data-sum-page="' + (page - 1) + '"' + (page <= 0 ? ' disabled' : '') + '>上一页</button>' +
      h +
      '<button type="button" class="pg-btn pg-nav" data-sum-page="' + (page + 1) + '"' + (page >= pages - 1 ? ' disabled' : '') + '>下一页</button>' +
      '</div></div>';
  }

  function sumSlice(list, page) {
    page = sumPageClamp(list.length, page);
    return { page: page, rows: list.slice(page * SUM_PAGE_SIZE, page * SUM_PAGE_SIZE + SUM_PAGE_SIZE) };
  }

  function sumNoRecTable(list, page) {
    if (!list.length) return '<div class="att-empty">没有在职未出勤人员</div>';
    var s = sumSlice(list, page);
    return '<div class="sum-tbl-wrap"><table class="att-table auto"><thead><tr>' +
      '<th>工号</th><th>姓名</th><th>职位名称</th><th>蝶城</th><th>项目</th><th>月份</th><th>入职日期</th><th>离职日期</th>' +
      '</tr></thead><tbody>' +
      s.rows.map(function (x) {
        return '<tr><td>' + esc(x.id || '—') + '</td><td>' + esc(x.name || '—') + '</td><td>' + esc(x.pos || '—') +
          '</td><td>' + esc(x.city || '—') + '</td><td>' + esc(x.project || '—') + '</td><td>' + esc(x.month || '—') +
          '</td><td>' + esc(x.join || '—') + '</td><td>' + esc(x.leave || '—') + '</td></tr>';
      }).join('') + '</tbody></table></div>' + sumPager(list.length, s.page);
  }

  function sumFaultTable(list, page) {
    if (!list.length) return '<div class="att-empty">没有工时异常</div>';
    var s = sumSlice(list, page);
    return '<div class="sum-tbl-wrap"><table class="att-table auto"><thead><tr>' +
      '<th>工号</th><th>姓名</th><th>蝶城</th><th>项目</th><th>月份</th><th>异常类型</th><th class="wrap-col">说明</th>' +
      '</tr></thead><tbody>' +
      s.rows.map(function (f) {
        return '<tr><td>' + esc(f.o.id || '—') + '</td><td>' + esc(f.o.name || '—') + '</td><td>' + esc(f.o.city || '—') +
          '</td><td>' + esc(f.o.project || '—') + '</td><td>' + esc(f.o.month || '—') +
          '</td><td>' + esc(f.type) + '</td><td class="wrap-col">' + esc(f.desc) + '</td></tr>';
      }).join('') + '</tbody></table></div>' + sumPager(list.length, s.page);
  }

  function sumBlockHtml() {
    var r = state.sumRes;
    if (!r) return '';
    var noAtt = sumNoRecFiltered();
    var posts = {};
    r.noRec.forEach(function (x) { if (x.pos) posts[x.pos] = (posts[x.pos] || 0) + 1; });
    var postList = Object.keys(posts).sort(function (a, b) { return posts[b] - posts[a]; });

    /* ① 汇总小卡片：下载 + 关键数字（与三个模块大卡同样的样式） */
    var h = '<div class="module-cards sum-card-row"><div class="module-card" id="sumStatCard">' +
      '<div class="mc-head"><span class="mc-title">考勤统计结果汇总</span>' +
      '<span class="mc-sub">合并 ' + r.mergedRows.length + ' 人 · ' +
      (r.rosterName ? '花名册：' + esc(r.rosterName) : '未使用花名册') + '</span>' +
      '<button class="btn" id="btnSumStatDl">下载考勤统计结果.xlsx</button></div>' +
      '<div class="mc-stats">' +
      '<div class="mc-stat"><b>' + r.mergedRows.length + '</b><span>合并人数</span></div>' +
      '<div class="mc-stat"><b id="sumFaultCount">' + r.faults.length + '</b><span>问题汇总</span></div>' +
      '<div class="mc-stat"><b id="sumNoAttCount">' + noAtt.length + '</b><span>在职未出勤</span></div>' +
      '<div class="mc-stat"><b>1</b><span>已生成文件数</span></div>' +
      '</div></div></div>';

    /* ② 工时差异明细：分页表格，列宽按内容自适应 */
    h += '<div class="result-card" id="sumFaultCard">' +
      '<div class="rc-head"><div><span class="rc-city">工时差异明细</span>' +
      '<span class="rc-file" id="sumFaultNum">' + r.faults.length + ' 条</span></div>' +
      '<div class="rc-actions sum-tools-inline">' +
      '<span class="sum-tools-h">标准工时/天</span>' +
      '<input type="number" id="sumStd" min="1" max="24" step="0.5" value="' + (snum((state.cfg || {}).sumStd) || 8) + '">' +
      '<span class="sum-tools-h">容差</span>' +
      '<input type="number" id="sumTol" min="0" max="12" step="0.5" value="' +
      (((state.cfg || {}).sumTol == null || (state.cfg || {}).sumTol === '') ? 2 : snum(state.cfg.sumTol)) + '">' +
      '<span class="sum-tools-note">改完点「开始生成」重新统计</span></div></div>' +
      '<div id="sumFaultWrap">' + sumFaultTable(r.faults, state.sumFaultPage) + '</div></div>';

    /* ③ 在职未出勤：剔除输入 + 岗位 chips + 分页表格 */
    h += '<div class="result-card" id="sumNoAttCard">' +
      '<div class="rc-head"><div><span class="rc-city">在职未出勤</span>' +
      '<span class="rc-file" id="sumNoAttNum">' + noAtt.length + ' 人</span></div></div>' +
      '<div class="sum-tools">' +
      '<span class="sum-tools-h">剔除</span>' +
      '<input type="text" id="sumExclInput" class="sum-excl" placeholder="工号或姓名，多个用逗号分隔" value="' + esc(state.sumExcl) + '">' +
      (postList.length ? '<span class="sum-tools-h">岗位</span>' +
        postList.map(function (p) {
          return '<button type="button" class="sum-chip' + (state.sumExclPosts[p] ? ' on' : '') + '" data-post="' + esc(p) + '">' + esc(p) + '</button>';
        }).join('') : '') +
      '</div>' +
      '<div id="sumNoAttWrap">' + sumNoRecTable(noAtt, state.sumNoAttPage) + '</div></div>';
    return h;
  }

  /* 重绘 + 绑定分页（容器每页重绘，事件随之重建） */
  function paintSumFault(resetPage) {
    var r = state.sumRes;
    if (!r) return;
    var wrap = $('#sumFaultWrap');
    if (!wrap) return;
    if (resetPage) state.sumFaultPage = 0;
    state.sumFaultPage = sumPageClamp(r.faults.length, state.sumFaultPage);
    wrap.innerHTML = sumFaultTable(r.faults, state.sumFaultPage);
    $$('[data-sum-page]', wrap).forEach(function (b) {
      b.addEventListener('click', function () {
        state.sumFaultPage = Number(b.dataset.sumPage);
        paintSumFault(false);
      });
    });
  }

  function paintSumNoAtt(resetPage) {
    var r = state.sumRes;
    if (!r) return;
    var noAtt = sumNoRecFiltered();
    var wrap = $('#sumNoAttWrap');
    if (wrap) {
      if (resetPage) state.sumNoAttPage = 0;
      state.sumNoAttPage = sumPageClamp(noAtt.length, state.sumNoAttPage);
      wrap.innerHTML = sumNoRecTable(noAtt, state.sumNoAttPage);
      $$('[data-sum-page]', wrap).forEach(function (b) {
        b.addEventListener('click', function () {
          state.sumNoAttPage = Number(b.dataset.sumPage);
          paintSumNoAtt(false);
        });
      });
    }
    var c = $('#sumNoAttCount'); if (c) c.textContent = noAtt.length;
    var n = $('#sumNoAttNum'); if (n) n.textContent = noAtt.length + ' 人';
  }

  function refreshSumNoAtt() { paintSumNoAtt(true); }

  function bindSumBlock(box) {
    paintSumFault(false);
    paintSumNoAtt(false);
    var ex = $('#sumExclInput', box);
    if (ex) {
      ex.addEventListener('input', function () { state.sumExcl = ex.value; refreshSumNoAtt(); });
    }
    $$('.sum-chip', box).forEach(function (c) {
      c.addEventListener('click', function () {
        var p = c.dataset.post;
        if (state.sumExclPosts[p]) delete state.sumExclPosts[p]; else state.sumExclPosts[p] = 1;
        c.classList.toggle('on', !!state.sumExclPosts[p]);
        refreshSumNoAtt();
      });
    });
    ['sumStd', 'sumTol'].forEach(function (id) {
      var el = $('#' + id, box);
      if (!el) return;
      el.addEventListener('change', function () {
        state.cfg = state.cfg || {};
        state.cfg[id === 'sumStd' ? 'sumStd' : 'sumTol'] = snum(el.value);
        saveCfg();
      });
    });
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
    state.sumFaultPage = 0;
    state.sumNoAttPage = 0;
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

    /* 只跑了「考勤统计结果」、没传 SHR/RM 时，只显示统计结果那一块 */
    if (!outFiles.length && !rmFiles.length && !sumFiles.length) {
      box.innerHTML = sumBlockHtml();
      bindSumBlock(box);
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
    h += '<div class="module-cards">';
    bigCard('外包考勤结果', outFiles,
      [['' + outDiff, '考勤差异数'], ['' + outFiles.length, '已生成文件数', true]],
      '下载外包考勤', 'data-att-group="out"', true);
    bigCard('机师岗RM考勤结果', rmFiles,
      [['' + rmDiff, '考勤差异数'], ['' + rmFiles.length, '已生成文件数', true]],
      '下载机师岗RM考勤', 'data-att-group="rm"', true);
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

    h += '<div class="sub-head"><div class="subtabs">' +
      '<button type="button" class="subtab on" data-subtab="0">在职无出勤人员明细<span class="n">' + noAttAll.length + ' 人</span></button>' +
      '<button type="button" class="subtab" data-subtab="1">打卡项目与系统不一致<span class="n">' + projAll.length + ' 条</span></button>' +
      '</div>' +
      ((noAttAll.length || projAll.length) ? '<button class="btn btn-line" id="btnNoAtt">下载明细.xlsx</button>' : '') + '</div>';
    h += '<div class="subpane" data-subpane="0">';
    if (noAttAll.length) {
      h += '<table class="att-table"><thead><tr>' +
        '<th>蝶城</th><th>姓名</th><th>员工编码</th><th>项目</th><th>入职日期</th><th>离职日期</th></tr></thead><tbody>' +
        noAttAll.map(function (a) {
          return '<tr><td>' + esc(a[0]) + '</td><td>' + esc(a[1]) + '</td><td>' + esc(a[2] || '—') + '</td><td>' +
            esc(a[3] || '—') + '</td><td>' + esc(a[4] || '—') + '</td><td>' + esc(a[5] || '—') + '</td></tr>';
        }).join('') + '</tbody></table>';
    } else {
      h += '<div class="att-empty">无在职无出勤人员</div>';
    }
    h += '</div>';
    h += '<div class="subpane" data-subpane="1" style="display:none">';
    if (projAll.length) {
      h += '<table class="att-table"><thead><tr>' +
        '<th>员工编码</th><th>蝶城</th><th>打卡项目</th><th>员工姓名</th><th>系统项目</th><th>岗位</th><th>不一致时间段</th><th>不一致天数</th></tr></thead><tbody>' +
        projAll.map(function (a) {
          return '<tr><td>' + esc(a[0]) + '</td><td>' + esc(a[1]) + '</td><td>' + esc(a[2] || '—') + '</td><td>' +
            esc(a[3] || '—') + '</td><td>' + esc(a[4] || '—') + '</td><td>' + esc(a[5] || '—') + '</td><td>' + esc(a[6] || '—') + '</td><td>' + esc(a[7] == null ? '—' : a[7]) + '</td></tr>';
        }).join('') + '</tbody></table>';
    } else {
      h += '<div class="att-empty">无打卡项目与系统不一致人员</div>';
    }
    h += '</div>';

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

    /* 考勤统计结果处理块：放在考勤差异结果之后 */
    h += sumBlockHtml();

    box.innerHTML = h;
    bindSumBlock(box);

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

    $$('.subtab', box).forEach(function (t) {
      t.addEventListener('click', function () {
        var idx = t.dataset.subtab;
        $$('.subtab', box).forEach(function (x) { x.classList.toggle('on', x === t); });
        $$('.subpane', box).forEach(function (p) { p.style.display = p.dataset.subpane === idx ? '' : 'none'; });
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
