/* ============================================================
 * att-app.js — 考勤处理模块界面
 * 四个上传区（外包SHR / RM / 花名册 / 考勤统计结果）+ 花名册映射 + 岗位剔除 + 生成与下载
 * 考勤统计结果：按工号合并天数/工时，判定工时异常与在职无出勤，导出三张表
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
    summary: [],    // 考勤统计结果表 [{id,name,buffer,parsed}]
    cfg: null,
    results: null,  // {files:[{name,blob,city}], cities, summary, problems}
    postOptions: [],  // 外包考勤里出现的岗位名（下拉多选候选）
    seenPosts: {},    // 已自动带入过「机师」岗位，避免用户取消后被重新加回
    rosterGuessed: false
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
          refreshRoster();
        } else if (zone === 'summary') {
          // 考勤统计结果：与「员工考勤核对」页同一套表头识别，复用 IdleCore
          var w2, parsed2;
          try {
            w2 = XLSX.read(new Uint8Array(buf), { type: 'array', cellDates: true });
            parsed2 = window.IdleCore.parseFile(w2, 'att', f.name);
            if (!parsed2.error) { parsed2.sheetName = parsed2.sheet || ''; parsed2.city = ''; }
          } catch (e) { parsed2 = { error: '解析失败：' + e.message, rows: [], sheetName: '' }; }
          state.summary.push({ id: ++FILE_ID, name: f.name, buffer: buf, parsed: parsed2 });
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
    if (zone === 'roster') { state.roster = null; }
    else state[zone] = state[zone].filter(function (x) { return x.id !== id; });
    refreshMachine();
    renderAll();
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
    var list = zone === 'roster' ? (state.roster ? [state.roster] : []) : state[zone];
    var h = '<div class="att-zone"><div class="drop" id="drop-' + zone + '">' +
      '<button type="button" class="zone-clear" data-clear="' + zone + '" title="清空本框所有文件"' + (list.length ? '' : ' disabled') + '>清空</button>' +
      '<div class="d-main">' + title + '</div><div class="d-sub">' + sub + '</div>' +
      '<input type="file" id="picker-' + zone + '" accept=".xlsx,.xlsm,.xls"' + (multiple ? ' multiple' : '') + ' class="hidden"></div>' +
      '<div class="file-list" id="list-' + zone + '">';
    list.forEach(function (item) {
      var err = item.parsed && item.parsed.error;
      var info = '';
      if (item === state.roster) info = item.rows.length ? '识别到 ' + item.rows.length + ' 名员工' : '尚未配置字段映射';
      else info = err ? ('⚠ ' + esc(err)) : ('工作表「' + esc(item.parsed.sheetName) + '」· ' + item.parsed.rows.length + ' 行 · 蝶城：' + esc(item.parsed.city));
      h += '<div class="file-item"><div class="fi-head"><div class="fi-name"><span class="fi-dot" style="background:' +
        (err ? 'var(--red)' : 'var(--green)') + '"></span><span class="fi-nm">' + esc(item.name) + '</span></div>' +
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
      zoneHtml('summary', '考勤统计结果', 'SHRid/工号 + 计薪天数 + 工时，按工号合并', true);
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
    $$('[data-remove]').forEach(function (b) {
      b.addEventListener('click', function () {
        var p = b.dataset.remove.split(':');
        removeItem(p[0], Number(p[1]));
      });
    });
    $$('[data-clear]').forEach(function (b) {
      b.addEventListener('click', function (e) {
        e.stopPropagation();
        clearZone(b.dataset.clear);
      });
    });
  }

  var ZONE_NAMES = { shr: '外包考勤（SHR）', rm: '机师岗 RM 考勤', roster: '人员花名册', summary: '考勤统计结果' };
  function clearZone(zone) {
    if (zone === 'roster') state.roster = null;
    else state[zone] = [];
    if (zone === 'roster' || zone === 'shr') refreshMachine();
    renderAll();
    toast('已清空「' + (ZONE_NAMES[zone] || zone) + '」的全部文件', 'ok');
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

  /* ---------------- 考勤统计结果：按工号合并 + 异常 + 在职无出勤 ---------------- */

  function num(v) { var n = Number(v); return isFinite(n) ? n : 0; }
  function r2(n) { return Math.round(num(n) * 100) / 100; }
  function pad2(n) { return n < 10 ? '0' + n : '' + n; }
  function fmtDate(d) {
    if (!d) return '';
    if (typeof d === 'string') return d.slice(0, 10);
    try { return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
    catch (e) { return ''; }
  }

  /* 统计结果表用 IdleCore 解析过，每行的 id 已大写、should/actual/pay 已是数字。
     按工号合并：天数/工时全部相加，姓名/蝶城/项目取第一行非空值。 */
  function collectSummary() {
    var byId = {}, order = [], noId = [];
    state.summary.forEach(function (f) {
      var p = f.parsed;
      if (!p || p.error || !p.rows) return;
      p.rows.forEach(function (r) {
        if (!r.id) { if (r.name) noId.push(r); return; }
        var o = byId[r.id];
        if (!o) {
          o = byId[r.id] = { id: r.id, name: '', city: '', project: '', month: '',
            pay: 0, should: 0, actual: 0, srcCount: 0 };
          order.push(r.id);
        }
        if (!o.name && r.name) o.name = r.name;
        if (!o.city && r.city) o.city = r.city;
        if (!o.project && r.project) o.project = r.project;
        if (!o.month && r.month) o.month = r.month;
        o.pay += num(r.pay); o.should += num(r.should); o.actual += num(r.actual);
        o.srcCount++;
      });
    });
    var merged = order.map(function (id) {
      var o = byId[id];
      return {
        id: o.id, name: o.name, city: o.city, project: o.project, month: o.month,
        pay: r2(o.pay), should: r2(o.should), actual: r2(o.actual), srcCount: o.srcCount
      };
    });
    return { rows: merged, noId: noId };
  }

  /* 两份异常，口径由用户确认：
     ① 计薪天数为 0 但有实际工时；
     ② 工时与天数对不上：实际工时 ÷ 计薪天数 偏离「单日标准工时」超过容差。
        （应服务工时存在时也校验一次，避免两个口径互相矛盾）
     注：标准与容差可有界面输入框，默认 8 小时 ±2 小时。 */
  function findFaults(rows, std, tol) {
    var out = [];
    rows.forEach(function (o) {
      if (o.pay === 0 && o.actual > 0) {
        out.push({
          id: o.id, name: o.name, city: o.city, project: o.project, month: o.month,
          type: '计薪天数为0但有工时',
          desc: '计薪天数 0，实际服务工时 ' + r2(o.actual) + ' 小时',
          pay: o.pay, should: o.should, actual: o.actual
        });
        return;
      }
      if (o.pay > 0) {
        var perDay = r2(o.actual / o.pay);
        if (Math.abs(perDay - std) > tol + 1e-9) {
          out.push({
            id: o.id, name: o.name, city: o.city, project: o.project, month: o.month,
            type: '工时与天数对不上',
            desc: '计薪 ' + r2(o.pay) + ' 天、实际 ' + r2(o.actual) + ' 小时，折合 ' + perDay +
                  ' 小时/天（标准 ' + std + '，容差 ' + tol + '）',
            pay: o.pay, should: o.should, actual: o.actual
          });
        }
      }
    });
    return out;
  }

  /* 在职无出勤：花名册本期在职、但统计结果里没有该工号的人。
     周期取统计结果里出现最多的月份（无月份则取当月），在职判断与超7天模块一致：
     入职 > 周期结束、离职 < 周期起始 → 不算本期在职。
     无统计结果时该表为空。 */
  function findNoRecord(rows) {
    if (!state.roster || !state.roster.rows || !state.roster.rows.length) return [];
    var counts = {}, bestMonth = '';
    rows.forEach(function (o) { if (o.month) counts[o.month] = (counts[o.month] || 0) + 1; });
    Object.keys(counts).forEach(function (m) { if (!bestMonth || counts[m] > counts[bestMonth]) bestMonth = m; });
    var mb = window.IdleCore.monthBounds(bestMonth);
    var pStart = fmtDate(mb.start), pEnd = fmtDate(mb.end);
    var ids = {};
    rows.forEach(function (o) { if (o.id) ids[o.id] = 1; });
    var out = [];
    state.roster.rows.forEach(function (e) {
      var code = String(e.code || '').trim().toUpperCase();
      if (!code || ids[code]) return;
      var join = fmtDate(e.hire), leave = fmtDate(e.leave);
      if (join && join > pEnd) return;
      if (leave && leave < pStart) return;
      out.push({
        id: code, name: e.name || '', city: e.city || '', project: e.project || '',
        month: mb.label, join: join, leave: leave
      });
    });
    return out;
  }

  function doSummaryExport() {
    var btn = $('#btnSummaryRun');
    if (!state.summary.length) { toast('请先在「考勤统计结果」框导入统计表', 'warn'); return; }
    var stdEl = $('#sumStdHours'), tolEl = $('#sumTolHours');
    var std = num(stdEl && stdEl.value), tol = num(tolEl && tolEl.value);
    if (std <= 0) std = 8;
    if (tol < 0) tol = 2;

    var coll = collectSummary();
    if (!coll.rows.length) { toast('考勤统计结果里没有识别到有效记录', 'warn'); return; }
    var faults = findFaults(coll.rows, std, tol);
    var noRec = findNoRecord(coll.rows);

    if (btn) { btn.disabled = true; btn.textContent = '统计中…'; }

    var sheets = [{
      name: '合并统计结果',
      header: ['工号', '姓名', '蝶城', '项目', '月份', '计薪天数合计', '应服务工时合计', '实际服务工时合计', '原始行数'],
      rows: coll.rows.map(function (o) {
        return [o.id, o.name, o.city, o.project, o.month, o.pay, o.should, o.actual, o.srcCount];
      }),
      cols: [16, 12, 16, 22, 12, 14, 16, 18, 10], headerStyle: 7, dataStyle: 2,
      freeze: { x: 0, y: 1 }, autoFilter: true, rowHeight: 24
    }];
    sheets.push({
      name: '异常',
      header: ['工号', '姓名', '蝶城', '项目', '月份', '异常类型', '说明', '计薪天数', '应服务工时', '实际服务工时'],
      rows: faults.length ? faults.map(function (b) {
        return [b.id, b.name, b.city, b.project, b.month, b.type, b.desc, b.pay, b.should, b.actual];
      }) : [['', '', '', '', '', '', '未发现异常', '', '', '']],
      cols: [16, 12, 16, 22, 12, 20, 52, 12, 14, 14], headerStyle: 7, dataStyle: 2,
      freeze: { x: 0, y: 1 }, autoFilter: true, rowHeight: 24
    });
    if (noRec.length) {
      sheets.push({
        name: '在职无出勤',
        header: ['工号', '姓名', '蝶城', '项目', '月份', '入职日期', '离职日期'],
        rows: noRec.map(function (x) { return [x.id, x.name, x.city, x.project, x.month, x.join, x.leave]; }),
        cols: [16, 12, 16, 22, 12, 14, 14], headerStyle: 7, dataStyle: 2,
        freeze: { x: 0, y: 1 }, autoFilter: true, rowHeight: 24
      });
    }

    W.build({ zipImpl: Z, sheets: sheets }).then(function (bytes) {
      var now = new Date();
      var stamp = '' + now.getFullYear() + pad2(now.getMonth() + 1) + pad2(now.getDate()) +
                  pad2(now.getHours()) + pad2(now.getMinutes());
      downloadBlob(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
        '考勤统计结果-' + stamp + '.xlsx');
      toast('已导出：合并 ' + coll.rows.length + ' 人，异常 ' + faults.length + ' 条，在职无出勤 ' + noRec.length + ' 人', 'ok');
    }).catch(function (e) {
      toast('导出失败：' + e.message, 'warn');
      console.error(e);
    }).then(function () {
      if (btn) { btn.disabled = false; btn.textContent = '统计并导出'; }
    });
  }

  /* ---------------- 生成 ---------------- */

  function run() {
    if (!state.shr.length && !state.rm.length) { toast('请先上传外包考勤或 RM 考勤文件', 'warn'); return; }
    if (!state.roster) { toast('请先上传人员花名册（补项目、算在职无出勤都依赖它）', 'warn'); return; }
    if (!state.roster.rows.length) { toast('花名册未识别到员工行，请检查字段映射', 'warn'); return; }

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
    var files = [];
    state.shr.forEach(function (f) { files.push({ type: 'shr', parsed: f.parsed }); });
    state.rm.forEach(function (f) { files.push({ type: 'rm', parsed: f.parsed }); });

    var btn = $('#btnAttRun');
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

    // 逐个生成：每个文件之间让出主线程，按钮显示进度；最终产物与原来 Promise.all 完全一致
    return specs.reduce(function (chain, sp, i) {
      return chain.then(function (arr) {
        btn.textContent = '生成中 ' + (i + 1) + '/' + specs.length;
        return yieldUI().then(function () {
          // 每个 xlsx 的 zip 内部仍按文件回调进度；这里把最外层进度接到按钮
          return W.build({
            zipImpl: Z, sheets: sp.sheets,
            onProgress: function (done, total) {
              btn.textContent = '生成中 ' + (i + 1) + '/' + specs.length + ' (' + done + '/' + total + ')';
            }
          }).then(function (bytes) { arr.push(bytes); return arr; });
        });
      });
    }, Promise.resolve([])).then(function (arr) {
      var files2 = arr.map(function (bytes, i) {
        return {
          name: specs[i].name, kind: specs[i].kind, city: specs[i].city,
          blob: new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
        };
      });
      state.results = { files: files2, cities: res.cities, summary: res.summary, problems: res.problems };
      renderResults();
      toast('生成完成：' + files2.length + ' 个文件', 'ok');
      return files2;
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
      if (f.kind === 'summary') sumFiles.push(item);
      else if (f.name.indexOf('机师岗') >= 0) rmFiles.push(item);
      else outFiles.push(item);
    });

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

    box.innerHTML = h;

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
    var sb = $('#btnSummaryRun');
    if (sb) sb.addEventListener('click', doSummaryExport);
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

  window.AttApp = { onShow: function () { state.cfg = loadCfg(); renderAll(); } };
})();
