/* ============================================================
 * roster-app.js — 花名册总览模块（点侧栏标题进入）
 * 功能：
 *  1. 只上传一份花名册 → 在职/本月入职/本月离职三个数字卡片
 *  2. 各调度中心在职人数 → 横向条形图
 *  3. 信息异常明细（在职 + 近30天离职）：
 *     最新职位名称对应多个工种 / 战图项目名称对应多个最新所属组织名称 /
 *     共享支持中心无项目不算异常 / 购买保险非是、已买保险但险种无雇主责任险 / 手机=联系电话 /
 *     身份证地址空 / 现居住地与通信地址都空 / 供应商+用工关系映射不符 /
 *     入职来源=内部推荐（万净）
 *  4. 供应商标准名+用工关系映射，用户可增删，localStorage 长期保存
 *  5. 花名册作为全局默认，供其他模块在没传花名册时使用；
 *     会话级保存（sessionStorage）：关页面/标签后清空，刷新保留。
 * ============================================================ */
(function () {
  'use strict';

  var XLSX = window.XLSX;
  var W = window.XlsxWriter;
  var Z = window.ZipUtil;
  var SS_KEY = 'salaryTool.globalRoster.v1';
  var SUP_KEY = 'salaryTool.supplierMap.v1';

  /* 花名册列别名（按真实表头精确匹配优先） */
  var COLS = {
    id:      ['员工编码', '工号', 'SHRid', '员工工号'],
    name:    ['员工姓名', '姓名', '人员姓名'],
    org:     ['最新所属组织名称', '所属行政组织名称', '调度中心', '所属中心', '组织名称', '部门'],
    project: ['战图项目名称', '员工项目', '项目', '所属项目'],
    pos:     ['最新职位名称', '职位', '岗位', '职位名称'],
    gongzhong: ['工种', '工种类别'],
    join:    ['本次入职日期', '入职日期', '入司日期', '到岗日', '入职时间'],
    leave:   ['离职日期', '离职时间', '离开日期'],
    status:  ['在职状态', '用工关系状态', '在职状态', '状态'],
    sup:     ['供应商名称', '供应商', '所属供应商'],
    relation:['用工关系', '用工关系状态', '用工形式'],
    mobile:  ['手机号码', '手机号', '手机'],
    tel:     ['联系电话', '紧急联系人电话', '紧急联系人手机号', '紧急联系电话'],
    ins:     ['购买保险', '是否购买保险', '保险'],
    insTypes:['保险险种', '购买的保险险种', '参保险种', '险种'],
    source:  ['入职来源', '招聘来源', '来源'],
    idaddr:  ['身份证地址', '证件地址', '户籍地址'],
    live:    ['现居住地', '现居住地址', '居住地'],
    mail:    ['通信地址', '通讯地址', '邮寄地址']
  };

  var state = {
    roster: null,     // {name, headers, rows:[...], buffer:ArrayBuffer}
    wb: null,         // 原始 workbook，供其他模块复用自己的解析器
    supMap: [],       // [{sup, relations:[...]}]
    showOnlyActive: false
  };

  function arrayBufferToBase64(buf) {
    try {
      var bytes = new Uint8Array(buf), binary = '', chunk = 0x8000;
      for (var i = 0; i < bytes.length; i += chunk) {
        binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
      }
      return btoa(binary);
    } catch (e) { return ''; }
  }
  function base64ToArrayBuffer(b64) {
    try {
      var binary = atob(b64), len = binary.length, bytes = new Uint8Array(len);
      for (var i = 0; i < len; i++) bytes[i] = binary.charCodeAt(i);
      return bytes.buffer;
    } catch (e) { return null; }
  }

  function $(sel, ctx) { return (ctx || document).querySelector(sel); }
  function $$(sel, ctx) { return Array.prototype.slice.call((ctx || document).querySelectorAll(sel)); }
  function esc(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  var toastTimer = null;
  function toast(msg, type) {
    var t = $('#toast');
    if (!t) return;
    t.textContent = msg;
    t.className = 'toast show' + (type ? ' ' + type : '');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.className = 'toast'; }, 2800);
  }
  function trim(v) { return v == null ? '' : String(v).trim(); }
  function pad2(n) { return n < 10 ? '0' + n : '' + n; }
  function ymd(d) { return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); }
  function toDate(v) {
    if (v instanceof Date && !isNaN(v.getTime())) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      var d = window.XLSX && window.XLSX.SSF ? window.XLSX.SSF.parse_date_code(v) : null;
      if (d) return new Date(d.y, d.m - 1, d.d);
    }
    if (typeof v === 'string') {
      var s = v.trim().replace(/[年月]/g, '-').replace(/日/g, '').replace(/\//g, '-');
      var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
      if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    }
    return null;
  }
  function digits(v) { return trim(v).replace(/\D/g, ''); }

  /* ---------------- 存储 ----------------
   * sessionStorage 配额只有约 5MB（按 UTF-16 约 250 万字符）。
   * 之前把 5000+ 行对象 + 原始文件 base64（约 284 万字符）一起塞进去，写入超限抛错被吞掉，
   * 所以刷新后花名册就没了。现在只存「关键列的紧凑数组」（约 100 万字符），
   * 需要 workbook 时再按表头重建 —— 刷新保留、关闭页面清空 的语义不变。 */
  var PERSIST_KEYS = ['id', 'name', 'org', 'project', 'pos', 'gongzhong', 'join', 'leave',
    'status', 'sup', 'relation', 'mobile', 'tel', 'ins', 'insTypes', 'source', 'idaddr', 'live', 'mail'];
  var CORE_KEYS = ['id', 'name', 'org', 'project', 'pos', 'gongzhong', 'join', 'leave',
    'status', 'sup', 'relation', 'ins', 'insTypes'];
  var _sessionCache = null;

  function packRoster(keys) {
    var r = state.roster;
    var labels = keys.map(function (k) {
      return (r.cols && r.cols[k] >= 0 && r.headers) ? String(r.headers[r.cols[k]] || '') : '';
    });
    var rows = r.rows.map(function (x) {
      return keys.map(function (k) {
        var v = x[k];
        if (v instanceof Date) return ymd(v);
        return v == null ? '' : v;
      });
    });
    return { v: 2, name: r.name || '', keys: keys, labels: labels, cols: r.cols || {}, rows: rows };
  }

  function saveGlobal() {
    try {
      if (state.roster) {
        var payload = packRoster(PERSIST_KEYS);
        var txt = JSON.stringify(payload);
        try {
          sessionStorage.setItem(SS_KEY, txt);
        } catch (e1) {
          // 仍然超限：退化成核心列（在职/项目/岗位/供应商等），保证刷新后还能算数和导出核心字段
          payload = packRoster(CORE_KEYS);
          sessionStorage.setItem(SS_KEY, JSON.stringify(payload));
        }
        _sessionCache = state.roster;
      } else {
        sessionStorage.removeItem(SS_KEY);
        _sessionCache = null;
      }
    } catch (e) {
      _sessionCache = state.roster || null;
      if (window.toast) window.toast('花名册太大，浏览器无法暂存，刷新后需要重新上传', 'warn');
    }
    if (window.GlobalRoster) window.GlobalRoster.refresh();
  }

  /* 用存下来的列重建一个 workbook，再走原有解析，保证字段映射与其他模块完全一致 */
  function rebuildFromPayload(p) {
    var keys = p.keys || PERSIST_KEYS;
    var aoa = [(p.labels || []).slice()];
    // 日期保持存下来的 'yyyy-MM-dd' 字符串：
    // 若转成 Date，aoa_to_sheet 会写成 Excel 数字序列号（如 46358），
    // 考勤等模块按字符串/日期解析时会认不出，日期被当成空 → 全员误判为在职
    (p.rows || []).forEach(function (arr) {
      aoa.push(arr.map(function (v) { return v == null ? '' : v; }));
    });
    var ws = XLSX.utils.aoa_to_sheet(aoa);
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '人员花名册');
    return wb;
  }

  function hydrate(p) {
    if (!p) return null;
    if (p.rows && p.rows.length && !Array.isArray(p.rows[0])) return p;  // 旧格式（对象行）
    // 直接从会话里的紧凑数组还原，不再重建 workbook + 全表 sheet_to_json。
    // 5000 行重建 workbook 是首页打开慢的主因之一；workbook 改为在 getWorkbook() 里按需构建。
    var keys = p.keys || PERSIST_KEYS;
    var labels = (p.labels || []).slice();
    var cols = (p.cols && Object.keys(p.cols).length) ? p.cols : matchHeaders(labels);
    var rows = (p.rows || []).map(function (arr) {
      var o = {};
      keys.forEach(function (k, i) {
        var v = arr[i];
        if (k === 'join' || k === 'leave') o[k] = toDate(v);
        else o[k] = (k === 'id') ? trim(v).toUpperCase() : trim(v);
      });
      return o;
    });
    return {
      name: p.name || '全局花名册', headers: labels, cols: cols, rows: rows,
      wb: null, payload: p, fromSession: true
    };
  }

  function loadGlobal() {
    if (_sessionCache) return _sessionCache;
    try {
      var raw = sessionStorage.getItem(SS_KEY);
      if (!raw) return null;
      _sessionCache = hydrate(JSON.parse(raw));
      return _sessionCache;
    } catch (e) { return null; }
  }
  function saveSupMap() {
    try { localStorage.setItem(SUP_KEY, JSON.stringify(state.supMap)); } catch (e) { }
  }
  function loadSupMap() {
    try {
      var raw = localStorage.getItem(SUP_KEY);
      var m = raw ? JSON.parse(raw) : null;
      return Array.isArray(m) ? m : [];
    } catch (e) { return []; }
  }

  /* ---------------- 列识别 ---------------- */
  function matchHeaders(headers) {
    var cols = {}, used = {};
    Object.keys(COLS).forEach(function (key) {
      var aliases = COLS[key];
      var found = -1;
      // 第一轮：完全相等
      for (var a = 0; a < aliases.length && found < 0; a++) {
        for (var i = 0; i < headers.length; i++) {
          if (used[i]) continue;
          if (trim(headers[i]) === aliases[a]) { found = i; break; }
        }
      }
      // 第二轮：包含
      for (var a2 = 0; a2 < aliases.length && found < 0; a2++) {
        for (var j = 0; j < headers.length; j++) {
          if (used[j]) continue;
          if (trim(headers[j]).indexOf(aliases[a2]) >= 0) { found = j; break; }
        }
      }
      cols[key] = found;
      if (found >= 0) used[found] = 1;
    });
    return cols;
  }

  function parseRoster(wb, name, colsOverride) {
    var best = null;
    (wb.SheetNames || []).forEach(function (sn) {
      var aoa;
      try { aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null, blankrows: false }); }
      catch (e) { return; }
      var limit = Math.min(aoa.length, 10);
      for (var i = 0; i < limit; i++) {
        var row = aoa[i] || [];
        var nonEmpty = row.filter(function (x) { return x != null && trim(x) !== ''; }).length;
        if (nonEmpty < 5) continue;
        var headers = row.map(trim);
        var cols = colsOverride || matchHeaders(headers);
        if (cols.id < 0) continue;
        if (!best || nonEmpty > best.score) best = { aoa: aoa, hIdx: i, headers: headers, cols: cols, sheet: sn, score: nonEmpty };
      }
    });
    if (!best) return { error: '没找到花名册表头（至少要有一列「员工编码 / 工号」）' };
    var c = best.cols, out = [];
    for (var r = best.hIdx + 1; r < best.aoa.length; r++) {
      var row = best.aoa[r]; if (!row) continue;
      var rec = {
        id: c.id >= 0 ? trim(row[c.id]).toUpperCase() : '',
        name: c.name >= 0 ? trim(row[c.name]) : '',
        org: c.org >= 0 ? trim(row[c.org]) : '',
        project: c.project >= 0 ? trim(row[c.project]) : '',
        pos: c.pos >= 0 ? trim(row[c.pos]) : '',
        gongzhong: c.gongzhong >= 0 ? trim(row[c.gongzhong]) : '',
        join: c.join >= 0 ? toDate(row[c.join]) : null,
        leave: c.leave >= 0 ? toDate(row[c.leave]) : null,
        status: c.status >= 0 ? trim(row[c.status]) : '',
        sup: c.sup >= 0 ? trim(row[c.sup]) : '',
        relation: c.relation >= 0 ? trim(row[c.relation]) : '',
        mobile: c.mobile >= 0 ? trim(row[c.mobile]) : '',
        tel: c.tel >= 0 ? trim(row[c.tel]) : '',
        ins: c.ins >= 0 ? trim(row[c.ins]) : '',
        insTypes: c.insTypes >= 0 ? trim(row[c.insTypes]) : '',
        source: c.source >= 0 ? trim(row[c.source]) : '',
        idaddr: c.idaddr >= 0 ? trim(row[c.idaddr]) : '',
        live: c.live >= 0 ? trim(row[c.live]) : '',
        mail: c.mail >= 0 ? trim(row[c.mail]) : ''
      };
      if (!rec.id && !rec.name) continue;
      out.push(rec);
    }
    return { name: name, sheet: best.sheet, headers: best.headers, cols: c, rows: out };
  }

  /* ---------------- 统计与异常 ---------------- */
  function inScope(r, now, cutoff) {
    // 范围：在职（离职为空 或 状态=在职） 或 近30天离职
    var active = !r.leave || r.status === '在职';
    if (active) return true;
    if (r.leave && r.leave >= cutoff && r.leave <= now) return true;
    return false;
  }

  function computeFaults(now, cutoff) {
    var rows = state.roster ? state.roster.rows : [];
    var scope = rows.filter(function (r) { return inScope(r, now, cutoff); });
    if (state.showOnlyActive) scope = scope.filter(function (r) { return !r.leave || r.status === '在职'; });

    // 最新职位名称→工种 / 战图项目名称→最新所属组织名称 映射（在范围内统计）
    var posMap = {}, projOrgMap = {};
    scope.forEach(function (r) {
      // 职位→工种：空工种不参与判定，避免误报
      if (r.pos && r.gongzhong) { (posMap[r.pos] = posMap[r.pos] || {})[r.gongzhong] = 1; }
      // 项目→调度中心：空调度中心不参与判定
      if (r.project && r.org) { (projOrgMap[r.project] = projOrgMap[r.project] || {})[r.org] = 1; }
    });
    function multiSet(map) {
      var out = {};
      Object.keys(map).forEach(function (k) { var ks = Object.keys(map[k]); if (ks.length > 1) out[k] = ks; });
      return out;
    }
    var multiPos = multiSet(posMap), multiProjOrg = multiSet(projOrgMap);

    var supMapObj = {};
    state.supMap.forEach(function (m) { if (trim(m.sup)) supMapObj[trim(m.sup)] = m.relations || []; });

    var hasInsTypes = !!(state.roster && state.roster.cols && state.roster.cols.insTypes >= 0);
    var faults = [];
    scope.forEach(function (r) {
      var reasons = [];
      if (r.pos && multiPos[r.pos] && multiPos[r.pos].length > 1)
        reasons.push('最新职位名称「' + r.pos + '」对应多个工种：' + multiPos[r.pos].join('/'));
      if (r.project && multiProjOrg[r.project] && multiProjOrg[r.project].length > 1)
        reasons.push('战图项目名称「' + r.project + '」对应多个最新所属组织名称：' + multiProjOrg[r.project].join('/'));
      // 共享支持中心本来就没有战图项目，不列为异常
      if (trim(r.ins) !== '是')
        reasons.push('购买保险不是「是」' + (trim(r.ins) ? '（当前：' + r.ins + '）' : '（未填写）'));
      // 已购买保险的人，保险险种必须含「雇主责任险」（花名册没有该列时不判断，避免误报）
      if (hasInsTypes && trim(r.ins) === '是') {
        var it = trim(r.insTypes);
        if (it.indexOf('雇主责任险') < 0)
          reasons.push('保险险种未选雇主责任险' + (it ? '（当前：' + it + '）' : '（未填写）'));
      }
      if (digits(r.mobile) && digits(r.tel) && digits(r.mobile) === digits(r.tel))
        reasons.push('手机号码与联系电话相同');
      if (!trim(r.idaddr)) reasons.push('身份证地址未填写');
      if (!trim(r.live) && !trim(r.mail)) reasons.push('现居住地与通信地址都未填写');
      // 供应商 + 用工关系映射
      if (trim(r.sup) || trim(r.relation)) {
        if (!trim(r.sup)) {
          reasons.push('供应商为空');
        } else if (!Object.prototype.hasOwnProperty.call(supMapObj, r.sup)) {
          reasons.push('供应商「' + r.sup + '」未在标准映射中');
        } else {
          var allowed = supMapObj[r.sup];
          if (!allowed.length || allowed.indexOf(r.relation) < 0)
            reasons.push('用工关系「' + r.relation + '」不在供应商「' + r.sup + '」允许范围' + (allowed.length ? '（允许：' + allowed.join('/') + '）' : '（未配置允许关系）'));
        }
      }
      // 入职来源
      if (trim(r.source).indexOf('内部推荐') >= 0 && trim(r.source).indexOf('万净') >= 0)
        reasons.push('入职来源为「' + r.source + '」（内部推荐-万净）');
      if (reasons.length) {
        faults.push({
          id: r.id, name: r.name, status: (!r.leave || r.status === '在职') ? '在职' : '离职',
          pos: r.pos, gongzhong: r.gongzhong, org: r.org, project: r.project,
          sup: r.sup, relation: r.relation, ins: r.ins, insTypes: r.insTypes, mobile: r.mobile, tel: r.tel,
          idaddr: r.idaddr, live: r.live, mail: r.mail, source: r.source,
          reasons: reasons, reason: reasons.join('；')
        });
      }
    });
    return { scope: scope, faults: faults };
  }

  /* ---------------- 保险险种：五险核对名单 ----------------
   * 列出「除了雇主责任险还选了五险」的人，供核对交社保人员是否选齐五险。
   * 五险顺序不限（花名册里两种顺序都出现过），展示时按标准顺序重排便于核对。
   */
  var WUXIAN = ['生育保险', '工伤保险', '失业保险', '医疗保险', '养老保险'];
  var INS_PAGE_SIZE = 20;
  var insPage = 0;

  function hasInsCol() {
    return !!(state.roster && state.roster.cols && state.roster.cols.insTypes >= 0);
  }
  function normalizeIns(s) {
    var raw = trim(s).split(/[;；,，、]/).map(trim).filter(Boolean);
    var order = WUXIAN.concat(['雇主责任险']), out = [];
    order.forEach(function (x) { if (raw.indexOf(x) >= 0) out.push(x); });
    raw.forEach(function (x) { if (out.indexOf(x) < 0) out.push(x); });
    return out.join('；');
  }
  function computeInsList() {
    if (!hasInsCol()) return [];
    var rows = state.roster ? state.roster.rows : [], out = [];
    rows.forEach(function (r) {
      var s = trim(r.insTypes);
      if (s.indexOf('雇主责任险') < 0) return;
      for (var i = 0; i < WUXIAN.length; i++) if (s.indexOf(WUXIAN[i]) < 0) return;
      out.push({ id: r.id, name: r.name, org: r.org, sup: r.sup, ins: r.ins, insTypes: s, norm: normalizeIns(s) });
    });
    return out;
  }
  function insPagerHtml(total, page) {
    var pages = Math.max(1, Math.ceil(total / INS_PAGE_SIZE));
    page = Math.max(0, Math.min(pages - 1, Number(page) || 0));
    var h = '', i, from = Math.max(0, page - 4), to = Math.min(pages - 1, page + 4);
    function btn(p, text, cls) {
      return '<button type="button" class="pg-btn' + (cls || '') + '" data-ins-page="' + p + '">' + (text == null ? p + 1 : text) + '</button>';
    }
    if (from > 0) { h += btn(0, 1); if (from > 1) h += '<span class="pg-gap">…</span>'; }
    for (i = from; i <= to; i++) h += btn(i, i + 1, i === page ? ' on' : '');
    if (to < pages - 1) { if (to < pages - 2) h += '<span class="pg-gap">…</span>'; h += btn(pages - 1, pages); }
    return '<div class="sum-pager">' +
      '<span class="pg-info">共 ' + total + ' 人 · 第 ' + (page + 1) + '/' + pages + ' 页</span>' +
      '<div class="pg-btns">' +
      '<button type="button" class="pg-btn pg-nav" data-ins-page="' + (page - 1) + '"' + (page <= 0 ? ' disabled' : '') + '>上一页</button>' +
      h +
      '<button type="button" class="pg-btn pg-nav" data-ins-page="' + (page + 1) + '"' + (page >= pages - 1 ? ' disabled' : '') + '>下一页</button>' +
      '</div></div>';
  }
  function renderInsList(list) {
    var box = $('#insList'); if (!box) return;
    var cnt = $('#insCount'); if (cnt) cnt.textContent = list.length + ' 人';
    if (!list.length) {
      box.innerHTML = '<div class="empty-note">' + (hasInsCol()
        ? '未找到同时选了雇主责任险与五险的人员' : '花名册里没有「保险险种」列，无法核对五险') + '</div>';
      return;
    }
    var pages = Math.max(1, Math.ceil(list.length / INS_PAGE_SIZE));
    if (insPage >= pages) insPage = pages - 1;
    var rows = list.slice(insPage * INS_PAGE_SIZE, (insPage + 1) * INS_PAGE_SIZE);
    var h = '<div class="tbl-wrap"><table class="rst-table ins-table"><thead><tr>' +
      '<th>工号</th><th>姓名</th><th>调度中心</th><th>供应商</th><th>购买保险</th><th>保险险种（标准顺序）</th></tr></thead><tbody>';
    rows.forEach(function (r) {
      h += '<tr><td>' + esc(r.id) + '</td><td>' + esc(r.name) + '</td><td>' + esc(r.org) + '</td>' +
        '<td>' + esc(r.sup) + '</td><td>' + esc(r.ins) + '</td><td>' + esc(r.norm) + '</td></tr>';
    });
    h += '</tbody></table></div>' + insPagerHtml(list.length, insPage);
    box.innerHTML = h;
    $$('.pg-btn[data-ins-page]', box).forEach(function (b) {
      b.addEventListener('click', function () {
        insPage = Number(b.getAttribute('data-ins-page')) || 0;
        renderInsList(computeInsList());
      });
    });
  }
  function exportInsList() {
    var list = computeInsList();
    if (!list.length) { toast('当前没有可导出的五险核对名单', 'warn'); return; }
    var header = ['工号', '姓名', '调度中心', '供应商', '购买保险', '保险险种（花名册原文）', '保险险种（标准顺序）'];
    var rows = list.map(function (r) { return [r.id, r.name, r.org, r.sup, r.ins, r.insTypes, r.norm]; });
    var sheets = [{ name: '五险核对名单', header: header, rows: rows,
      cols: [14, 10, 20, 14, 10, 60, 60], headerStyle: 7, dataStyle: 2,
      freeze: { x: 0, y: 1 }, autoFilter: true, rowHeight: 26 }];
    var btn = $('#btnInsExport');
    if (btn) { btn.disabled = true; btn.textContent = '导出中…'; }
    W.build({ zipImpl: Z, sheets: sheets }).then(function (bytes) {
      var n = new Date();
      var stamp = '' + n.getFullYear() + pad2(n.getMonth() + 1) + pad2(n.getDate()) + pad2(n.getHours()) + pad2(n.getMinutes());
      var a = document.createElement('a');
      var url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      a.href = url; a.download = '五险核对名单-' + stamp + '.xlsx';
      document.body.appendChild(a); a.click();
      setTimeout(function () { document.body.removeChild(a); URL.revokeObjectURL(url); }, 300);
      toast('已导出 ' + list.length + ' 人', 'ok');
    }).catch(function (e) { toast('导出失败：' + e.message, 'warn'); console.error(e); })
      .then(function () { if (btn) { btn.disabled = false; btn.textContent = '导出名单'; } });
  }

  function computeStats() {
    var rows = state.roster ? state.roster.rows : [];
    var now = new Date(); now.setHours(0, 0, 0, 0);
    var ym = now.getFullYear() + '-' + pad2(now.getMonth() + 1);
    var active = rows.filter(function (r) { return !r.leave || r.status === '在职'; });
    var monthIn = rows.filter(function (r) { return r.join && ymd(r.join).slice(0, 7) === ym; });
    var monthOut = rows.filter(function (r) { return r.leave && ymd(r.leave).slice(0, 7) === ym; });
    var byOrg = {};
    active.forEach(function (r) { var k = r.org || '(未填调度中心)'; byOrg[k] = (byOrg[k] || 0) + 1; });
    var orgList = Object.keys(byOrg).map(function (k) { return { name: k, n: byOrg[k] }; })
      .sort(function (a, b) { return b.n - a.n; });
    var cutoff = new Date(now.getTime() - 30 * 86400000);
    return { rows: rows, active: active.length, monthIn: monthIn.length, monthOut: monthOut.length, orgList: orgList, now: now, cutoff: cutoff, ym: ym };
  }

  /* ---------------- 渲染 ---------------- */
  function renderStats(st) {
    var box = $('#rosterStats'); if (!box) return;
    box.innerHTML =
      '<div class="stat-card blue"><div class="stat-n">' + st.active.toLocaleString() + '</div><div class="stat-l">在职人数</div></div>' +
      '<div class="stat-card green"><div class="stat-n">' + st.monthIn.toLocaleString() + '</div><div class="stat-l">本月入职</div></div>' +
      '<div class="stat-card orange"><div class="stat-n">' + st.monthOut.toLocaleString() + '</div><div class="stat-l">本月离职</div></div>';
    var chart = $('#rosterChart'); if (!chart) return;
    var max = st.orgList.length ? st.orgList[0].n : 1;
    var bars = st.orgList.map(function (o) {
      var pct = Math.max(2, Math.round(o.n / max * 100));
      return '<div class="bar-row"><div class="bar-label" title="' + esc(o.name) + '">' + esc(o.name) + '</div>' +
        '<div class="bar-track"><div class="bar-fill" style="width:' + pct + '%"></div></div>' +
        '<div class="bar-num">' + o.n + '</div></div>';
    }).join('');
    chart.innerHTML = st.orgList.length
      ? '<div class="bar-title">各调度中心在职人数</div>' + bars
      : '<div class="empty-note">上传花名册后显示各调度中心在职人数</div>';
  }

  function renderFaults(res) {
    var box = $('#rosterFaults'); if (!box) return;
    var cnt = $('#faultCount'); if (cnt) cnt.textContent = res.faults.length + ' 条';
    if (!res.faults.length) {
      box.innerHTML = '<div class="empty-note">未发现信息异常（检查范围：在职 + 近30天离职）</div>';
      return;
    }
    var h = '<div class="tbl-wrap"><table class="rst-table"><thead><tr>' +
      '<th>工号</th><th>姓名</th><th>状态</th><th>职位名称</th><th>工种</th><th>调度中心</th><th>项目</th>' +
      '<th>供应商</th><th>用工关系</th><th>异常原因</th></tr></thead><tbody>';
    res.faults.forEach(function (f) {
      var reasons = f.reasons.map(function (x) { return '<div>· ' + esc(x) + '</div>'; }).join('');
      h += '<tr><td>' + esc(f.id) + '</td><td>' + esc(f.name) + '</td>' +
        '<td><span class="st-tag ' + (f.status === '在职' ? 'on' : 'off') + '">' + f.status + '</span></td>' +
        '<td>' + esc(f.pos) + '</td><td>' + esc(f.gongzhong) + '</td><td>' + esc(f.org) + '</td><td>' + esc(f.project) + '</td>' +
        '<td>' + esc(f.sup) + '</td><td>' + esc(f.relation) + '</td>' +
        '<td class="reason-cell">' + reasons + '</td></tr>';
    });
    h += '</tbody></table></div>';
    box.innerHTML = h;
  }

  // 从花名册收集供应商 / 用工关系去重列表，供下拉选择
  function rosterOptions() {
    var sups = {}, rels = {};
    var rows = state.roster ? state.roster.rows : [];
    rows.forEach(function (r) {
      if (trim(r.sup)) sups[trim(r.sup)] = 1;
      if (trim(r.relation)) rels[trim(r.relation)] = 1;
    });
    return { sups: Object.keys(sups).sort(), rels: Object.keys(rels).sort() };
  }

  // 供应商映射改动后，只重算异常表（不重建输入框，避免打断正在输入）
  function refreshFaults() {
    var st = computeStats();
    renderFaults(computeFaults(st.now, st.cutoff));
  }

  function renderSupMap() {
    var box = $('#supMapBox'); if (!box) return;
    var opts = rosterOptions();
    // 必填：至少保留一行
    if (!state.supMap.length) { state.supMap = [{ sup: '', relations: [] }]; saveSupMap(); }
    var supOpts = opts.sups.map(function (s) { return '<option value="' + esc(s) + '">'; }).join('');
    var relOpts = opts.rels.map(function (s) { return '<option value="' + esc(s) + '">'; }).join('');
    var dl = '<datalist id="supList">' + supOpts + '</datalist><datalist id="relList">' + relOpts + '</datalist>';
    var h = dl;
    state.supMap.forEach(function (m, i) {
      h += '<div class="sup-row">' +
        '<input class="sup-name" data-i="' + i + '" list="supList" placeholder="供应商（从花名册选或输入）" value="' + esc(m.sup) + '">' +
        '<input class="sup-rel" data-i="' + i + '" list="relList" placeholder="允许的用工关系，多个用 / 分隔" value="' + esc((m.relations || []).join('/')) + '">' +
        '<button class="btn-mini sup-del" data-i="' + i + '" title="删除这一行"' + (state.supMap.length <= 1 ? ' disabled' : '') + '>删除</button></div>';
    });
    h += '<button class="btn btn-line btn-sm" id="btnSupAdd">+ 增加供应商映射</button>';
    h += '<div class="global-hint" style="margin-top:12px;margin-bottom:0">' +
      '不同供应商允许的用工关系不同，请至少填一行。供应商和用工关系可从花名册解析出的下拉里选（也可手动输入）；' +
      '多个用工关系用 / 分隔。没覆盖到的供应商，其员工会因「供应商未在标准映射中」被列为异常。设置自动保存，下次打开还在。</div>';
    box.innerHTML = h;
    $$('.sup-name', box).forEach(function (el) {
      el.addEventListener('change', function () { state.supMap[+el.dataset.i].sup = trim(el.value); saveSupMap(); refreshFaults(); });
    });
    $$('.sup-rel', box).forEach(function (el) {
      el.addEventListener('change', function () {
        state.supMap[+el.dataset.i].relations = trim(el.value).split(/[\/、,，]/).map(trim).filter(Boolean);
        saveSupMap(); refreshFaults();
      });
    });
    $$('.sup-del', box).forEach(function (b) {
      b.addEventListener('click', function () {
        if (state.supMap.length <= 1) return;
        state.supMap.splice(+b.dataset.i, 1); saveSupMap(); renderSupMap();
      });
    });
    var add = $('#btnSupAdd');
    if (add) add.addEventListener('click', function () { state.supMap.push({ sup: '', relations: [] }); saveSupMap(); renderSupMap(); });
  }

  function renderAll() {
    var st = computeStats();
    var hint = $('#rosterGlobalHint');
    if (hint) {
      hint.textContent = state.roster
        ? '当前花名册：' + state.roster.name + '（' + state.roster.rows.length + ' 人）· 已作为全局默认，其他模块没传花名册时自动使用'
        : '还没上传花名册。如果其他模块没有上传自己的花名册，将默认使用这里上传的花名册。';
      hint.className = 'global-hint' + (state.roster ? ' ok' : '');
    }
    var fbox = $('#rosterFile');
    if (fbox) {
      fbox.innerHTML = state.roster
        ? '<div class="file-item ok"><span class="fi-dot"></span><span class="fi-name">' + esc(state.roster.name) + '</span><span class="fi-info">识别到 ' + state.roster.rows.length + ' 人</span><button class="btn-mini" id="btnRosterRemove">移除</button></div>'
        : '';
      var rm = $('#btnRosterRemove');
      if (rm) rm.addEventListener('click', function () { state.roster = null; state.wb = null; saveGlobal(); renderAll(); toast('已移除花名册（其他模块的全局默认也一并清空）', 'ok'); });
    }
    renderStats(st);
    renderFaults(computeFaults(st.now, st.cutoff));
    renderInsList(computeInsList());
    renderSupMap();
    var only = $('#onlyActiveChk');
    if (only) only.checked = !!state.showOnlyActive;
  }

  /* ---------------- 上传处理 ---------------- */
  function handleRoster(fileList) {
    var f = (fileList || [])[0];
    if (!f) return;
    if (!/\.(xlsx|xls|xlsm|csv)$/i.test(f.name)) { toast('不支持的文件类型：' + f.name, 'warn'); return; }
    var fr = new FileReader();
    fr.onload = function () {
      var wb;
      try { wb = XLSX.read(new Uint8Array(fr.result), { type: 'array', cellDates: true }); }
      catch (e) { toast('花名册解析失败：' + e.message, 'warn'); return; }
      var parsed = parseRoster(wb, f.name);
      if (parsed.error) { toast(parsed.error, 'warn'); return; }
      parsed.buffer = fr.result;
      state.roster = parsed;
      state.wb = wb;
      saveGlobal();
      renderAll();
      toast('花名册已识别：' + parsed.rows.length + ' 人', 'ok');
    };
    fr.readAsArrayBuffer(f);
  }

  function exportFaults() {
    var st = computeStats();
    var res = computeFaults(st.now, st.cutoff);
    if (!res.faults.length) { toast('当前没有信息异常可导出', 'warn'); return; }
    var header = ['工号', '姓名', '状态', '职位名称', '工种', '最新所属组织名称(调度中心)', '战图项目名称', '供应商', '用工关系', '购买保险', '保险险种', '手机号码', '联系电话', '入职来源', '身份证地址', '现居住地', '通信地址', '异常原因'];
    var rows = res.faults.map(function (f) {
      return [f.id, f.name, f.status, f.pos, f.gongzhong, f.org, f.project, f.sup, f.relation, f.ins, f.insTypes,
        f.mobile, f.tel, f.source, f.idaddr, f.live, f.mail, f.reason];
    });
    var sheets = [{
      name: '信息问题异常明细', header: header, rows: rows,
      cols: [14, 10, 8, 14, 12, 20, 20, 14, 14, 10, 40, 15, 15, 16, 32, 18, 18, 60],
      headerStyle: 7, dataStyle: 2, freeze: { x: 0, y: 1 }, autoFilter: true, rowHeight: 26
    }];
    var btn = $('#btnFaultExport');
    if (btn) { btn.disabled = true; btn.textContent = '导出中…'; }
    W.build({ zipImpl: Z, sheets: sheets }).then(function (bytes) {
      var n = new Date();
      var stamp = '' + n.getFullYear() + pad2(n.getMonth() + 1) + pad2(n.getDate()) + pad2(n.getHours()) + pad2(n.getMinutes());
      var a = document.createElement('a');
      var url = URL.createObjectURL(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      a.href = url; a.download = '信息问题异常明细-' + stamp + '.xlsx';
      document.body.appendChild(a); a.click();
      setTimeout(function () { document.body.removeChild(a); URL.revokeObjectURL(url); }, 300);
      toast('已导出 ' + res.faults.length + ' 条异常', 'ok');
    }).catch(function (e) { toast('导出失败：' + e.message, 'warn'); console.error(e); })
      .then(function () { if (btn) { btn.disabled = false; btn.textContent = '导出异常明细'; } });
  }

  function bind() {
    var drop = $('#rosterDrop'), picker = $('#rosterPicker');
    if (drop && picker) {
      drop.addEventListener('click', function (e) { if (e.target === drop || !e.target.closest('input')) picker.click(); });
      picker.addEventListener('change', function () { handleRoster(picker.files); picker.value = ''; });
      ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('drag'); }); });
      ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('drag'); }); });
      drop.addEventListener('drop', function (e) { if (e.dataTransfer && e.dataTransfer.files) handleRoster(e.dataTransfer.files); });
    }
    var exp = $('#btnFaultExport'); if (exp) exp.addEventListener('click', exportFaults);
    var iexp = $('#btnInsExport'); if (iexp) iexp.addEventListener('click', exportInsList);
    var only = $('#onlyActiveChk');
    if (only) only.addEventListener('change', function () { state.showOnlyActive = !!only.checked; renderAll(); });
  }

  /* 全局花名册对外接口：其他模块在没传花名册时调用 */
  function currentGlobal() { return state.roster || loadGlobal(); }
  window.GlobalRoster = {
    get: function () {
      var g = currentGlobal();
      if (!g || !g.rows || !g.rows.length) return null;
      // 转成 IdleCore / AttCore 风格的行（code/name/city/project/hire/leave/dept）供其他模块使用
      var rows = g.rows.map(function (r) {
        return {
          code: r.id, id: r.id, name: r.name, city: r.org || '', project: r.project || '',
          dept: r.org || '', sup: r.sup || '', status: r.status || '',
          hire: r.join, join: r.join, leave: r.leave, end: r.leave, pos: r.pos || ''
        };
      });
      return { name: g.name || '全局花名册', headers: g.headers || [], rows: rows, raw: g.rows };
    },
    // 返回原始 workbook（各模块用自己的解析器重新解析，保证字段映射一致）
    getWorkbook: function () {
      var g = currentGlobal();
      if (!g) return null;
      if (state.roster && state.wb) return state.wb;
      if (g.wb) return g.wb;
      // 刷新后的花名册只存了紧凑数组，这里才按需重建 workbook（首页打开时不做）
      if (g.payload) {
        try {
          g.wb = rebuildFromPayload(g.payload);
          if (state.roster === g) state.wb = g.wb;
          return g.wb;
        } catch (e) { }
      }
      try {
        if (g.buffer) return XLSX.read(new Uint8Array(g.buffer), { type: 'array', cellDates: true });
      } catch (e) { }
      return null;
    },
    getName: function () { var g = currentGlobal(); return g ? (g.name || '全局花名册') : ''; },
    has: function () { var g = currentGlobal(); return !!(g && g.rows && g.rows.length); },
    refresh: function () {
      // 通知已打开的其他模块刷新（若它们实现了 onGlobalRoster）
      if (window.IdleApp && window.IdleApp.onGlobalRoster) window.IdleApp.onGlobalRoster();
      if (window.AttApp && window.AttApp.onGlobalRoster) window.AttApp.onGlobalRoster();
      if (window.RenApp && window.RenApp.onGlobalRoster) window.RenApp.onGlobalRoster();
    }
  };

  document.addEventListener('DOMContentLoaded', function () {
    if (!$('#viewRoster')) return;
    state.supMap = loadSupMap();
    var g = loadGlobal();
    if (g && g.rows) state.roster = g;
    bind();
    // 渲染统一交给 app.js 的 switchView('roster') → onShow()，
    // 否则首页会重复跑一遍统计/异常/重构 DOM，这是打开慢的主要原因。
  });
  window.RosterApp = { onShow: function () {
    state.supMap = loadSupMap();
    var g = loadGlobal();
    if (g && g.rows && (!state.roster || state.roster !== g)) state.roster = g;
    renderAll();
  } };
})();
