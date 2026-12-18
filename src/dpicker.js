/* dpicker.js — 方案 A（清新胶囊）自绘日期选择器，全工具共用
 * 用法：DPicker.create(hostEl, { mode:'range'|'single', start, end, value, ids:{...}, onChange });
 * 返回实例 { el, get(), set(s,e), close() }；不依赖任何其他脚本。
 */
(function () {
  'use strict';

  function pad(n) { return n < 10 ? '0' + n : '' + n; }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
    });
  }
  function fmtYmd(y, m, d) { return y + '-' + pad(m) + '-' + pad(d); }
  function parseYmd(s) {
    var m = String(s || '').match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    return m ? { y: +m[1], m: +m[2], d: +m[3] } : null;
  }
  function todayStr() {
    var d = new Date();
    return fmtYmd(d.getFullYear(), d.getMonth() + 1, d.getDate());
  }

  var ICON_CAL = '<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><rect x="3.5" y="5" width="17" height="15.5" rx="3"></rect><path d="M8 3v4M16 3v4M3.5 10h17"></path></svg>';
  var ICON_CARET = '<svg width="12" height="12" viewBox="0 0 12 12" fill="none"><path d="M2.5 4.5L6 8l3.5-3.5" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  var ICON_PREV = '<svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M8.5 3L4.5 7l4 4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  var ICON_NEXT = '<svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M5.5 3l4 4-4 4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';

  var openInst = null;      // 同时只允许弹出一个
  var docBound = false;

  function docDown(e) {
    if (openInst && openInst.isOpen() && !openInst.el.contains(e.target)) openInst.close();
  }
  function docKey(e) {
    if (e.key === 'Escape' && openInst && openInst.isOpen()) openInst.close();
  }
  function bindDoc() {
    if (docBound) return;
    docBound = true;
    document.addEventListener('mousedown', docDown, true);
    document.addEventListener('keydown', docKey, true);
  }

  function create(host, opts) {
    opts = opts || {};
    var mode = opts.mode === 'single' ? 'single' : 'range';
    var ids = opts.ids || {};
    var s = '', e = '';
    if (mode === 'single') {
      s = opts.value || opts.start || '';
      e = s;
    } else {
      s = opts.start || '';
      e = opts.end || '';
      if (s && e && e < s) { var t = s; s = e; e = t; }
    }
    var onChange = typeof opts.onChange === 'function' ? opts.onChange : function () { };
    var placeholder = opts.placeholder || (mode === 'single' ? '选择日期' : '开始日期');
    var st = { y: 0, m: 0, picking: null, open: false };

    var root = document.createElement('div');
    root.className = 'dp' + (opts.skin === 'b' ? ' skin-b' : opts.skin === 'c' ? ' skin-c' : '') + (mode === 'single' ? ' dp-single' : '');
    if (ids.root) root.id = ids.root;

    var fieldId = ids.field || '';
    var popId = ids.pop || '';
    var startId = ids.start || '';
    var endId = ids.end || '';
    function idAttr(v) { return v ? ' id="' + esc(v) + '"' : ''; }

    root.innerHTML =
      '<div class="dp-field"' + idAttr(fieldId) + ' role="button" tabindex="0">' +
      '<span class="dp-cal">' + ICON_CAL + '</span>' +
      '<span class="dp-dates"><span class="dp-start"' + idAttr(startId) + '></span>' +
      (mode === 'range' ? '<span class="dp-dash">→</span><span class="dp-end"' + idAttr(endId) + '></span>' : '') +
      '</span>' +
      '<span class="dp-caret">' + ICON_CARET + '</span>' +
      '</div>' +
      '<div class="dp-pop"' + idAttr(popId) + '></div>';

    var field = root.querySelector('.dp-field');
    var pop = root.querySelector('.dp-pop');
    var startTxt = root.querySelector('.dp-start');
    var endTxt = mode === 'range' ? root.querySelector('.dp-end') : null;

    function paintField() {
      if (mode === 'single') {
        startTxt.textContent = s || placeholder;
        startTxt.classList.toggle('ph', !s);
      } else {
        startTxt.textContent = s || placeholder;
        endTxt.textContent = e || '结束日期';
        startTxt.classList.toggle('ph', !s);
        endTxt.classList.toggle('ph', !e);
      }
    }

    function calHtml() {
      var y = st.y, m = st.m;
      var curS = st.picking || s, curE = st.picking || (mode === 'single' ? s : e);
      if (mode === 'single') curE = curS = st.picking || s;
      if (st.picking && mode === 'range') { curS = st.picking; curE = st.picking; }
      var today = todayStr();
      var offset = (new Date(y, m - 1, 1).getDay() + 6) % 7;   // 周一起始
      var days = new Date(y, m, 0).getDate();
      var h = '<div class="dp-head">' +
        '<button type="button" class="dp-nav" data-nav="-1" title="上个月">' + ICON_PREV + '</button>' +
        '<div class="dp-title">' + y + '年' + m + '月</div>' +
        '<button type="button" class="dp-nav" data-nav="1" title="下个月">' + ICON_NEXT + '</button>' +
        '</div>' +
        '<div class="dp-week"><span>一</span><span>二</span><span>三</span><span>四</span><span>五</span><span>六</span><span>日</span></div>' +
        '<div class="dp-grid">';
      var i;
      for (i = 0; i < offset; i++) h += '<span class="dp-empty"></span>';
      for (i = 1; i <= days; i++) {
        var ds = fmtYmd(y, m, i);
        var cls = 'dp-day';
        if (ds === curS || (mode === 'range' && ds === curE)) cls += ' se';
        else if (mode === 'range' && ds > curS && ds < curE) cls += ' in';
        if (ds === today) cls += ' today';
        h += '<button type="button" class="' + cls + '" data-day="' + ds + '">' + i + '</button>';
      }
      h += '</div><div class="dp-foot">';
      if (mode === 'range') {
        h += '<button type="button" class="dp-preset" data-preset="this">本月</button>' +
          '<button type="button" class="dp-preset" data-preset="last">上月</button>';
      } else {
        h += '<button type="button" class="dp-preset" data-preset="today">今天</button>';
      }
      h += '</div>';
      return h;
    }

    function close() {
      root.classList.remove('open');
      st.open = false;
      st.picking = null;
      paintField();
      if (openInst === inst) openInst = null;
    }

    function apply(ns, ne) {
      if (mode === 'single') {
        s = ns; e = ns;
      } else {
        if (ne < ns) { var t = ns; ns = ne; ne = t; }
        s = ns; e = ne;
      }
      st.picking = null;
      paintField();
      close();
      onChange(s, e);
    }

    function open() {
      if (openInst && openInst !== inst) openInst.close();
      var p = parseYmd(s) || parseYmd(todayStr());
      st.y = p.y; st.m = p.m;
      st.picking = null;
      st.open = true;
      root.classList.add('open');
      pop.innerHTML = calHtml();
      bindDoc();
      openInst = inst;
    }

    field.addEventListener('click', function () {
      if (st.open) close(); else open();
    });
    field.addEventListener('keydown', function (ev) {
      if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); field.click(); }
    });

    pop.addEventListener('click', function (ev) {
      var t = ev.target && ev.target.closest ? ev.target.closest('button') : null;
      if (!t) return;
      if (t.dataset.nav) {
        var ny = st.y, nm = st.m + Number(t.dataset.nav);
        if (nm < 1) { nm = 12; ny--; } else if (nm > 12) { nm = 1; ny++; }
        st.y = ny; st.m = nm;
        pop.innerHTML = calHtml();
        return;
      }
      if (t.dataset.preset) {
        var now = new Date();
        if (t.dataset.preset === 'today') {
          apply(todayStr(), todayStr());
        } else if (t.dataset.preset === 'this') {
          apply(fmtYmd(now.getFullYear(), now.getMonth() + 1, 1), todayStr());
        } else {
          var ly = now.getFullYear(), lm = now.getMonth();      // 上月（getMonth 0 基）
          if (lm < 1) { lm = 12; ly--; }
          apply(fmtYmd(ly, lm, 1), fmtYmd(ly, lm, new Date(ly, lm, 0).getDate()));
        }
        return;
      }
      if (t.dataset.day) {
        var d = t.dataset.day;
        if (mode === 'single') { apply(d, d); return; }
        if (!st.picking) {
          st.picking = d;
          pop.innerHTML = calHtml();
          startTxt.textContent = d;
          if (endTxt) endTxt.textContent = d;
        } else {
          apply(st.picking, d);
        }
      }
    });

    var inst = {
      el: root,
      mode: mode,
      isOpen: function () { return st.open; },
      get: function () { return { start: s, end: e }; },
      set: function (ns, ne) {
        if (mode === 'single') { s = ns || ''; e = s; }
        else { s = ns || ''; e = ne || ''; }
        paintField();
      },
      close: close,
      open: open
    };

    if (host) {
      host.innerHTML = '';
      host.appendChild(root);
    }
    paintField();
    return inst;
  }

  window.DPicker = { create: create };

  /* ---------------- 通用 datalist 下拉：点击整个输入框即可展开 ----------------
   * 原生 <input list> 只有点右侧小箭头才展开，且箭头经常点不动。
   * 这里用事件委托接管所有 input[list]：点输入框任意位置弹出自定义列表，
   * 选完写回并触发 change（原有 change 监听照常工作），也保留手动输入。
   */
  var dlistPop = null, dlistInput = null;
  function ensureDlistPop() {
    if (dlistPop) return dlistPop;
    dlistPop = document.createElement('div');
    dlistPop.className = 'dlist-pop';
    document.body.appendChild(dlistPop);
    dlistPop.addEventListener('mousedown', function (e) {
      var o = e.target.closest ? e.target.closest('.dlist-opt') : null;
      if (!o || !dlistInput) return;
      e.preventDefault();
      var inp = dlistInput;
      inp.value = o.getAttribute('data-val') || o.textContent;
      closeDlist();
      inp.dispatchEvent(new Event('change', { bubbles: true }));
      inp.focus();
    });
    return dlistPop;
  }
  function closeDlist() {
    if (dlistPop) { dlistPop.style.display = 'none'; dlistPop.innerHTML = ''; }
    dlistInput = null;
  }
  function filterDlist(q) {
    if (!dlistPop) return;
    q = String(q || '').trim().toLowerCase();
    var any = false;
    Array.prototype.forEach.call(dlistPop.querySelectorAll('.dlist-opt'), function (o) {
      var show = !q || (o.getAttribute('data-val') || '').toLowerCase().indexOf(q) >= 0;
      o.style.display = show ? '' : 'none';
      if (show) any = true;
    });
    var empty = dlistPop.querySelector('.dlist-empty');
    if (empty) empty.style.display = any ? 'none' : '';
  }
  function openDlist(input) {
    var dl = document.getElementById(input.getAttribute('list'));
    if (!dl) return;
    var vals = Array.prototype.map.call(dl.querySelectorAll('option'), function (o) { return o.value || o.textContent; })
      .filter(function (v, i, a) { return v && a.indexOf(v) === i; });
    if (!vals.length) return;
    var pop = ensureDlistPop();
    dlistInput = input;
    var rect = input.getBoundingClientRect();
    pop.innerHTML = vals.map(function (v) {
      var s = String(v);
      return '<div class="dlist-opt" data-val="' + s.replace(/"/g, '&quot;') + '">' + s.replace(/</g, '&lt;') + '</div>';
    }).join('') + '<div class="dlist-empty" style="display:none">无匹配项</div>';
    pop.style.display = 'block';
    pop.style.left = rect.left + 'px';
    pop.style.top = (rect.bottom + 2) + 'px';
    pop.style.width = Math.max(rect.width, 180) + 'px';
    filterDlist(input.value);
    Array.prototype.forEach.call(pop.querySelectorAll('.dlist-opt'), function (o) {
      if (o.getAttribute('data-val') === input.value) o.classList.add('on');
    });
  }
  document.addEventListener('click', function (e) {
    var inp = (e.target && e.target.closest) ? e.target.closest('input[list]') : null;
    if (inp) {
      if (dlistInput === inp && dlistPop && dlistPop.style.display === 'block') { closeDlist(); return; }
      openDlist(inp);
      return;
    }
    if (dlistPop && dlistPop.style.display === 'block' && !(e.target.closest && e.target.closest('.dlist-pop'))) closeDlist();
  }, true);
  document.addEventListener('input', function (e) {
    if (e.target && e.target.matches && e.target.matches('input[list]') && dlistInput === e.target) filterDlist(e.target.value);
  }, true);
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') closeDlist(); });
  window.addEventListener('scroll', closeDlist, true);
  window.addEventListener('resize', closeDlist);
  window.DList = { close: closeDlist, open: openDlist };
})();
