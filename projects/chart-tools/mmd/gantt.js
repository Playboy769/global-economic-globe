/* gantt-chart ⇄ Mermaid gantt
 *
 * 日期：工具接受 2026-Q3／2026-08／2026／2026-08-09，Mermaid 只吃 YYYY-MM-DD，
 *       一律換成「該期間第一天」（跟原生引擎把結束日當成期間起點的算法一致）。
 *       原始寫法存在 %% ct-dates 註解，回填時日期沒變就還原成原本的季度寫法。
 * 顏色：Mermaid gantt 沒有逐項顏色，用 themeCSS 依任務 id 上色
 *       （Mermaid 會把 rect id 寫成「<svg id>-<任務 id>」，所以選擇器用 [id$="-ctN"]）。
 * 參考線：用 Mermaid 11 的 vert 任務。 */
(function () {
  'use strict';

  function dim(y, m) { return new Date(y, m, 0).getDate(); }
  /* 工具的日期字串 → YYYY-MM-DD；看不懂回傳 null */
  function toIso(s) {
    s = String(s == null ? '' : s).trim();
    var m;
    if (!s) return null;
    if ((m = s.match(/^(\d{4})-?Q([1-4])$/i))) return m[1] + '-' + pad((+m[2] - 1) * 3 + 1) + '-01';
    if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/))) {
      if (+m[2] < 1 || +m[2] > 12 || +m[3] < 1 || +m[3] > dim(+m[1], +m[2])) return null;
      return m[1] + '-' + pad(m[2]) + '-' + pad(m[3]);
    }
    if ((m = s.match(/^(\d{4})-(\d{1,2})$/))) return (+m[2] >= 1 && +m[2] <= 12) ? m[1] + '-' + pad(m[2]) + '-01' : null;
    if ((m = s.match(/^(\d{4})$/))) return m[1] + '-01-01';
    return null;
  }
  function pad(n) { n = String(+n); return n.length < 2 ? '0' + n : n; }
  function safe(s) { return String(s || '').replace(/[:;#\n]/g, ' ').trim() || '（未命名）'; }

  function toMermaid(st) {
    var css = [], lines = [], dates = {};
    var items = st.items.map(function (it, i) { return { it: it, id: 'ct' + (i + 1) }; });
    lines.push(CTM.metaLine('extra', { caption: st.caption, scale: st.scale, rowH: st.rowH, opts: st.opts }));
    lines.push('gantt');
    if (st.title) lines.push('  title ' + safe(st.title));
    lines.push('  dateFormat YYYY-MM-DD');
    lines.push('  axisFormat ' + (st.scale === 'year' ? '%Y' : '%Y-%m'));
    lines.push('  tickInterval ' + (st.scale === 'year' ? '12month' : st.scale === 'quarter' ? '3month' : '1month'));
    lines.push('  todayMarker off');   // 「今天」由使用者自己加參考線，不要 Mermaid 自動畫
    var groups = [], byGroup = {};
    items.forEach(function (x) {
      var g = st.opts.group ? (x.it.group || '') : '';
      if (!(g in byGroup)) { byGroup[g] = []; groups.push(g); }
      byGroup[g].push(x);
    });
    groups.forEach(function (g) {
      if (groups.length > 1 || g) lines.push('  section ' + safe(g || '其他'));
      byGroup[g].forEach(function (x) {
        var it = x.it, a = toIso(it.start), b = toIso(it.end);
        if (!a) return;                                    // 起日看不懂就略過（原生引擎同樣不畫）
        dates[x.id] = [it.start, it.end];
        if (it.milestone) {
          lines.push('    ' + safe(it.name) + ' :milestone, ' + x.id + ', ' + a + ', 0d');
          css.push('[id$="-' + x.id + '"]{fill:' + it.color + ';stroke:' + it.color + ';}');
        } else {
          if (!b || b <= a) return;
          lines.push('    ' + safe(it.name) + ' :' + x.id + ', ' + a + ', ' + b);
          css.push('[id$="-' + x.id + '"]{fill:' + it.color + ';stroke:' + it.color + ';}');
        }
      });
    });
    st.markers.forEach(function (mk, i) {
      var d = toIso(mk.date);
      if (!d) return;
      var id = 'cv' + (i + 1);
      dates[id] = [mk.date];
      lines.push('  ' + safe(mk.label) + ' :vert, ' + id + ', ' + d + ', 0d');
      css.push('[id$="-' + id + '"]{fill:' + mk.color + ';stroke:' + mk.color + ';}');
    });
    lines.splice(1, 0, CTM.metaLine('dates', dates));
    return CTM.compose({
      themeCSS: css.join(' '),
      gantt: { barHeight: Math.round(st.rowH * 0.65), barGap: Math.round(st.rowH * 0.35), fontSize: 12,
               sectionFontSize: 13, useWidth: 900 }
    }, lines.join('\n'));
  }

  function fromMermaid(text, cur) {
    var lines = CTM.bodyLines(text), meta = CTM.readMeta(text);
    var extra = meta.extra || {}, dates = meta.dates || {};
    if (!lines.length || !/^\s*gantt\b/.test(lines[0])) throw new Error('第一行要是 gantt');
    var css = String(CTM.split(text).config.themeCSS || ''), colors = {}, m;
    var re = /\[id\$="-([\w-]+)"\]\s*\{\s*fill:\s*([^;}]+)/g;
    while ((m = re.exec(css))) colors[m[1]] = m[2].trim();

    var prevItem = {}, prevMark = {};
    cur.items.forEach(function (it) { prevItem[it.name] = it; });
    cur.markers.forEach(function (mk) { prevMark[mk.label] = mk; });

    function back(id, idx, iso) {
      // 原始寫法換算後跟 Mermaid 裡的日期一樣，就還原原始寫法（例如 2026-Q3）
      var orig = dates[id] && dates[id][idx];
      return orig && toIso(orig) === iso ? orig : iso;
    }

    var st = { title: '', items: [], markers: [], group: '' };
    var section = '';
    lines.slice(1).forEach(function (l) {
      var t = l.trim();
      if ((m = t.match(/^title\s+(.*)$/))) { st.title = m[1].trim(); return; }
      if (/^(dateFormat|axisFormat|tickInterval|todayMarker|excludes|includes|weekday|inclusiveEndDates|topAxis|displayMode)\b/.test(t)) return;
      if ((m = t.match(/^section\s+(.*)$/))) { section = m[1].trim(); return; }
      if (!(m = t.match(/^(.*?)\s*:\s*(.*)$/))) throw new Error('看不懂這一行：' + t);
      var name = m[1].trim(), parts = m[2].split(',').map(function (x) { return x.trim(); });
      var tags = [];
      while (parts.length && /^(milestone|vert|done|active|crit)$/.test(parts[0])) tags.push(parts.shift());
      var id = (parts.length >= 3 || (parts.length === 2 && !/^\d{4}-/.test(parts[0]))) ? parts.shift() : '';
      var a = parts[0], b = parts[1] || '';
      if (!/^\d{4}-\d{2}-\d{2}$/.test(a || '')) throw new Error('「' + name + '」的起始日要寫成 YYYY-MM-DD');
      if (tags.indexOf('vert') >= 0) {
        var pm = prevMark[name];
        st.markers.push({ label: name, date: back(id, 0, a), color: colors[id] || (pm && pm.color) || '#111111' });
        return;
      }
      var ms = tags.indexOf('milestone') >= 0;
      if (!ms && !/^\d{4}-\d{2}-\d{2}$/.test(b)) throw new Error('「' + name + '」的結束日要寫成 YYYY-MM-DD（不支援 30d 這類工期寫法）');
      var pi = prevItem[name];
      st.items.push({
        name: name, group: section, milestone: ms,
        start: back(id, 0, a), end: ms ? (pi ? pi.end : '') : back(id, 1, b),
        color: colors[id] || (pi && pi.color) || ''
      });
    });
    CTM.assignColors(st.items, function (it) { return it.color; });
    var opts = {}; for (var k in cur.opts) opts[k] = cur.opts[k];
    if (extra.opts) for (var k2 in extra.opts) opts[k2] = extra.opts[k2];
    opts.group = st.items.some(function (it) { return it.group; }) ? true : opts.group;
    return {
      title: st.title, caption: extra.caption != null ? extra.caption : cur.caption,
      scale: extra.scale || cur.scale, rowH: extra.rowH || cur.rowH,
      items: st.items, markers: st.markers, opts: opts
    };
  }

  CTM.adapters = CTM.adapters || {};
  CTM.adapters.gantt = {
    toMermaid: toMermaid,
    fromMermaid: fromMermaid,
    check: function (st) { return st.items.length ? null : '沒有任何項目'; },
    warn: function (st) {
      var w = [];
      if (st.opts.dur) w.push('工期文字');
      if (st.items.some(function (it) { return !toIso(it.start) || (!it.milestone && !toIso(it.end)); }))
        w.push('日期看不懂的項目（已略過）');
      return w.length ? 'Mermaid gantt 不支援「' + w.join('、') + '」。' : null;
    }
  };
})();
