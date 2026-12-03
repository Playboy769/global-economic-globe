/* bar-chart／line-chart ⇄ Mermaid xychart-beta
 *
 * Mermaid xychart 的限制（11.17 實測）：
 *   - 多組 bar 會「疊在同一個位置互相遮住」，不會並排也不會堆疊 → 長條圖只支援單一系列
 *   - 只有一條 y 軸 → 折線圖有右軸系列時不支援
 *   - 數值不能留空 → 折線缺值無法斷線（不支援）；長條缺值以 0 呈現
 *   - 沒有格線、資料點標記、副標題（格線與標記是裝飾性的，不另外警告）
 * 圖例（showLegend）與數值標籤（showDataLabel）有支援。 */
(function () {
  'use strict';

  /* "[a, "b c", 3]" → ['a','b c','3']；尊重引號內的逗號 */
  function parseList(s) {
    s = String(s || '').trim();
    var m = s.match(/^\[([\s\S]*)\]$/);
    if (!m) throw new Error('應該是 [ … ] 清單：' + s);
    var out = [], cur = '', inQ = false, inner = m[1];
    for (var i = 0; i < inner.length; i++) {
      var ch = inner.charAt(i);
      if (ch === '"') { inQ = !inQ; cur += ch; continue; }
      if (ch === ',' && !inQ) { out.push(cur.trim()); cur = ''; continue; }
      cur += ch;
    }
    if (cur.trim() !== '' || out.length) out.push(cur.trim());
    return out.map(CTM.unq);
  }
  function listOut(arr, quote) {
    return '[' + arr.map(function (v) { return quote ? CTM.q(v) : v; }).join(', ') + ']';
  }

  /* 共用的 xychart 文字解析 */
  function parseXy(text) {
    var lines = CTM.bodyLines(text);
    if (!lines.length || !/^\s*xychart(-beta)?\b/.test(lines[0])) throw new Error('第一行要是 xychart-beta');
    var r = { horizontal: /\bhorizontal\b/.test(lines[0]), title: '', cats: null, yTitle: '', series: [] };
    lines.slice(1).forEach(function (l) {
      var t = l.trim(), m;
      if ((m = t.match(/^title\s+(.*)$/))) { r.title = CTM.unq(m[1]); return; }
      if ((m = t.match(/^x-axis\s+(?:("[^"]*"|[^\[\s]+)\s+)?(\[.*\])\s*$/))) { r.cats = parseList(m[2]); return; }
      if ((m = t.match(/^x-axis\b/))) throw new Error('x-axis 要用類別清單，例如 x-axis ["Q1", "Q2"]');
      if ((m = t.match(/^y-axis\s*("[^"]*"|[^\s"]+)?/))) {
        if (m[1] && !/^-?[\d.]+$/.test(m[1])) r.yTitle = CTM.unq(m[1]);
        return;
      }
      if ((m = t.match(/^(bar|line)\s+(?:("[^"]*"|[^\[\s]+)\s+)?(\[.*\])\s*$/))) {
        r.series.push({ type: m[1], name: m[2] ? CTM.unq(m[2]) : '', values: parseList(m[3]).map(CTM.num) });
        return;
      }
      throw new Error('看不懂這一行：' + t);
    });
    if (!r.cats) throw new Error('缺少 x-axis 類別清單');
    if (!r.series.length) throw new Error('至少要有一個 bar 或 line 系列');
    return r;
  }

  function palette(text) {
    var tv = (CTM.split(text).config.themeVariables || {});
    var p = tv.xyChart && tv.xyChart.plotColorPalette;
    return p ? String(p).split(',').map(function (c) { return c.trim(); }) : [];
  }

  function xyConfig(colors, opts) {
    return {
      themeVariables: {
        xyChart: {
          backgroundColor: '#ffffff', titleColor: '#15181a',
          xAxisLabelColor: '#333333', xAxisTitleColor: '#333333', xAxisLineColor: '#9ca3af', xAxisTickColor: '#9ca3af',
          yAxisLabelColor: '#333333', yAxisTitleColor: '#333333', yAxisLineColor: '#9ca3af', yAxisTickColor: '#9ca3af',
          plotColorPalette: colors.join(', ')
        }
      },
      xyChart: { width: 900, height: 460, showDataLabel: !!opts.values, showLegend: !!opts.legend,
                 titleFontSize: 18 }
    };
  }

  /* 回填顏色：手改過 palette 才採用，否則沿用同名系列原色 */
  function colorsBack(series, text, cur, genFn) {
    var pal = palette(text), gen = palette(genFn(cur)), prev = {};
    cur.series.forEach(function (s) { prev[s.name] = s.color; });
    CTM.assignColors(series, function (s, i) {
      return (pal[i] && pal[i] !== gen[i]) ? pal[i] : (prev[s.name] || pal[i]);
    });
  }

  CTM.adapters = CTM.adapters || {};

  /* ---------------- 長條圖 ---------------- */
  var bar = {
    check: function (st) {
      if (st.series.length > 1) return '多組長條（Mermaid 會把各系列疊在同一位置互相遮住，無法並排或堆疊）';
      if (!st.categories.length) return '沒有類別';
      return null;
    },
    warn: function (st) {
      var w = [];
      if (st.subtitle) w.push('副標題');
      if (st.series.some(function (s) { return s.values.some(function (v) { return v === null; }); })) w.push('缺值（以 0 呈現）');
      return w.length ? 'Mermaid xychart 不支援「' + w.join('、') + '」。' : null;
    },
    toMermaid: function (st) {
      var s = st.series[0] || { name: '', values: [], color: CT.paletteAt(0) };
      var cats = st.categories.slice(), vals = cats.map(function (_, i) { var v = s.values[i]; return v == null ? 0 : v; });
      if (st.opts.sort) {
        var idx = cats.map(function (_, i) { return i; }).sort(function (a, b) { return vals[b] - vals[a]; });
        cats = idx.map(function (i) { return cats[i]; }); vals = idx.map(function (i) { return vals[i]; });
      }
      var sc = CT.axisScale(vals, 5, true);
      var lines = [CTM.metaLine('extra', { subtitle: st.subtitle, caption: st.caption, mode: st.mode, opts: st.opts })];
      lines.push('xychart-beta' + (st.orient === 'h' ? ' horizontal' : ''));
      if (st.title) lines.push('  title ' + CTM.q(st.title));
      lines.push('  x-axis ' + listOut(cats, true));
      lines.push('  y-axis ' + CTM.q(st.unit || '') + ' ' + sc.min + ' --> ' + sc.max);
      lines.push('  bar ' + CTM.q(s.name) + ' ' + listOut(vals));
      return CTM.compose(xyConfig([s.color], st.opts), lines.join('\n'));
    },
    fromMermaid: function (text, cur) {
      var r = parseXy(text), meta = CTM.readMeta(text).extra || {};
      var bars = r.series.filter(function (s) { return s.type === 'bar'; });
      if (!bars.length) throw new Error('長條圖至少要有一個 bar 系列');
      var series = bars.map(function (s, i) {
        return { name: s.name || ('系列' + (i + 1)), values: r.cats.map(function (_, j) { return s.values[j] == null ? null : s.values[j]; }) };
      });
      colorsBack(series, text, cur, bar.toMermaid);
      var opts = {}; for (var k in cur.opts) opts[k] = cur.opts[k];
      if (meta.opts) for (var k2 in meta.opts) opts[k2] = meta.opts[k2];
      var cfg = CTM.split(text).config.xyChart || {};
      if ('showDataLabel' in cfg) opts.values = !!cfg.showDataLabel;
      if ('showLegend' in cfg) opts.legend = !!cfg.showLegend;
      return {
        title: r.title, subtitle: meta.subtitle != null ? meta.subtitle : cur.subtitle,
        caption: meta.caption != null ? meta.caption : cur.caption, unit: r.yTitle,
        categories: r.cats, mode: meta.mode || cur.mode, orient: r.horizontal ? 'h' : 'v',
        opts: opts, series: series
      };
    }
  };

  /* ---------------- 折線圖 ---------------- */
  var line = {
    check: function (st) {
      if (st.series.some(function (s) { return s.axis === 'right'; })) return '右軸系列（Mermaid xychart 只有一條 y 軸）';
      if (st.series.some(function (s) {
        return st.categories.some(function (_, i) { return s.values[i] == null; });
      })) return '缺值（Mermaid 折線無法斷線）';
      if (!st.categories.length || !st.series.length) return '沒有類別或系列';
      return null;
    },
    warn: function (st) {
      var w = [];
      if (st.opts.area) w.push('面積填色');
      return w.length ? 'Mermaid xychart 不支援「' + w.join('、') + '」，以純折線呈現。' : null;
    },
    toMermaid: function (st) {
      var all = [];
      st.series.forEach(function (s) { all = all.concat(s.values.slice(0, st.categories.length)); });
      var sc = CT.axisScale(all, 5, st.opts.leftZero);
      var lines = [CTM.metaLine('extra', { caption: st.caption, rightLabel: st.rightLabel, opts: st.opts })];
      lines.push('xychart-beta');
      if (st.title) lines.push('  title ' + CTM.q(st.title));
      lines.push('  x-axis ' + listOut(st.categories, true));
      lines.push('  y-axis ' + CTM.q(st.leftLabel || '') + ' ' + sc.min + ' --> ' + sc.max);
      st.series.forEach(function (s) {
        lines.push('  line ' + CTM.q(s.name) + ' ' + listOut(st.categories.map(function (_, i) { return s.values[i]; })));
      });
      return CTM.compose(xyConfig(st.series.map(function (s) { return s.color; }),
                                  { values: st.opts.values, legend: true }), lines.join('\n'));
    },
    fromMermaid: function (text, cur) {
      var r = parseXy(text), meta = CTM.readMeta(text).extra || {};
      if (r.horizontal) throw new Error('折線圖不支援 horizontal');
      var ls = r.series.filter(function (s) { return s.type === 'line'; });
      if (!ls.length) throw new Error('折線圖至少要有一個 line 系列');
      var series = ls.map(function (s, i) {
        return { name: s.name || ('系列' + (i + 1)), axis: 'left',
                 values: r.cats.map(function (_, j) { return s.values[j] == null ? null : s.values[j]; }) };
      });
      colorsBack(series, text, cur, line.toMermaid);
      var opts = {}; for (var k in cur.opts) opts[k] = cur.opts[k];
      if (meta.opts) for (var k2 in meta.opts) opts[k2] = meta.opts[k2];
      var cfg = CTM.split(text).config.xyChart || {};
      if ('showDataLabel' in cfg) opts.values = !!cfg.showDataLabel;
      return {
        title: r.title, caption: meta.caption != null ? meta.caption : cur.caption,
        leftLabel: r.yTitle, rightLabel: meta.rightLabel != null ? meta.rightLabel : cur.rightLabel,
        categories: r.cats, opts: opts, series: series
      };
    }
  };

  CTM.adapters.bar = bar;
  CTM.adapters.line = line;
  CTM.parseList = parseList;
})();
