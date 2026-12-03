/* radar-chart ⇄ Mermaid radar-beta
 * radar-beta 只有一組共用刻度（min／max）。「各維度各自正規化」模式會先把每個維度
 * 換算成 0–100（該維度最大值＝100）再交給 Mermaid，原始數值存在 %% ct-raw 註解。
 * 顏色走 themeVariables cScale0..N。缺值以 0 呈現。 */
(function () {
  'use strict';

  function axisId(i) { return 'a' + (i + 1); }
  function curveId(i) { return 's' + (i + 1); }
  function lbl(s) { return String(s).replace(/["\n]/g, ' '); }

  function prepared(st) {
    var n = st.axes.length;
    var raw = st.series.map(function (s) {
      return st.axes.map(function (_, i) { var v = s.values[i]; return v == null ? 0 : v; });
    });
    if (st.scaleMode === 'per') {
      var mx = st.axes.map(function (_, i) {
        return Math.max.apply(null, raw.map(function (r) { return Math.abs(r[i]); }).concat([0])) || 1;
      });
      return { vals: raw.map(function (r) { return r.map(function (v, i) { return CT.round(v / mx[i] * 100, 2); }); }),
               max: 100, raw: raw };
    }
    var all = [].concat.apply([], raw);
    var max = st.maxVal != null ? st.maxVal : CT.axisScale(all.concat([0]), 5, true).max;
    return { vals: raw, max: max, raw: null, n: n };
  }

  function toMermaid(st) {
    var p = prepared(st), tv = {};
    st.series.forEach(function (s, i) { tv['cScale' + i] = s.color; });
    var lines = [CTM.metaLine('extra', { caption: st.caption, unit: st.unit, scaleMode: st.scaleMode,
                                         maxVal: st.maxVal, opts: st.opts })];
    if (p.raw) lines.push(CTM.metaLine('raw', p.raw));
    lines.push('radar-beta');
    if (st.title) lines.push('  title ' + lbl(st.title));
    lines.push('  axis ' + st.axes.map(function (a, i) { return axisId(i) + '["' + lbl(a) + '"]'; }).join(', '));
    st.series.forEach(function (s, i) {
      lines.push('  curve ' + curveId(i) + '["' + lbl(s.name) + '"]{' + p.vals[i].join(', ') + '}');
    });
    lines.push('  max ' + p.max);
    lines.push('  min 0');
    lines.push('  graticule ' + (st.opts.polyGrid ? 'polygon' : 'circle'));
    lines.push('  ticks 5');
    return CTM.compose({
      themeVariables: tv,
      radar: { width: 600, height: 600, curveOpacity: st.opts.fill ? 0.25 : 0, axisLabelFactor: 1.08,
               graticuleColor: '#d4d4d4', graticuleOpacity: st.opts.rings ? 0.6 : 0 }
    }, lines.join('\n'));
  }

  function fromMermaid(text, cur) {
    var lines = CTM.bodyLines(text), meta = CTM.readMeta(text), extra = meta.extra || {};
    if (!lines.length || !/^\s*radar(-beta)?\b/.test(lines[0])) throw new Error('第一行要是 radar-beta');
    var tv = CTM.split(text).config.themeVariables || {}, cfg = CTM.split(text).config.radar || {};
    var title = '', axes = [], series = [], max = null, graticule = null, m;
    lines.slice(1).forEach(function (l) {
      var t = l.trim();
      if ((m = t.match(/^title\s+(.*)$/))) { title = m[1].trim(); return; }
      if ((m = t.match(/^axis\s+(.*)$/))) {
        var re = /([\w]+)\s*(?:\["([^"]*)"\])?/g, mm;
        while ((mm = re.exec(m[1]))) if (mm[1]) axes.push(mm[2] != null ? mm[2] : mm[1]);
        return;
      }
      if ((m = t.match(/^curve\s+([\w]+)\s*(?:\["([^"]*)"\])?\s*\{([^}]*)\}\s*$/))) {
        series.push({ name: m[2] != null ? m[2] : m[1],
                      values: m[3].split(',').map(function (x) { return CTM.num(x.replace(/^\s*\w+\s*:/, '')); }) });
        return;
      }
      if ((m = t.match(/^max\s+([-\d.]+)/))) { max = +m[1]; return; }
      if ((m = t.match(/^graticule\s+(\w+)/))) { graticule = m[1]; return; }
      if (/^(min|ticks|showLegend)\b/.test(t)) return;
      throw new Error('看不懂這一行：' + t);
    });
    if (!axes.length) throw new Error('缺少 axis 定義');
    if (!series.length) throw new Error('至少要有一條 curve');
    var scaleMode = extra.scaleMode || cur.scaleMode;
    if (scaleMode === 'per') {
      // 正規化後的值沒變就還原原始數值；改過就直接當成新的原始值（維度最大值以 100 計）
      var raw = meta.raw || [], gen = prepared(cur).vals;
      series.forEach(function (s, i) {
        s.values = s.values.map(function (v, j) {
          return (gen[i] && gen[i][j] === v && raw[i] && raw[i][j] != null) ? raw[i][j] : v;
        });
      });
    }
    var prev = {}, genTv = CTM.split(toMermaid(cur)).config.themeVariables || {};
    cur.series.forEach(function (s) { prev[s.name] = s.color; });
    CTM.assignColors(series, function (s, i) {
      var c = tv['cScale' + i];
      return (c && c !== genTv['cScale' + i]) ? c : (prev[s.name] || c);
    });
    var opts = {}; for (var k in cur.opts) opts[k] = cur.opts[k];
    if (extra.opts) for (var k2 in extra.opts) opts[k2] = extra.opts[k2];
    if (graticule) opts.polyGrid = graticule === 'polygon';
    if ('curveOpacity' in cfg) opts.fill = +cfg.curveOpacity > 0;
    var maxVal = extra.maxVal !== undefined ? extra.maxVal : cur.maxVal;
    if (scaleMode !== 'per' && max != null && max !== prepared(cur).max) maxVal = max;
    return {
      title: title, caption: extra.caption != null ? extra.caption : cur.caption,
      unit: extra.unit != null ? extra.unit : cur.unit,
      axes: axes, scaleMode: scaleMode, maxVal: maxVal, series: series, opts: opts
    };
  }

  CTM.adapters = CTM.adapters || {};
  CTM.adapters.radar = {
    toMermaid: toMermaid,
    fromMermaid: fromMermaid,
    check: function (st) {
      if (st.axes.length < 3) return '維度少於 3 個';
      if (!st.series.length) return '沒有系列';
      return null;
    },
    warn: function (st) {
      var w = [];
      if (st.scaleMode === 'per') w.push('各維度各自正規化：Mermaid 只有一組刻度，已換算成 0–100（各維度最大值＝100）');
      if (st.series.some(function (s) { return st.axes.some(function (_, i) { return s.values[i] == null; }); }))
        w.push('缺值以 0 呈現');
      if (st.opts.values) w.push('不支援在頂點標數值');
      return w.length ? 'Mermaid radar：' + w.join('；') + '。' : null;
    }
  };
})();
