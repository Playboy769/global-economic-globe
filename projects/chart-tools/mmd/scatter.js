/* scatter-chart ⇄ Mermaid quadrantChart
 *
 * quadrantChart 的座標固定 0–1、分隔線固定在 0.5，軸上只有文字沒有刻度。
 * 換算方式：參考線（中位數／平均／自訂）存在時，[最小值, 參考值] → [0, 0.5]、
 * [參考值, 最大值] → [0.5, 1] 兩段線性，象限歸屬跟原生引擎一致，但兩側比例尺不同；
 * 沒有參考線時整段線性、分隔線落在範圍中點。
 * 真實數值範圍寫在軸標籤與 %% ct-scale 註解裡，回填時用它換算回原始數值。 */
(function () {
  'use strict';

  function median(a) {
    var s = a.slice().sort(function (x, y) { return x - y; }), n = s.length;
    return n ? (n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2) : 0;
  }
  function mean(a) { return a.length ? a.reduce(function (x, y) { return x + y; }, 0) / a.length : 0; }

  /* 每個軸：[min, ref, max] */
  function scaleOf(st) {
    function axis(key, zero, refCustom) {
      var vals = st.points.map(function (p) { return p[key]; });
      var lo = Math.min.apply(null, vals), hi = Math.max.apply(null, vals);
      if (zero) { lo = Math.min(lo, 0); hi = Math.max(hi, 0); }
      var pad = (hi - lo) * 0.08 || Math.abs(hi) * 0.1 || 1;
      lo -= pad; hi += pad;
      if (zero && lo < 0 && Math.min.apply(null, vals) >= 0) lo = 0;
      var ref = st.refMode === 'median' ? median(vals) : st.refMode === 'mean' ? mean(vals)
              : st.refMode === 'custom' ? refCustom : (lo + hi) / 2;
      if (ref <= lo) lo = ref - pad; if (ref >= hi) hi = ref + pad;
      return [lo, ref, hi];
    }
    return { x: axis('x', st.opts.xZero, st.refX), y: axis('y', st.opts.yZero, st.refY) };
  }
  function fwd(v, s) {
    return v <= s[1] ? 0.5 * (v - s[0]) / (s[1] - s[0]) : 0.5 + 0.5 * (v - s[1]) / (s[2] - s[1]);
  }
  function inv(t, s) {
    return t <= 0.5 ? s[0] + (t / 0.5) * (s[1] - s[0]) : s[1] + ((t - 0.5) / 0.5) * (s[2] - s[1]);
  }
  function r4(v) { return Math.round(v * 10000) / 10000; }
  function sizeRange(st) {
    var sz = st.points.map(function (p) { return p.size; }).filter(function (v) { return v != null && v > 0; });
    return sz.length ? [Math.min.apply(null, sz), Math.max.apply(null, sz)] : null;
  }
  /* 面積正比於數值：radius ∝ √size，落在 5–18 */
  function radius(size, rg) {
    if (!rg || size == null || size <= 0) return 6;
    var a = Math.sqrt(rg[0]), b = Math.sqrt(rg[1]);
    return b === a ? 11 : Math.round(5 + 13 * (Math.sqrt(size) - a) / (b - a));
  }
  function sizeBack(r, rg) {
    if (!rg) return null;
    var a = Math.sqrt(rg[0]), b = Math.sqrt(rg[1]);
    var s = b === a ? a : a + (r - 5) / 13 * (b - a);
    return Math.round(s * s * 100) / 100;
  }
  function label(s) { return String(s).replace(/["\n]/g, ' ').replace(/-->/g, '→'); }

  function toMermaid(st) {
    var sc = scaleOf(st), rg = sizeRange(st);
    var lines = [CTM.metaLine('extra', { caption: st.caption, refMode: st.refMode, refX: st.refX, refY: st.refY, opts: st.opts })];
    lines.push(CTM.metaLine('scale', { x: sc.x, y: sc.y, size: rg }));
    lines.push('quadrantChart');
    if (st.title) lines.push('  title ' + label(st.title));
    var xn = st.xName || 'X', yn = st.yName || 'Y';
    lines.push('  x-axis "' + label(xn + ' ' + CT.fmt(sc.x[0])) + '" --> "' + label(xn + ' ' + CT.fmt(sc.x[2])) + '"');
    lines.push('  y-axis "' + label(yn + ' ' + CT.fmt(sc.y[0])) + '" --> "' + label(yn + ' ' + CT.fmt(sc.y[2])) + '"');
    st.points.forEach(function (p) {
      lines.push('  "' + label(p.name) + '": [' + r4(fwd(p.x, sc.x)) + ', ' + r4(fwd(p.y, sc.y)) + '] radius: ' +
                 radius(p.size, rg) + ', color: ' + p.color);
    });
    return CTM.compose({
      themeVariables: {
        quadrant1Fill: '#f8fafc', quadrant2Fill: '#ffffff', quadrant3Fill: '#f8fafc', quadrant4Fill: '#ffffff',
        quadrantPointTextFill: st.opts.labels ? '#15181a' : 'transparent',
        quadrantXAxisTextFill: '#333333', quadrantYAxisTextFill: '#333333', quadrantTitleFill: '#15181a',
        quadrantInternalBorderStrokeFill: '#9ca3af', quadrantExternalBorderStrokeFill: '#9ca3af'
      },
      quadrantChart: { chartWidth: 640, chartHeight: 520, pointLabelFontSize: 12 }
    }, lines.join('\n'));
  }

  function fromMermaid(text, cur) {
    var lines = CTM.bodyLines(text), meta = CTM.readMeta(text);
    var extra = meta.extra || {}, sm = meta.scale || {}, csc = scaleOf(cur);
    var sx = sm.x || csc.x, sy = sm.y || csc.y, rg = sm.size !== undefined ? sm.size : sizeRange(cur);
    if (!lines.length || !/^\s*quadrantChart\b/.test(lines[0])) throw new Error('第一行要是 quadrantChart');
    var prev = {}, title = '', pts = [], m;
    cur.points.forEach(function (p) { prev[p.name] = p; });
    lines.slice(1).forEach(function (l) {
      var t = l.trim();
      if ((m = t.match(/^title\s+(.*)$/))) { title = m[1].trim(); return; }
      if (/^(x-axis|y-axis|quadrant-[1-4])\b/.test(t)) return;
      m = t.match(/^("[^"]*"|[^:\[]+?)\s*:\s*\[\s*([-\d.]+)\s*,\s*([-\d.]+)\s*\](.*)$/);
      if (!m) throw new Error('看不懂這一行：' + t);
      var name = CTM.unq(m[1]).trim(), tx = +m[2], ty = +m[3], rest = m[4];
      if (tx < 0 || tx > 1 || ty < 0 || ty > 1) throw new Error('「' + name + '」座標要在 0–1 之間');
      var rm = rest.match(/radius:\s*([\d.]+)/), cm = rest.match(/color:\s*(#[0-9a-fA-F]{3,6})/);
      var p = prev[name], pt = { name: name };
      // 座標沒動就沿用原始數值，避免來回換算累積誤差
      pt.x = p && r4(fwd(p.x, sx)) === r4(tx) ? p.x : +CT.round(inv(tx, sx), 4);
      pt.y = p && r4(fwd(p.y, sy)) === r4(ty) ? p.y : +CT.round(inv(ty, sy), 4);
      var r = rm ? +rm[1] : 6;
      pt.size = p && radius(p.size, rg) === r ? p.size : (rm ? sizeBack(r, rg) : null);
      pt.color = cm ? cm[1] : (p && p.color) || '';
      pts.push(pt);
    });
    if (!pts.length) throw new Error('至少要有一個點（"名稱": [x, y]）');
    CTM.assignColors(pts, function (pt) { return pt.color; });
    var opts = {}; for (var k in cur.opts) opts[k] = cur.opts[k];
    if (extra.opts) for (var k2 in extra.opts) opts[k2] = extra.opts[k2];
    var tv = CTM.split(text).config.themeVariables || {};
    if (tv.quadrantPointTextFill) opts.labels = tv.quadrantPointTextFill !== 'transparent';
    return {
      title: title, caption: extra.caption != null ? extra.caption : cur.caption,
      xName: cur.xName, yName: cur.yName,
      refMode: extra.refMode || cur.refMode, refX: extra.refX != null ? extra.refX : cur.refX,
      refY: extra.refY != null ? extra.refY : cur.refY, points: pts, opts: opts
    };
  }

  CTM.adapters = CTM.adapters || {};
  CTM.adapters.scatter = {
    toMermaid: toMermaid,
    fromMermaid: fromMermaid,
    check: function (st) { return st.points.length ? null : '沒有任何資料點'; },
    warn: function (st) {
      var w = ['軸上沒有刻度（數值範圍寫在軸標籤兩端）'];
      if (st.refMode !== 'none') w.push('分隔線固定在正中央，參考線兩側的比例尺不同');
      else w.push('一定會畫出象限分隔線（落在範圍中點）');
      if (st.opts.trend) w.push('不支援趨勢線');
      return 'Mermaid quadrantChart：' + w.join('；') + '。需要精確座標請切回原生 SVG。';
    }
  };
})();
