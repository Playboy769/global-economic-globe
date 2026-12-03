/* pie-chart ⇄ Mermaid pie
 * Mermaid pie 沒有甜甜圈、起始角度、輸入順序與單位；這些放在 %% ct-extra 註解保留，回填不會掉。
 * Mermaid 一律由大到小繪製，所以 pie1..pieN 顏色照「由大到小」的順序給。 */
(function () {
  'use strict';
  function order(st) {
    return st.slices.filter(function (s) { return s.value > 0; })
      .slice().sort(function (a, b) { return b.value - a.value; });
  }

  CTM.adapters = CTM.adapters || {};
  CTM.adapters.pie = {
    toMermaid: function (st) {
      var arr = order(st);
      var tv = {
        pieStrokeColor: st.opts.sep ? '#ffffff' : 'transparent', pieStrokeWidth: '2px',
        pieOuterStrokeWidth: '0px', pieSectionTextColor: st.opts.pct ? '#ffffff' : 'transparent',
        pieSectionTextSize: '13px', pieLegendTextSize: '13px', pieTitleTextSize: '18px'
      };
      arr.forEach(function (s, i) { tv['pie' + (i + 1)] = s.color; });
      var lines = [];
      lines.push(CTM.metaLine('extra', { unit: st.unit, caption: st.caption, centerText: st.centerText,
        inner: st.inner, startAngle: st.startAngle, sort: st.sort }));
      lines.push('pie' + (st.opts.legendVal ? ' showData' : '') +
                 (st.title ? ' title ' + st.title.replace(/\n/g, ' ') : ''));
      arr.forEach(function (s) { lines.push('  ' + CTM.q(s.name) + ' : ' + s.value); });
      return CTM.compose({ themeVariables: tv, pie: { textPosition: 0.7 } }, lines.join('\n'));
    },

    fromMermaid: function (text, cur) {
      var parts = CTM.split(text), tv = (parts.config && parts.config.themeVariables) || {};
      var meta = CTM.readMeta(text).extra || {};
      var lines = CTM.bodyLines(text);
      if (!lines.length || !/^\s*pie\b/.test(lines[0])) throw new Error('第一行要是 pie');
      var head = lines[0].trim(), title = '', showData = /\bshowData\b/.test(head);
      var tm = head.match(/\btitle\s+(.*)$/);
      if (tm) title = tm[1].trim();
      var prev = {}, slices = [];
      cur.slices.forEach(function (s) { prev[s.name] = s.color; });
      lines.slice(1).forEach(function (l) {
        var t = l.trim();
        var m2 = t.match(/^title\s+(.*)$/);
        if (m2) { title = m2[1].trim(); return; }
        var m = t.match(/^("[^"]*"|[^:]+?)\s*:\s*(-?[\d.,]+)\s*$/);
        if (!m) throw new Error('看不懂這一行：' + t);
        var name = CTM.unq(m[1]), v = CTM.num(m[2]);
        slices.push({ name: name, value: v === null ? 0 : v });
      });
      if (!slices.length) throw new Error('至少要有一個切片（"名稱" : 數值）');
      // pieN 對應的是「由大到小」的名次；既有切片優先沿用原本的顏色，新切片才看 pieN
      // 使用者在 themeVariables 手改過的 pieN（跟目前表單產生的不同）才採用，否則沿用原色
      var gen = CTM.split(CTM.adapters.pie.toMermaid(cur)).config.themeVariables || {};
      var ranked = slices.slice().sort(function (a, b) { return b.value - a.value; });
      var edited = {};
      ranked.forEach(function (s, i) {
        var k = 'pie' + (i + 1);
        if (tv[k] && tv[k] !== gen[k]) edited[s.name] = tv[k];
      });
      CTM.assignColors(slices, function (s) { return edited[s.name] || prev[s.name]; });
      function pick(k) { return meta[k] != null ? meta[k] : cur[k]; }
      return {
        title: title, caption: pick('caption'), unit: pick('unit'), centerText: pick('centerText'),
        inner: pick('inner'), startAngle: pick('startAngle'), sort: pick('sort'),
        opts: { pct: tv.pieSectionTextColor !== 'transparent', legendVal: showData,
                sep: tv.pieStrokeColor !== 'transparent' },
        slices: slices
      };
    },

    warn: function (st) {
      var w = [];
      if (st.inner > 0) w.push('甜甜圈（中空）');
      if (st.startAngle) w.push('起始角度');
      if (st.sort === 'none') w.push('保持輸入順序');
      if (st.centerText) w.push('中央文字');
      return w.length ? 'Mermaid pie 不支援「' + w.join('、') +
        '」，以由大到小的實心圓餅呈現；要這些效果請切回原生 SVG。' : null;
    }
  };
})();
