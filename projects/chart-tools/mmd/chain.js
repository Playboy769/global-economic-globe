/* chain-diagram ⇄ Mermaid flowchart
 *
 *   stages   → 由左到右的 subgraph（每層一欄）。原生引擎是由上到下，但 Mermaid 的 subgraph
 *              只要有連結跨出去，裡面的 direction 就會被忽略，由上到下排會把同層節點攤成
 *              一長排（實測 2,100px 寬）；由左到右時每層自然直排，讀起來就是一條鏈
 *   nodes    → id["標題<br/>副標<br/>備註"]，依分支主色上淺底＋主色框；emphasis 反白
 *   edges    → a -->|"標籤"| b；分支是虛線時改用 -.->；linkStyle 依分支上色
 *   branches → 沒有對應語法，放在 %% ct-branches 註解；圖例改用最底下一列小方塊
 *
 * 原生引擎的「跨層連結繞外側走道」在 Mermaid 由自動排版決定，連結可能穿過節點附近，
 * 節點多時請切回原生 SVG。 */
(function () {
  'use strict';

  var DEFAULT = '#7a8085';
  function tint(hex, amt) {
    var h = String(hex || DEFAULT).replace('#', '');
    if (h.length === 3) h = h.split('').map(function (c) { return c + c; }).join('');
    var n = parseInt(h, 16);
    if (isNaN(n)) n = 0x7a8085;
    var r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
    function mix(c) { return Math.round(c + (255 - c) * amt).toString(16).padStart(2, '0'); }
    return '#' + mix(r) + mix(g) + mix(b);
  }
  function safeId(id) { return /^[A-Za-z_][\w]*$/.test(id) && !/^(end|graph|subgraph|style|class|click|flowchart)$/i.test(id) ? id : null; }
  function txt(s) { return String(s || '').replace(/"/g, '＂').replace(/\n/g, ' '); }

  function toMermaid(st) {
    var ids = {}, idMap = {};
    st.nodes.forEach(function (n, i) {
      var m = safeId(n.id) || ('n' + i);
      while (ids[m]) m = m + '_';
      ids[m] = true; idMap[n.id] = m;
    });
    var color = function (k) { return (st.branches[k] && st.branches[k].color) || DEFAULT; };
    var dashed = function (k) { return !!(st.branches[k] && st.branches[k].dashed); };

    var lines = [];
    lines.push(CTM.metaLine('extra', { caption: st.caption, options: st.options }));
    lines.push(CTM.metaLine('branches', st.branches));
    var renamed = {};
    st.nodes.forEach(function (n) { if (idMap[n.id] !== n.id) renamed[idMap[n.id]] = n.id; });
    if (Object.keys(renamed).length) lines.push(CTM.metaLine('ids', renamed));
    var layout = {};
    st.nodes.forEach(function (n) { if (n.span || n.side) layout[idMap[n.id]] = { span: n.span }; });
    if (Object.keys(layout).length) lines.push(CTM.metaLine('layout', layout));

    lines.push('flowchart LR');
    var styles = [];
    st.stages.forEach(function (sg, si) {
      var members = st.nodes.filter(function (n) { return n.stage === si; });
      lines.push('  subgraph S' + si + '["' + (st.options.showStageLabels ? txt(sg) : ' ') + '"]');
      members.forEach(function (n) {
        var label = [txt(n.title)];
        if (n.sub) label.push(txt(n.sub));
        if (n.note) label.push(txt(n.note));
        lines.push('    ' + idMap[n.id] + '["' + label.join('<br/>') + '"]');
        var c = color(n.branch);
        styles.push(n.emphasis
          ? '  style ' + idMap[n.id] + ' fill:#15181a,stroke:#15181a,color:#f5f6f5'
          : '  style ' + idMap[n.id] + ' fill:' + tint(c, 0.88) + ',stroke:' + c + ',color:#15181a');
      });
      if (!members.length) lines.push('    S' + si + '_empty[" "]');
      lines.push('  end');
      styles.push('  style S' + si + ' fill:#fafafa,stroke:#e2e4e3,color:#5a6167');
    });
    var linkStyles = [];
    st.edges.forEach(function (e, i) {
      var arrow = dashed(e.branch) ? '-.->' : '-->';
      lines.push('  ' + idMap[e.from] + ' ' + arrow + (e.label ? '|"' + txt(e.label) + '"|' : '') + ' ' + idMap[e.to]);
      linkStyles.push('  linkStyle ' + i + ' stroke:' + color(e.branch) + ',stroke-width:1.6px' +
                      (dashed(e.branch) ? ',stroke-dasharray:5 4' : ''));
    });
    // 圖例：Mermaid 沒有圖例，最下面放一列色塊節點
    var keys = Object.keys(st.branches);
    if (st.options.showLegend && keys.length) {
      lines.push('  subgraph LEGEND["圖例"]');
      keys.forEach(function (k, i) {
        // 用一般方框：圓角膠囊形（[" "]）在 Mermaid 會產出數萬個座標的路徑，SVG 暴增到上百 KB
        lines.push('    lg' + i + '["' + txt(st.branches[k].label) + (st.branches[k].dashed ? '（虛線）' : '') + '"]');
        styles.push('  style lg' + i + ' fill:' + tint(st.branches[k].color, 0.88) + ',stroke:' + st.branches[k].color + ',color:#15181a');
      });
      lines.push('  end');
      styles.push('  style LEGEND fill:#ffffff,stroke:#ffffff,color:#5a6167');
    }
    return CTM.compose({
      flowchart: { htmlLabels: false, nodeSpacing: 22, rankSpacing: 48, curve: 'basis', padding: 10 },
      themeVariables: { fontSize: '13px', clusterBkg: '#fafafa', clusterBorder: '#e2e4e3' }
    }, lines.concat(styles, linkStyles).join('\n'), st.title);
  }

  function fromMermaid(text, cur) {
    var lines = CTM.bodyLines(text), meta = CTM.readMeta(text);
    if (!lines.length || !/^\s*(flowchart|graph)\s+(LR|TB|TD)\b/.test(lines[0])) throw new Error('第一行要是 flowchart LR');
    var extra = meta.extra || {}, branches = meta.branches || (cur && cur.branches) || {};
    var renamed = meta.ids || {}, layout = meta.layout || {};
    var realId = function (m) { return renamed[m] || m; };
    var prevNode = {}, prevEdge = {};
    if (cur) {
      cur.nodes.forEach(function (n) { prevNode[n.id] = n; });
      cur.edges.forEach(function (e) { prevEdge[e.from + '>' + e.to] = e; });
    }
    var stages = [], nodes = [], edges = [], stage = -1, inLegend = false, m;
    var nodeStyle = {}, linkStyle = {};
    var byColor = {}, dashedByColor = {};
    Object.keys(branches).forEach(function (k) { byColor[String(branches[k].color).toLowerCase()] = k; });

    lines.slice(1).forEach(function (l) {
      var t = l.trim();
      if ((m = t.match(/^subgraph\s+(\w+)(?:\s*\["([^"]*)"\])?/))) {
        inLegend = m[1] === 'LEGEND';
        if (inLegend) return;
        stage = stages.length;
        stages.push(m[2] != null && m[2].trim() ? m[2].replace(/＂/g, '"') : ((cur && cur.stages[stage]) || ('層級' + (stage + 1))));
        return;
      }
      if (t === 'end') { inLegend = false; return; }
      if (/^direction\b/.test(t)) return;
      if ((m = t.match(/^style\s+(\w+)\s+(.*)$/))) { nodeStyle[m[1]] = m[2]; return; }
      if ((m = t.match(/^linkStyle\s+([\d,\s]+)\s+(.*)$/))) {
        m[1].split(',').forEach(function (i) { linkStyle[+i] = m[2]; });
        return;
      }
      if (inLegend) return;
      // 連結：a -->|"x"| b ／ a -.-> b ／ a -- x --> b
      if ((m = t.match(/^(\w+)\s*(-->|-\.->|==>|---)\s*(?:\|"?([^|]*?)"?\|)?\s*(\w+)\s*$/))) {
        edges.push({ from: m[1], to: m[4], label: (m[3] || '').replace(/＂/g, '"'), dashed: m[2] === '-.->' });
        return;
      }
      if ((m = t.match(/^(\w+)\s*\[\s*"([\s\S]*)"\s*\]\s*$/)) || (m = t.match(/^(\w+)\s*\[([^\]]*)\]\s*$/))) {
        if (/_empty$/.test(m[1])) return;
        if (stage < 0) { stages.push((cur && cur.stages[0]) || '層級1'); stage = 0; }
        var parts = m[2].split(/<br\s*\/?>/i).map(function (x) { return x.replace(/＂/g, '"').trim(); });
        nodes.push({ mid: m[1], stage: stage, title: parts[0] || m[1], sub: parts[1] || '', note: parts.slice(2).join(' ') });
        return;
      }
      throw new Error('看不懂這一行：' + t);
    });
    if (!stages.length) throw new Error('至少要有一個 subgraph（層級）');

    function styleColor(s, key) {
      var mm = String(s || '').match(new RegExp(key + ':\\s*(#[0-9a-fA-F]{3,6})'));
      return mm ? mm[1].toLowerCase() : null;
    }
    var idSet = {};
    var outNodes = nodes.map(function (n) {
      var id = realId(n.mid), p = prevNode[id] || {}, s = nodeStyle[n.mid];
      idSet[n.mid] = id;
      var emph = /fill:\s*#15181a/i.test(s || '');
      var br = emph ? (p.branch || '') : (byColor[styleColor(s, 'stroke')] || p.branch || '');
      return { id: id, stage: n.stage, title: n.title, sub: n.sub, note: n.note, branch: br,
               emphasis: emph, span: layout[n.mid] ? !!layout[n.mid].span : !!p.span };
    });
    var outEdges = edges.filter(function (e) { return idSet[e.from] && idSet[e.to]; }).map(function (e, i) {
      var from = idSet[e.from], to = idSet[e.to], p = prevEdge[from + '>' + to] || {};
      var br = byColor[styleColor(linkStyle[i], 'stroke')] || p.branch || '';
      return { from: from, to: to, label: e.label, branch: br, side: p.side || '' };
    });
    return {
      title: CTM.split(text).title, caption: extra.caption != null ? extra.caption : (cur ? cur.caption : ''),
      stages: stages, branches: branches, nodes: outNodes, edges: outEdges,
      options: extra.options || (cur ? cur.options : { showStageLabels: true, showLegend: true })
    };
  }

  CTM.adapters = CTM.adapters || {};
  CTM.adapters.chain = {
    toMermaid: toMermaid,
    fromMermaid: fromMermaid,
    check: function (st) { return st && st.nodes.length ? null : '沒有節點'; },
    warn: function (st) {
      return st && st.nodes.length > 8
        ? 'Mermaid 自動排版，跨層連結可能穿過節點附近；節點多時原生引擎的外側走道路由較清楚。' : null;
    }
  };
})();
