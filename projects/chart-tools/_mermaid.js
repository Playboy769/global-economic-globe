/* =============================================================================
 * chart-tools 的 Mermaid 引擎（2026-12-03 起）
 *
 * 每個支援 Mermaid 的工具都有兩個繪圖引擎可選：
 *   - Mermaid（預設）：表單資料 ⇄ Mermaid 語法雙向同步，由 vendor/mermaid.min.js 渲染
 *   - 原生 SVG：原本自己寫的繪圖程式碼，功能最完整
 * 遇到 Mermaid 表達不了的設定（雙軸、多組長條…），工具會提示原因並改用原生引擎繪圖，
 * 引擎偏好仍保留，等設定改回可表達的範圍就自動切回 Mermaid。
 *
 * 輸出兩種：
 *   static：已渲染好的 SVG（零 script、零外部連線，跟原生靜態版同一條規則）
 *   live  ：Mermaid 原始碼＋CDN mermaid.js 當場渲染（之後好改，但離線或 CDN 掛掉會空白）
 *
 * 工具端只要提供 toMermaid／fromMermaid 兩個轉換函式與 check()，其他（UI、渲染、
 * 輸出、錯誤處理）都在這裡。
 * ========================================================================== */
(function (global) {
  'use strict';

  var VERSION = '11.17.2';
  var CDN = 'https://cdn.jsdelivr.net/npm/mermaid@' + VERSION + '/dist/mermaid.esm.min.mjs';
  // htmlLabels 關掉：foreignObject 在 PNG 匯出、PDF 與部分 SVG 檢視器會整塊消失
  var INIT = { startOnLoad: false, securityLevel: 'strict', htmlLabels: false,
               flowchart: { htmlLabels: false } };
  // 不加引號：放進 YAML 字串後才不會變成一串 \"…\" 跳脫字元（CSS 允許不加引號的多字字型名）
  var FONT = 'Noto Sans TC, Microsoft JhengHei, PingFang TC, sans-serif';

  if (global.mermaid) global.mermaid.initialize(INIT);

  /* ---------------- YAML（只處理本工具自己產出的子集：巢狀 map＋純量） ---------------- */
  function yamlScalar(v) {
    if (typeof v === 'number' || typeof v === 'boolean') return String(v);
    return JSON.stringify(String(v));
  }
  function toYaml(obj, indent) {
    indent = indent || '';
    var out = [];
    Object.keys(obj).forEach(function (k) {
      var v = obj[k];
      if (v === undefined || v === null) return;
      if (typeof v === 'object' && !Array.isArray(v)) {
        out.push(indent + k + ':');
        out.push(toYaml(v, indent + '  '));
      } else {
        out.push(indent + k + ': ' + yamlScalar(v));
      }
    });
    return out.join('\n');
  }
  function parseScalar(s) {
    s = s.trim();
    if (s === '') return '';
    if (/^".*"$/.test(s)) { try { return JSON.parse(s); } catch (e) { return s.slice(1, -1); } }
    if (/^'.*'$/.test(s)) return s.slice(1, -1).replace(/''/g, "'");
    if (s === 'true') return true;
    if (s === 'false') return false;
    if (/^-?\d+(\.\d+)?$/.test(s)) return parseFloat(s);
    return s;
  }
  function fromYaml(text) {
    var root = {}, stack = [{ ind: -1, obj: root }];
    text.split(/\r?\n/).forEach(function (line) {
      if (!line.trim() || /^\s*#/.test(line)) return;
      var ind = line.match(/^ */)[0].length;
      var m = line.trim().match(/^("[^"]*"|[^:]+):(.*)$/);
      if (!m) return;
      var key = m[1].replace(/^"|"$/g, '').trim();
      while (stack.length > 1 && stack[stack.length - 1].ind >= ind) stack.pop();
      var parent = stack[stack.length - 1].obj;
      if (m[2].trim() === '') {
        parent[key] = {};
        stack.push({ ind: ind, obj: parent[key] });
      } else {
        parent[key] = parseScalar(m[2]);
      }
    });
    return root;
  }

  /* 把 Mermaid 文字拆成 { config, body }。config 是 frontmatter 的 config 區塊。 */
  function split(text) {
    text = String(text || '').replace(/\r\n/g, '\n');
    var m = text.match(/^\s*---\n([\s\S]*?)\n---\s*\n?([\s\S]*)$/);
    if (!m) return { config: {}, title: '', body: text };
    var fm = fromYaml(m[1]);
    return { config: fm.config || {}, title: fm.title != null ? String(fm.title) : '', body: m[2] };
  }

  /* 組出完整 Mermaid 文字：白底、統一字型的 base 主題＋各圖自己的 config */
  /* title：frontmatter 的 title（flowchart 這類沒有 title 語法的圖用） */
  function compose(diagramConfig, body, title) {
    var cfg = { theme: 'base', themeVariables: { background: '#ffffff', fontFamily: FONT,
                primaryTextColor: '#15181a', lineColor: '#6b7280' } };
    diagramConfig = diagramConfig || {};
    Object.keys(diagramConfig).forEach(function (k) {
      if (k === 'themeVariables') {
        Object.keys(diagramConfig.themeVariables).forEach(function (t) {
          cfg.themeVariables[t] = diagramConfig.themeVariables[t];
        });
      } else {
        cfg[k] = diagramConfig[k];
      }
    });
    return '---\n' + (title ? 'title: ' + yamlScalar(title) + '\n' : '') + 'config:\n' + toYaml(cfg, '  ') +
           '\n---\n' + body.replace(/\s+$/, '') + '\n';
  }

  /* `%% ct-key: {json}` 註解：Mermaid 本身會忽略，用來保存表單有、Mermaid 沒有的欄位，
   * 讓雙向解析不掉資料（例如單位、圖說、原始座標範圍）。 */
  function metaLine(key, value) { return '%% ct-' + key + ': ' + JSON.stringify(value); }
  function readMeta(text) {
    var out = {};
    String(text || '').split(/\r?\n/).forEach(function (l) {
      var m = l.match(/^\s*%%\s*ct-([\w-]+):\s*(.*)$/);
      if (!m) return;
      try { out[m[1]] = JSON.parse(m[2]); } catch (e) { out[m[1]] = m[2]; }
    });
    return out;
  }

  /* Mermaid 字串用的引號：雙引號內的雙引號換成全形，避免語法斷掉 */
  function q(s) { return '"' + String(s == null ? '' : s).replace(/"/g, '＂').replace(/\n/g, ' ') + '"'; }
  function unq(s) {
    s = String(s == null ? '' : s).trim();
    if (/^".*"$/.test(s)) s = s.slice(1, -1);
    return s.replace(/＂/g, '"');
  }
  function num(v) {
    if (v === null || v === undefined || v === '') return null;
    var n = typeof v === 'number' ? v : parseFloat(String(v).replace(/,/g, ''));
    return isFinite(n) ? n : null;
  }
  /* 逐行（去掉註解與 frontmatter）；給各工具的 fromMermaid 用 */
  function bodyLines(text) {
    return split(text).body.split('\n').map(function (l) { return l.replace(/\s+$/, ''); })
      .filter(function (l) { return l.trim() && !/^\s*%%/.test(l); });
  }

  /* 回填時給每個項目顏色：pick(item) 回傳偏好顏色（可為空）；
   * 偏好色已被別的項目用掉、或沒有偏好時，依跨圖配色記憶取一個沒用過的顏色 */
  function assignColors(items, pick) {
    var used = {};
    items.forEach(function (it, i) {
      var c = pick(it, i);
      if (!c || used[String(c).toLowerCase()]) {
        c = CT.colorFor(it.name, i);
        for (var j = 0; used[String(c).toLowerCase()] && j < 24; j++) c = CT.paletteAt(i + j + 1);
      }
      used[String(c).toLowerCase()] = true;
      it.color = c;
    });
    return items;
  }

  /* ---------------- 版面注入 ---------------- */
  var CSS =
    '.ctm-seg{display:flex;gap:0;margin-top:6px;}' +
    '.ctm-seg button{flex:1;padding:7px 0;font-size:12.5px;border:1px solid var(--line,#d4d4d4);background:#fff;cursor:pointer;color:#333;}' +
    '.ctm-seg button:first-child{border-radius:6px 0 0 6px;}.ctm-seg button:last-child{border-radius:0 6px 6px 0;border-left:none;}' +
    '.ctm-seg button.active{background:#15181a;color:#fff;border-color:#15181a;}' +
    '.ctm-note{font-size:11.5px;line-height:1.6;margin-top:8px;color:#6b6b6b;}' +
    '.ctm-note.warn{color:#b45309;}' +
    '.ctm-code{font-family:Consolas,"SFMono-Regular",Menlo,monospace;font-size:12px;height:240px;white-space:pre;tab-size:2;}' +
    '.ctm-err{font-size:11.5px;color:#c33;margin-top:6px;white-space:pre-wrap;}' +
    '.ctm-host{background:#fff;}.ctm-host svg{display:block;margin:0 auto;max-width:100%;height:auto;}';

  function attach(opts) {
    var kind = opts.kind;
    // 各工具的轉換函式放在 mmd/<kind>.js（toMermaid／fromMermaid／check／warn）
    var ad = (global.CTM.adapters || {})[kind] || {};
    Object.keys(ad).forEach(function (k) { if (!(k in opts)) opts[k] = ad[k]; });
    var PREF_KEY = 'chart-tools:engine:' + kind;
    var pref = 'mermaid';
    try { pref = localStorage.getItem(PREF_KEY) || 'mermaid'; } catch (e) { /* 忽略 */ }

    var style = document.createElement('style');
    style.textContent = CSS;
    document.head.appendChild(style);

    // 左側面板：引擎切換＋語法框，放在 h1 之後
    var panel = document.querySelector('.panel');
    var anchor = panel.querySelector('h1');
    var engineSec = document.createElement('div');
    engineSec.className = 'section';
    engineSec.style.marginTop = '20px';
    engineSec.innerHTML =
      '<div class="section-title">繪圖引擎</div>' +
      '<div class="ctm-seg"><button data-eng="mermaid">Mermaid</button><button data-eng="native">原生 SVG</button></div>' +
      '<div class="ctm-note" data-note></div>';
    var codeSec = document.createElement('div');
    codeSec.className = 'section';
    codeSec.innerHTML =
      '<div class="section-title">Mermaid 語法</div>' +
      '<textarea class="ctm-code" spellcheck="false" data-code></textarea>' +
      '<div class="ctm-err" data-err style="display:none;"></div>' +
      '<div class="hint-text">與表單雙向同步：改表單會重寫這裡，直接改這裡的語法也會回填表單。' +
      '只有表單能表達的內容會保留；<code>%% ct-…</code> 開頭的註解是給工具回填用的（Mermaid 會忽略），' +
      '例如單位、圖說等 Mermaid 沒有的欄位，刪掉也不影響出圖。</div>';
    anchor.parentNode.insertBefore(codeSec, anchor.nextSibling);
    anchor.parentNode.insertBefore(engineSec, anchor.nextSibling);
    // 原本 h1 下第一個 section 有自己的 margin-top:20px，接在引擎區塊後面就不需要了
    var firstOrig = codeSec.nextElementSibling;
    if (firstOrig && firstOrig.classList.contains('section')) firstOrig.style.marginTop = '';

    var noteEl = engineSec.querySelector('[data-note]');
    var codeEl = codeSec.querySelector('[data-code]');
    var errEl = codeSec.querySelector('[data-err]');

    // 預覽區
    var host = document.createElement('div');
    host.className = 'ctm-host';
    opts.svg.parentNode.insertBefore(host, opts.svg.nextSibling);

    // 輸出分頁標籤（Mermaid 模式下改名）
    var tabStatic = document.querySelector('.out-tab[data-out="static"]');
    var tabLive = document.querySelector('.out-tab[data-out="interactive"]');
    var label0 = { s: tabStatic && tabStatic.textContent, l: tabLive && tabLive.textContent };

    var lastSvg = '';        // 最近一次成功渲染的 Mermaid SVG（已做過 postProcess）
    var lastCode = '';
    var seq = 0;
    var editTimer = null;
    var blocked = null;      // check() 回傳的「Mermaid 表達不了」原因

    function currentBlock() { return opts.check ? opts.check(opts.getState()) : null; }
    // 每次都重新檢查：工具端的 writeOutput 會在 refresh() 之前先跑
    function active() { blocked = currentBlock(); return pref === 'mermaid' && !blocked; }

    function paintUi() {
      engineSec.querySelectorAll('[data-eng]').forEach(function (b) {
        b.classList.toggle('active', b.dataset.eng === pref);
      });
      codeSec.style.display = pref === 'mermaid' && !blocked ? '' : 'none';
      if (pref === 'mermaid' && blocked) {
        noteEl.className = 'ctm-note warn';
        noteEl.textContent = '⚠ 目前設定 Mermaid 無法表達：' + blocked + '。預覽與輸出暫時改用原生 SVG，設定改回後會自動切回 Mermaid。';
      } else if (pref === 'mermaid') {
        var w = opts.warn ? opts.warn(opts.getState()) : null;
        noteEl.className = w ? 'ctm-note warn' : 'ctm-note';
        noteEl.textContent = w ? '⚠ ' + w : (opts.note || 'Mermaid ' + VERSION + '（repo 內建，離線可用）。');
      } else {
        noteEl.className = 'ctm-note';
        noteEl.textContent = '原生引擎：功能最完整（雙軸、堆疊、hover 互動等）。';
      }
      var on = active();
      opts.svg.style.display = on ? 'none' : '';
      host.style.display = on ? '' : 'none';
      if (tabStatic) tabStatic.textContent = on ? 'Mermaid 靜態 SVG（零依賴）' : label0.s;
      if (tabLive) tabLive.textContent = on ? 'Mermaid 原始碼＋CDN' : label0.l;
    }

    engineSec.querySelectorAll('[data-eng]').forEach(function (b) {
      b.addEventListener('click', function () {
        pref = b.dataset.eng;
        try { localStorage.setItem(PREF_KEY, pref); } catch (e) { /* 忽略 */ }
        refresh();
        if (opts.onEngineChange) opts.onEngineChange();
      });
    });

    function showErr(msg) {
      if (!msg) { errEl.style.display = 'none'; return; }
      errEl.textContent = '⚠ ' + msg;
      errEl.style.display = '';
    }

    function cleanupStray(id) {
      // 渲染失敗時 Mermaid 會把錯誤圖留在 body 上
      ['#' + id, '#d' + id].forEach(function (sel) {
        var n = document.querySelector(sel);
        if (n && n.parentNode && !host.contains(n)) n.parentNode.removeChild(n);
      });
    }

    function draw(code) {
      var my = ++seq;
      var id = 'ctm' + kind.replace(/\W/g, '') + my;
      return global.mermaid.render(id, code).then(function (r) {
        if (my !== seq) return;
        var svgText = slim(opts.postProcess ? opts.postProcess(r.svg, opts.getState()) : r.svg);
        lastSvg = svgText; lastCode = code;
        var w = widen(svgText);
        host.style.overflowX = w.wide ? 'auto' : '';
        host.innerHTML = w.svg;
        showErr(null);
        if (opts.onRendered) opts.onRendered();
      }, function (e) {
        cleanupStray(id);
        if (my !== seq) return;
        showErr('Mermaid 渲染失敗：' + (e && e.message ? e.message.split('\n').slice(0, 3).join('\n') : e));
      });
    }

    /* 表單 render() 結束時呼叫 */
    function refresh() {
      var st = opts.getState();
      blocked = currentBlock();
      paintUi();
      if (pref !== 'mermaid' || blocked) { if (opts.onRendered) opts.onRendered(); return; }
      var code;
      try { code = opts.toMermaid(st); }
      catch (e) { showErr('轉換失敗：' + e.message); return; }
      if (document.activeElement !== codeEl) codeEl.value = code;   // 正在改語法框時不覆寫
      if (code === lastCode && lastSvg) {
        if (!host.firstChild) host.innerHTML = widen(lastSvg).svg;
        if (opts.onRendered) opts.onRendered();
        return;
      }
      draw(code);
    }

    /* 語法框 → 表單 */
    codeEl.addEventListener('input', function () {
      clearTimeout(editTimer);
      editTimer = setTimeout(function () {
        var next;
        try { next = opts.fromMermaid(codeEl.value, opts.getState()); }
        catch (e) { showErr('語法解析失敗：' + e.message); return; }
        showErr(null);
        opts.applyState(next);      // 工具端會 sync 表單並呼叫 render() → refresh()
      }, 450);
    });
    codeEl.addEventListener('blur', function () {
      // 離開語法框時把文字整理成工具產生的標準格式
      if (pref === 'mermaid' && !blocked && errEl.style.display === 'none') {
        try { codeEl.value = opts.toMermaid(opts.getState()); } catch (e) { /* 留著原文 */ }
      }
    });

    /* 輸出分頁；回傳 true 表示已處理，工具端就不用寫 */
    function writeOutput(mode, outEl, hintEl) {
      if (!active() || (mode !== 'static' && mode !== 'interactive')) return false;
      var cap = opts.caption ? opts.caption(opts.getState()) : '';
      if (mode === 'static') {
        hintEl.innerHTML = '由 Mermaid 渲染好的純 SVG，沒有任何 script 與外部連線。貼進報告的 <code>.card</code> 裡即可，離線與列印都正常。';
        outEl.value = lastSvg ? staticEmbed(lastSvg, cap) : '';
      } else {
        hintEl.innerHTML = 'Mermaid 原始碼＋jsdelivr CDN 上的 mermaid ' + VERSION +
          '，瀏覽器開啟時當場渲染。日後要改圖直接改這段文字即可；<b>離線或 CDN 掛掉時會是空白</b>，要列印或匯 PDF 請改用靜態 SVG。';
        outEl.value = lastCode ? liveEmbed(lastCode, cap, opts.livePostProcess ? opts.livePostProcess(opts.getState()) : '') : '';
      }
      return true;
    }

    paintUi();
    return {
      active: active,
      refresh: refresh,
      writeOutput: writeOutput,
      svgString: function () { return lastSvg; },
      /* PNG 匯出用：Mermaid 模式回傳渲染好的圖，否則回傳原生 svg */
      exportTarget: function () { return active() && lastSvg ? svgElement(lastSvg) : opts.svg; },
      host: host
    };
  }

  /* ---------------- 匯出 ---------------- */
  /* Mermaid 的座標常帶 13 位小數（-21.183837175369263），貼進報告時檔案肥大又無意義；
   * 只在幾何屬性裡把小數收到 2 位，文字內容不動 */
  function slim(svgText) {
    return svgText.replace(/\s(d|points|transform|x|y|x1|y1|x2|y2|cx|cy|r|width|height|viewBox)="([^"]*)"/g,
      function (all, name, val) {
        return ' ' + name + '="' + val.replace(/-?\d+\.\d{3,}/g, function (n) {
          return String(Math.round(parseFloat(n) * 100) / 100);
        }) + '"';
      });
  }

  function uniqueIds(svgText) {
    // Mermaid 的 <style> 以 #id 為範圍，id 不能拿掉，只能換成每次匯出都不同的 id，
    // 同一篇報告貼多張才不會互相套到對方的樣式
    var m = svgText.match(/<svg[^>]*\sid="([^"]+)"/);
    if (!m) return svgText;
    var uid = 'ctm' + Math.random().toString(36).slice(2, 9);
    return svgText.split(m[1]).join(uid);
  }
  function capHtml(caption) {
    return caption
      ? '\n  <div style="font-size:12px;color:#666;text-align:center;margin-top:6px;">' + CT.escapeHtml(caption) + '</div>'
      : '';
  }
  /* 很寬的圖（關係圖常超過 2,000px）硬縮到 900px 會讓字小到看不見：
   * 超過 1,100px 時保底縮放 60%，外層改成可橫向捲動 */
  function widen(svgText) {
    var m = svgText.match(/viewBox="[-\d.]+\s+[-\d.]+\s+([\d.]+)/);
    var w = m ? parseFloat(m[1]) : 0;
    if (w <= 1100) return { svg: svgText, wide: false };
    return { wide: true, svg: svgText.replace(/<svg([^>]*?)style="([^"]*)"/, function (a, pre, st) {
      return '<svg' + pre + 'style="' + st + ';min-width:' + Math.round(w * 0.6) + 'px;"';
    }) };
  }
  function staticEmbed(svgText, caption) {
    var w = widen(uniqueIds(svgText));
    return '<div style="max-width:900px;margin:0 auto;' + (w.wide ? 'overflow-x:auto;' : '') + '">\n  ' +
           w.svg + capHtml(caption) + '\n</div>';
  }
  /* post：一段 JS，會在 `svg` 變數上做字串處理（Sankey 用來把代號換回中文標籤） */
  function liveEmbed(code, caption, post) {
    var uid = 'ctm' + Math.random().toString(36).slice(2, 9);
    return [
      '<div id="' + uid + '" style="max-width:900px;margin:0 auto;">',
      '  <pre class="ct-mermaid" style="display:none;">' + CT.escapeHtml(code) + '</pre>',
      '  <div data-mmd></div>' + capHtml(caption),
      '</div>',
      '<script type="module">',
      'import mermaid from "' + CDN + '";',
      'mermaid.initialize(' + JSON.stringify(INIT) + ');',
      'const root = document.getElementById("' + uid + '");',
      // mermaid.render 會在 body 上的暫存節點量字寬，所以就算這段落在還沒點開的 display:none 分頁裡也畫得出來
      'let { svg } = await mermaid.render("' + uid + 's", root.querySelector("pre.ct-mermaid").textContent);',
      post || '',
      // 跟靜態版同一條規則：超過 1,100px 寬就保底縮放 60%、改成橫向捲動
      'const w = +((svg.match(/viewBox="[-\\d.]+\\s+[-\\d.]+\\s+([\\d.]+)/) || [])[1] || 0);',
      'if (w > 1100) { root.style.overflowX = "auto"; svg = svg.replace(/<svg([^>]*?)style="([^"]*)"/, (a, p, s) => "<svg" + p + "style=\\"" + s + ";min-width:" + Math.round(w * 0.6) + "px;\\""); }',
      'root.querySelector("[data-mmd]").innerHTML = svg;',
      '</' + 'script>'
    ].filter(function (l) { return l !== ''; }).join('\n');
  }

  /* 把 Mermaid SVG 轉成 <svg> 元素供 PNG 匯出 */
  function svgElement(svgText) {
    var d = new DOMParser().parseFromString(svgText, 'image/svg+xml');
    var s = d.documentElement;
    if (!s.getAttribute('viewBox')) {
      var w = parseFloat(s.getAttribute('width')) || 900, h = parseFloat(s.getAttribute('height')) || 500;
      s.setAttribute('viewBox', '0 0 ' + w + ' ' + h);
    }
    return s;
  }

  global.CTM = {
    VERSION: VERSION,
    attach: attach,
    compose: compose,
    split: split,
    toYaml: toYaml,
    fromYaml: fromYaml,
    metaLine: metaLine,
    readMeta: readMeta,
    bodyLines: bodyLines,
    q: q,
    unq: unq,
    num: num,
    assignColors: assignColors,
    svgElement: svgElement
  };
})(window);
