/* Ledger — worksheet charts: read c:chartSpace, live data from cell references, SVG rendering,
 * chart XML for new or edited charts, reference maintenance, and the Chart Wizard. */
(function (root) {
  'use strict';
  const L = root.L;
  const M = L.model, F = L.formula, C = L.calc;
  const XC = (L.xchart = {});
  const PAL2003 = ['#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF', '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF'];
  XC.PAL2003 = PAL2003;
  const themeCtx = (wb) => {
    const t = wb && wb.theme;
    const names = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
    const colors = {};
    names.forEach((n, i) => { colors[n] = (t && t.colors && t.colors[i]) || M.DEFAULT_THEME.colors[i]; });
    return { theme: { colors } };
  };

  /* ------------------------------------------------------------ reading */
  const kids = (el, n) => (el ? el.children.filter((c) => !n || c.localName === n) : []);
  const kid = (el, n) => (el ? el.children.find((c) => c.localName === n) || null : null);
  const fOf = (el) => { if (!el) return null; const all = el.getElementsByTagName('*'); const f = all.find((e) => e.localName === 'f'); return f ? f.textContent.trim() : null; };
  /* the DrawingML readers the shared chart reader takes (common/chart-read.js) */
  const dmlOf = () => { const X = L.dml; return { kid: X.kid, kids: X.kids, at: X.at, num: X.num, path: X.path, desc: X.desc, fillIn: X.fillIn, line: X.line, runProps: X.runProps }; };
  XC.read = function (doc, wb, sh) {
    /* the model of charts read from files (v2: secondary axes, markers, blanks, scaling, labels…); the simple one if that fails */
    const ctx = themeCtx(wb), t = wb && wb.theme;
    ctx.accent = (k) => ctx.theme.colors['accent' + k];
    ctx.fonts = { mj: (t && t.major) || 'Cambria', mn: (t && t.minor) || 'Calibri' };
    ctx.chartArea = L.chart.OFFICE_AREA;
    let model = null;
    if (L.chart.read && L.dml && L.dml.runProps) { try { model = L.chart.read(doc, dmlOf(), ctx); } catch (e) { model = null; } }
    if (!model && L.dml && L.dml.chart) model = L.dml.chart(doc, themeCtx(wb));
    if (!model) return null;
    /* every formula in document order, so edited references can be written back in place */
    model.refs = doc.getElementsByTagName('*').filter((e) => e.localName === 'f').map((e) => e.textContent.trim());
    const plot = kid(kid(doc, 'chart'), 'plotArea');
    const types = /^(bar|bar3D|line|line3D|pie|pie3D|ofPie|doughnut|area|area3D|scatter|radar|bubble|stock|surface|surface3D)Chart$/;
    const sers = [];
    for (const ct of kids(plot).filter((c) => types.test(c.localName))) for (const s of kids(ct, 'ser')) sers.push(s);
    sers.forEach((s, i) => {
      const sr = model.series[i];
      if (!sr) return;
      sr.nameRef = fOf(kid(s, 'tx'));
      sr.catRef = fOf(kid(s, 'cat') || kid(s, 'xVal'));
      sr.valRef = fOf(kid(s, 'val') || kid(s, 'yVal'));
      sr.cacheVals = sr.vals.slice();
    });
    model.cacheCats = (model.cats || []).slice();
    model.imported = true;
    const v3 = kid(kid(doc, 'chart'), 'view3D');
    if (v3) model.view3D = model.view3D || true;
    /* Ledger's own fields for the chart and plot area ({t, color}); the v2 model's fills keep theirs (c) too */
    const solid = (f) => (f && f.t === 'solid' ? Object.assign({}, f, { color: f.c }) : f);
    if (model.v === 2) { model.bg = solid(model.bg); model.plotBg = solid(model.plotBg); return model; }
    const spPr = kid(plot, 'spPr');
    const pf = spPr && kid(spPr, 'solidFill');
    if (pf) { const c = L.dml.colorOf(pf, themeCtx(wb)); if (c) model.plotBg = { t: 'solid', color: c.c }; }
    const csp = kid(doc, 'spPr');
    const cf = csp && kid(csp, 'solidFill');
    if (cf) { const c = L.dml.colorOf(cf, themeCtx(wb)); if (c) model.bg = { t: 'solid', color: c.c }; }
    if (csp && kid(csp, 'noFill')) model.bg = { t: 'none' };
    void sh;
    return model;
  };

  /* ------------------------------------------------------------ live values */
  /** evaluate a chart reference ("Sheet1!$B$2:$B$5") → {vals: [...], texts: [...], levels, across, cells, first} or null.
      A block of several rows and columns holds labels of several levels (label columns beside the data, or heading
      rows above it). `like`, what the series' values reference gave, tells which way its points run: along the rows
      when the values do (across), else down the columns; a single row or column goes its own way, unless the series
      has one value and the cells lead to it (above it in its column, beside it in its row): they are then the levels
      of its one point. Without `like` the longer side counts.
      Hidden rows and columns are left out, as Excel's default "plot visible cells only": a point in one, and a level
      of the labels in one.
      texts joins a point's levels; levels has each level's texts, the one next to the data first.
      The result's across: the reference is a row, or cells side by side; cells: how many cells it has; first: its
      first area */
  function evalRef(text, wb, sh, like) {
    if (!text) return null;
    let ast;
    /* (a union of ranges stands in parentheses, as Excel writes one: the parser reads it so) */
    try { ast = F.parse(text); } catch (e) { return null; }
    let v;
    try { v = C.ev(ast, C.ctx(wb, sh, 0, 0, true)); } catch (e) { return null; }
    const areas = v instanceof C.RefList ? v.list : v instanceof C.Ref ? [v] : null;
    if (!areas) return null;
    const vals = [], texts = [];
    let levels = [], cells = 0;
    const shown = (s, r, c) => (L.csv ? L.csv.cellText(s, r, c) : String(C.cellValue(s, r, c) == null ? '' : C.cellValue(s, r, c)));
    const one = like && like.cells === 1 ? like.first : null;   // the series' one value
    for (const a of areas) {
      if (!a.sheet || a.sheet.external) return null;
      const line = areas.length === 1 && (a.r1 === a.r2 || a.c1 === a.c2);
      const leads = line && !!one && one.sheet === a.sheet && (a.r1 === a.r2 ? one.r1 === a.r1 : one.c1 === a.c1);
      const byCol = line ? (leads ? a.r1 === a.r2 : a.r1 !== a.r2) : like ? !like.across : a.r2 - a.r1 >= a.c2 - a.c1;
      const n = byCol ? a.r2 - a.r1 + 1 : a.c2 - a.c1 + 1, deep = byCol ? a.c2 - a.c1 + 1 : a.r2 - a.r1 + 1;
      if (n > 4000) return null;
      cells += (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
      const hiddenRow = (r) => { const row = a.sheet.rows[r]; return !!(row && row.hidden); };
      const hiddenCol = (c) => { const col = a.sheet.cols[c]; return !!(col && col.hidden); };
      const seen = [];   // the levels that show
      for (let k = 0; k < deep; k++) if (!(byCol ? hiddenCol(a.c1 + k) : hiddenRow(a.r1 + k))) seen.push(k);
      if (!seen.length) continue;
      if (levels && levels.length && levels.length !== seen.length) levels = null;
      for (let i = 0; i < n; i++) {
        const r = byCol ? a.r1 + i : a.r1, c = byCol ? a.c1 : a.c1 + i;
        if (byCol ? hiddenRow(r) : hiddenCol(c)) continue;
        vals.push(C.cellValue(a.sheet, byCol ? r : a.r1 + seen[0], byCol ? a.c1 + seen[0] : c));
        const parts = seen.map((k) => shown(a.sheet, byCol ? r : a.r1 + k, byCol ? a.c1 + k : c));
        texts.push(parts.length === 1 ? parts[0] : parts.filter(Boolean).join(' '));
        if (levels) parts.forEach((_, k) => (levels[k] || (levels[k] = [])).push(parts[parts.length - 1 - k]));
      }
    }
    const first = areas[0], next = areas[1];
    return { vals, texts, levels, cells, first, across: next ? first.r1 === next.r1 && first.c1 !== next.c1 : first.r1 === first.r2 && first.c2 > first.c1 };
  }
  XC.evalRef = evalRef;
  /** the model to draw: cached values replaced by the cells' current values */
  XC.resolve = function (chart, wb, sh) {
    const m = Object.assign({}, chart);
    const v2 = chart.v === 2;
    let cats = null, catNums = null, catTexts = null, catLevels = null;
    m.series = (chart.series || []).map((s, i) => {
      const o = Object.assign({}, s);
      const v = evalRef(s.valRef, wb, sh);
      /* (blank cells stay blank in a chart read from a file: its "show empty cells as" decides) */
      if (v) o.vals = v.vals.map((x) => (typeof x === 'number' ? x : typeof x === 'boolean' ? +x : x == null || x === '' ? null : 0)).map((x) => (x == null && !v2 ? 0 : x));
      const nm = evalRef(s.nameRef, wb, sh);
      if (nm && nm.texts.length) o.name = nm.texts.filter(Boolean).join(' ');
      /* the categories of a series in a row run along the rows too */
      const way = v || undefined;
      if (v2 && s.xs && s.catRef) { const c = evalRef(s.catRef, wb, sh, way); if (c) o.xs = c.vals.every((x) => typeof x === 'number') ? c.vals.slice() : c.vals.map((_, k) => k + 1); }
      if (!cats && s.catRef) {
        const c = evalRef(s.catRef, wb, sh, way);
        if (c) {
          /* XY: X values that are text count 1, 2, 3…, as in Excel */
          const named = c.vals.some((x) => typeof x === 'string' && x !== '');
          cats = chart.kind === 'scatter' && !v2 ? c.vals.map((x, k) => (named ? k + 1 : typeof x === 'number' ? x : 0)) : c.texts;
          if (v2 && c.vals.every((x) => typeof x === 'number')) catNums = c.vals.slice();
          if (named) catTexts = c.texts;
          if (c.levels && c.levels.length > 1) catLevels = c.levels;
        }
      }
      if (!o.color) o.color = (chart.imported ? null : PAL2003[i % 8]) || L.chart.PALETTE[i % L.chart.PALETTE.length];
      return o;
    });
    /* for the writer: the X values' texts when they are text, and labels of several levels */
    m.catTexts = catTexts || undefined; m.catLevels = catLevels || undefined;
    if (cats && cats.length) { m.cats = cats; if (v2) m.catNums = catNums || undefined; }
    /* no labels, or all of them in hidden rows or columns: the points are numbered, as in Excel (catsHidden: the
       file's cache of the labels stays empty) */
    else if (cats) { m.cats = Array.from({ length: Math.max(0, ...m.series.map((s) => s.vals.length)) }, (_, i) => String(i + 1)); m.catsHidden = true; }
    else if (!chart.series.some((s) => s.catRef)) { const n = Math.max(0, ...m.series.map((s) => s.vals.length)); if (!chart.cats || chart.cats.length !== n) m.cats = Array.from({ length: n }, (_, i) => String(i + 1)); }
    return m;
  };
  /** an <svg> for chart drawing d at w × h CSS pixels */
  XC.render = function (chart, wb, sh, w, h, z) {
    if (L.render && !L.render.fillCSS) L.render.fillCSS = (f) => (f && f.t === 'solid' ? f.color || f.c || '#FFFFFF' : 'none');
    const m = XC.resolve(chart, wb, sh);
    if (m.v === 2) {
      /* drawn in points (common/chart-draw.js), shown at the drawing's size in pixels */
      if (!m.bg) m.bg = { t: 'solid', c: '#FFFFFF', a: 1, color: '#FFFFFF' };
      const pt = (x) => (x / (z || 1)) * 0.75;
      const svg = L.chart.render(m, pt(w), pt(h), null);
      svg.setAttribute('width', w); svg.setAttribute('height', h);
      return svg;
    }
    m.fsz = Math.max(6, (chart.fsz || 10) * (96 / 72) * (z || 1));
    if (!m.bg) m.bg = { t: 'solid', color: '#FFFFFF' };
    if (!chart.imported && !m.plotBg) m.plotBg = { t: 'solid', color: '#C0C0C0' };
    return L.chart.render(m, w, h, null);
  };

  /** a chart edited here, which Ledger saves from the simple fields (kind, series, colours…): the model it draws becomes
      that too, so what is shown is what is saved (a chart read from a file is drawn from its full model until then) */
  XC.plain = function (chart) {
    if (!chart || chart.v !== 2) return Object.assign({}, chart);
    const KEEP = ['kind', 'title', 'legend', 'gridY', 'labels', 'fsz', 'cats', 'axTitleX', 'axTitleY', 'numFmt', 'axisFmt', 'catRot', 'pieColors', 'imported', 'refs', 'cacheCats', 'dirty'];
    const o = {};
    for (const k of KEEP) if (chart[k] !== undefined) o[k] = chart[k];
    const fill = (f) => (f && f.t === 'solid' ? { t: 'solid', color: f.color || f.c } : f && f.t === 'none' ? { t: 'none' } : undefined);
    if (fill(chart.bg)) o.bg = fill(chart.bg);
    if (fill(chart.plotBg)) o.plotBg = fill(chart.plotBg);
    if (chart.view3D) o.view3D = true;
    o.series = (chart.series || []).map((sr) => {
      const x = { name: sr.name, vals: sr.vals, color: sr.color, nameRef: sr.nameRef, catRef: sr.catRef, valRef: sr.valRef, cacheVals: sr.cacheVals };
      if (sr.overlay) x.overlay = sr.overlay;
      return x;
    });
    return o;
  };

  /* ------------------------------------------------------------ reference maintenance */
  function mapRefs(chart, fn) {
    const memo = new Map();
    const conv = (t) => {
      if (t == null) return t;
      if (memo.has(t)) return memo.get(t);
      let out = t;
      try { const r = fn(F.parse(t)); if (r && r.changed) out = F.toText(r.ast); } catch (e) { out = t; }
      memo.set(t, out);
      return out;
    };
    const refs = chart.refs?.map(conv);
    const series = chart.series?.map(s => {
      const updated = {};
      for (const key of ['nameRef', 'catRef', 'valRef']) if (s[key] && conv(s[key]) !== s[key]) updated[key] = conv(s[key]);
      return Object.keys(updated).length ? { ...s, ...updated } : s;
    });
    if (![...memo].some(([old, now]) => old !== now)) return chart;
    return { ...chart, refs, series };
  }
  XC.adjust = (chart, fn) => mapRefs(chart, fn);
  XC.rename = (chart, from, to) => mapRefs(chart, (ast) => F.renameSheet(ast, from, to));
  XC.patchRefs = function (xml, refs) {
    let i = 0;
    return xml.replace(/<((?:\w+:)?f)>([\s\S]*?)<\/\1>/g, (m, tag, body) => { const r = refs[i++]; return r == null ? m : `<${tag}>${L.xml.esc(r)}</${tag}>`; });
  };

  /* ------------------------------------------------------------ writing */
  const esc = L.xml.esc;
  const hex = (c) => String(c || '#000000').replace('#', '').toUpperCase();
  function cacheXml(kind, vals, fmt) {
    if (kind === 'num') return `<c:numCache><c:formatCode>${esc(fmt || 'General')}</c:formatCode><c:ptCount val="${esc(vals.length)}"/>` + vals.map((v, i) => (typeof v === 'number' && isFinite(v) ? `<c:pt idx="${esc(i)}"><c:v>${v}</c:v></c:pt>` : '')).join('') + '</c:numCache>';
    return `<c:strCache><c:ptCount val="${esc(vals.length)}"/>` + vals.map((v, i) => `<c:pt idx="${esc(i)}"><c:v>${esc(v == null ? '' : v)}</c:v></c:pt>`).join('') + '</c:strCache>';
  }
  const richTitle = (text, sz, bold) => `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${esc(sz)}" b="${bold ? 1 : 0}"/></a:pPr><a:r><a:rPr lang="en-US" sz="${esc(sz)}" b="${bold ? 1 : 0}"/><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  const richTitleV = (text) => `<c:title><c:tx><c:rich><a:bodyPr rot="-5400000" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1000" b="1"/><a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  XC.toXml = function (chart, wb, d) {
    const sh = d && d.sheet ? d.sheet : wb.sheets[wb.active];
    const m = XC.resolve(chart, wb, sh);
    const k = chart.kind || 'col';
    const isPie = k === 'pie' || k === 'doughnut', isScatter = k === 'scatter' || k === 'scatterLines';
    const barDir = /^bar/.test(k) ? 'bar' : 'col';
    const grouping = /Pct$/.test(k) ? 'percentStacked' : /Stacked$/.test(k) ? 'stacked' : /^(line|area)/.test(k) ? 'standard' : 'clustered';
    let ser = '';
    m.series.forEach((s, i) => {
      const col = hex(s.color || PAL2003[i % 8]);
      const name = s.nameRef ? `<c:tx><c:strRef><c:f>${esc(s.nameRef)}</c:f>${cacheXml('str', [s.name])}</c:strRef></c:tx>` : `<c:tx><c:v>${esc(s.name || 'Series' + (i + 1))}</c:v></c:tx>`;
      const isLine = /^line/.test(k) || isScatter;
      const sp = k === 'scatter' ? '<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr>' : isLine ? `<c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${esc(col)}"/></a:solidFill></a:ln></c:spPr>` : `<c:spPr><a:solidFill><a:srgbClr val="${esc(col)}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr>`;
      let marker = '';
      if (k === 'line' || k === 'lineStacked') marker = '<c:marker><c:symbol val="none"/></c:marker>';
      else if (/^line|scatter/.test(k)) marker = `<c:marker><c:symbol val="square"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="${esc(col)}"/></a:solidFill></c:spPr></c:marker>`;
      let dpts = '';
      if (isPie) dpts = (m.cats || []).map((_, j) => `<c:dPt><c:idx val="${esc(j)}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${esc(hex((chart.pieColors && chart.pieColors[j]) || PAL2003[j % PAL2003.length]))}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr></c:dPt>`).join('');
      const cats = m.catsHidden ? [] : m.cats || [];
      const catEl = isScatter ? 'c:xVal' : 'c:cat';
      const valEl = isScatter ? 'c:yVal' : 'c:val';
      const catNum = !m.catTexts && (isScatter || cats.every((x) => typeof x === 'number'));
      /* labels of several levels as Excel writes them: a level for each label column or heading row, the one next to the
         data first, empty cells left out */
      const lvls = m.catLevels ? `<c:multiLvlStrRef><c:f>${esc(s.catRef)}</c:f><c:multiLvlStrCache><c:ptCount val="${esc(m.catLevels[0].length)}"/>` +
        m.catLevels.map((lv) => '<c:lvl>' + lv.map((t, j) => (t === '' ? '' : `<c:pt idx="${esc(j)}"><c:v>${esc(t)}</c:v></c:pt>`)).join('') + '</c:lvl>').join('') + '</c:multiLvlStrCache></c:multiLvlStrRef>' : '';
      const catXml = s.catRef ? `<${catEl}>${lvls || (catNum ? `<c:numRef><c:f>${esc(s.catRef)}</c:f>${cacheXml('num', cats.map(Number))}</c:numRef>` : `<c:strRef><c:f>${esc(s.catRef)}</c:f>${cacheXml('str', m.catTexts || cats)}</c:strRef>`)}</${catEl}>` : '';
      const valXml = `<${valEl}>${s.valRef ? `<c:numRef><c:f>${esc(s.valRef)}</c:f>${cacheXml('num', s.vals)}</c:numRef>` : `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${esc(s.vals.length)}"/>${s.vals.map((v, j) => `<c:pt idx="${esc(j)}"><c:v>${v}</c:v></c:pt>`).join('')}</c:numLit>`}</${valEl}>`;
      const labels = chart.labels ? '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="' + (isPie ? 0 : 1) + '"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="' + (isPie ? 1 : 0) + '"/><c:showBubbleSize val="0"/></c:dLbls>' : '';
      ser += `<c:ser><c:idx val="${esc(i)}"/><c:order val="${esc(i)}"/>${name}${sp}${isLine ? marker : ''}${dpts}${labels}${catXml}${valXml}${isLine && !isScatter ? '<c:smooth val="0"/>' : isScatter ? '<c:smooth val="0"/>' : ''}</c:ser>`;
    });
    const AX1 = 50010001, AX2 = 50010002;
    let plotType;
    if (isPie) plotType = k === 'pie' ? `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>` : `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
    else if (isScatter) plotType = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}<c:axId val="${esc(AX1)}"/><c:axId val="${esc(AX2)}"/></c:scatterChart>`;
    else if (/^line/.test(k)) plotType = `<c:lineChart><c:grouping val="${k === 'lineStacked' ? 'stacked' : 'standard'}"/><c:varyColors val="0"/>${ser}<c:marker val="1"/><c:axId val="${esc(AX1)}"/><c:axId val="${esc(AX2)}"/></c:lineChart>`;
    else if (/^area/.test(k)) plotType = `<c:areaChart><c:grouping val="${k === 'areaStacked' ? 'stacked' : 'standard'}"/><c:varyColors val="0"/>${ser}<c:axId val="${esc(AX1)}"/><c:axId val="${esc(AX2)}"/></c:areaChart>`;
    else plotType = `<c:barChart><c:barDir val="${esc(barDir)}"/><c:grouping val="${esc(grouping)}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="150"/>${grouping !== 'clustered' ? '<c:overlap val="100"/>' : ''}<c:axId val="${esc(AX1)}"/><c:axId val="${esc(AX2)}"/></c:barChart>`;
    const grid = chart.gridY !== false ? '<c:majorGridlines><c:spPr><a:ln w="3175"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' : '';
    const axLine = '<c:spPr><a:ln w="3175"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>';
    const horizBar = barDir === 'bar' && !isScatter && !/^(line|area)/.test(k);
    let axes = '';
    if (!isPie) {
      const catPos = horizBar ? 'l' : 'b', valPos = horizBar ? 'b' : 'l';
      const xTitle = chart.axTitleX ? (horizBar ? richTitleV(chart.axTitleX) : richTitle(chart.axTitleX, 1000, true)) : '';
      const yTitle = chart.axTitleY ? (horizBar ? richTitle(chart.axTitleY, 1000, true) : richTitleV(chart.axTitleY)) : '';
      if (isScatter) {
        axes = `<c:valAx><c:axId val="${esc(AX1)}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${xTitle}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${axLine}<c:crossAx val="${esc(AX2)}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>` +
          `<c:valAx><c:axId val="${esc(AX2)}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${grid}${yTitle}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${axLine}<c:crossAx val="${esc(AX1)}"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
      } else {
        axes = `<c:catAx><c:axId val="${esc(AX1)}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${esc(catPos)}"/>${xTitle}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${axLine}<c:crossAx val="${esc(AX2)}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
          `<c:valAx><c:axId val="${esc(AX2)}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${esc(valPos)}"/>${grid}${yTitle}<c:numFmt formatCode="${/Pct$/.test(k) ? '0%' : 'General'}" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${axLine}<c:crossAx val="${esc(AX1)}"/><c:crosses val="autoZero"/><c:crossBetween val="${/^area/.test(k) ? 'midCat' : 'between'}"/></c:valAx>`;
      }
    }
    const plotFill = chart.plotBg && chart.plotBg.t === 'solid' ? `<c:spPr><a:solidFill><a:srgbClr val="${esc(hex(chart.plotBg.color))}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln></c:spPr>` : !chart.imported && !isPie ? '<c:spPr><a:solidFill><a:srgbClr val="C0C0C0"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln></c:spPr>' : '';
    const legend = chart.legend && chart.legend !== 'none' ? `<c:legend><c:legendPos val="${esc(chart.legend)}"/><c:overlay val="0"/><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="3175"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr></c:legend>` : '';
    const title = chart.title ? richTitle(chart.title, 1200, true) : '';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<c:roundedCorners val="0"/><c:chart>' + title + `<c:autoTitleDeleted val="${title ? 0 : 1}"/>` + `<c:plotArea><c:layout/>${plotType}${axes}${plotFill}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
      `<c:spPr><a:solidFill><a:srgbClr val="${esc(hex((chart.bg && chart.bg.color) || '#FFFFFF'))}"/></a:solidFill><a:ln w="3175"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr>` +
      '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="0" i="0"><a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>' +
      '<c:printSettings><c:headerFooter/><c:pageMargins b="1" l="0.75" r="0.75" t="1" header="0.5" footer="0.5"/><c:pageSetup/></c:printSettings></c:chartSpace>';
  };

  /* ------------------------------------------------------------ building a chart from a range */
  /** the rows and columns of the table that the areas of a multiple selection make up (a label column and the value
      columns picked with Ctrl): every row of it crosses every column of it in exactly one area; null when they don't */
  function tableOf(areas) {
    const seq = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i);
    if (areas.length === 1) return { rows: seq(areas[0].r1, areas[0].r2), cols: seq(areas[0].c1, areas[0].c2) };
    const line = (k1, k2) => { const s = new Set(); for (const a of areas) for (let i = a[k1]; i <= a[k2]; i++) s.add(i); return [...s].sort((x, y) => x - y); };
    let cells = 0;
    for (let i = 0; i < areas.length; i++) {
      const a = areas[i];
      cells += (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1);
      for (let j = 0; j < i; j++) { const b = areas[j]; if (a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2) return null; }
    }
    const rows = line('r1', 'r2'), cols = line('c1', 'c2');
    return cells === rows.length * cols.length ? { rows, cols } : null;
  }
  /** Series from a data range, read as Excel reads the Chart Wizard's range (measured on Excel 2016's SetSourceData,
   *  2026-12-18; the cases are tests/ledger/chart-range.test.js). `rg` is a range or the areas of a multiple selection
   *  (one table together, else only the first counts); `byRows` null lets the data decide; `kind` is the chart type.
   *  - The top-left cell empty: as many label columns as the first row has empty cells at its start, as many heading
   *    rows as the first column has (counted inside the area that cell is in).
   *  - Otherwise the last row tells the label columns, all those up to its last cell of text or a date, and the last
   *    column the heading rows in the same way; one row and one column always stay data.
   *  - Series go by columns when the data has more rows than columns, else by rows; but dates go on the category axis:
   *    by columns when the first label column holds dates, by rows when the first heading row does (not after an
   *    empty top-left cell).
   *  - Several label columns or heading rows make categories of several levels and names of several cells. They are a
   *    block of the sheet, from the selection's first column (row) on: where a multiple selection left a gap among
   *    them, Excel takes the columns in the gap, not the selected ones. The series' cells are the selected ones
   *    outside the blocks.
   *  - XY (Scatter) without labels takes its X values from the first column (the first row, by rows).
   *  Returns { series, byRows, heads, labels } */
  XC.fromRange = function (sh, rg, byRows, kind) {
    const areas = Array.isArray(rg) ? rg : [rg];
    const { rows, cols } = tableOf(areas) || tableOf(areas.slice(0, 1));
    const R = rows.length, N = cols.length;
    const cell = (i, j) => sh.get(rows[i], cols[j]);
    const val = (i, j) => C.cellValue(sh, rows[i], cols[j]);
    /* a formula's "" is text to Excel, not an empty cell */
    const made = (i, j) => { const x = cell(i, j); return !!x && x.f != null; };
    const empty = (i, j) => { const v = val(i, j); return v == null || (v === '' && !made(i, j)); };
    const isDate = (i, j) => typeof val(i, j) === 'number' && L.numfmt.isDate(L.layout.styleOf(sh, rows[i], cols[j], cell(i, j)).nf || 'General');
    const label = (i, j) => (typeof val(i, j) === 'string' ? !empty(i, j) : isDate(i, j));
    let heads = 0, labels = 0, dated = null;
    if (empty(0, 0)) {
      const first = areas.find((a) => a.r1 <= rows[0] && rows[0] <= a.r2 && a.c1 <= cols[0] && cols[0] <= a.c2) || areas[0];
      const wide = Math.min(N - 1, first.c2 - cols[0] + 1), tall = Math.min(R - 1, first.r2 - rows[0] + 1);
      while (labels < wide && empty(0, labels)) labels++;
      while (heads < tall && empty(heads, 0)) heads++;
    } else {
      for (let j = N - 1; j >= 0 && !labels; j--) if (label(R - 1, j)) labels = Math.min(j + 1, N - 1);
      for (let i = R - 1; i >= 0 && !heads; i--) if (label(i, N - 1)) heads = Math.min(i + 1, R - 1);
      dated = labels && isDate(R - 1, 0) ? 'cols' : heads && isDate(0, N - 1) ? 'rows' : null;
    }
    if (byRows == null) byRows = dated ? dated === 'rows' : !(R - heads > N - labels);
    const text = (r, c) => (L.csv ? L.csv.cellText(sh, r, c) : String(C.cellValue(sh, r, c) == null ? '' : C.cellValue(sh, r, c)));
    /* references name runs of rows and columns: one range, or a union when a multiple selection left gaps */
    const runs = (list) => { const out = []; for (const x of list) { const last = out[out.length - 1]; if (last && last[1] + 1 === x) last[1] = x; else out.push([x, x]); } return out; };
    const q = (rr, cr) => {
      const parts = [];
      for (const [r1, r2] of rr) for (const [c1, c2] of cr) parts.push(F.quoteSheet(sh.name) + '!' + F.absRangeName({ r1, c1, r2, c2 }));
      return parts.length > 1 ? '(' + parts.join(',') + ')' : parts[0];
    };
    const one = (x) => [[x, x]];
    /* the blocks of heading rows and label columns, and the selected rows and columns outside them */
    const headEnd = rows[0] + heads - 1, labelEnd = cols[0] + labels - 1;
    const headRuns = [[rows[0], headEnd]], labelRuns = [[cols[0], labelEnd]];
    const rowRuns = runs(rows.filter((r) => r > headEnd)), colRuns = runs(cols.filter((c) => c > labelEnd));
    const scatter = kind === 'scatter';
    const series = [];
    if (!byRows) {
      const xs = scatter && !labels && N > 1 ? 1 : 0;
      const catRef = labels ? q(rowRuns, labelRuns) : xs ? q(rowRuns, one(cols[0])) : null;
      for (let j = labels + xs; j < N; j++) {
        const name = []; for (let r = rows[0]; r <= headEnd; r++) if (text(r, cols[j])) name.push(text(r, cols[j]));
        series.push({ nameRef: heads ? q(headRuns, one(cols[j])) : null, name: heads ? name.join(' ') : 'Series' + (series.length + 1), catRef, valRef: q(rowRuns, one(cols[j])), vals: [] });
      }
    } else {
      const xs = scatter && !heads && R > 1 ? 1 : 0;
      const catRef = heads ? q(headRuns, colRuns) : xs ? q(one(rows[0]), colRuns) : null;
      for (let i = heads + xs; i < R; i++) {
        const name = []; for (let c = cols[0]; c <= labelEnd; c++) if (text(rows[i], c)) name.push(text(rows[i], c));
        series.push({ nameRef: labels ? q(one(rows[i]), labelRuns) : null, name: labels ? name.join(' ') : 'Series' + (series.length + 1), catRef, valRef: q(one(rows[i]), colRuns), vals: [] });
      }
    }
    series.forEach((s, i) => { s.color = PAL2003[i % 8]; });
    return { series, byRows, heads, labels };
  };

  /* ------------------------------------------------------------ Chart Wizard */
  const TYPES = [
    { id: 'column', label: 'Column|chart', subs: [['col', 'Clustered Column'], ['colStacked', 'Stacked Column'], ['colPct', L.N('100% Stacked Column')]] },
    { id: 'bar', label: 'Bar|chart', subs: [['bar', 'Clustered Bar'], ['barStacked', 'Stacked Bar']] },
    { id: 'line', label: 'Line|chart', subs: [['line', L.N('Line|chart')], ['lineMarkers', 'Line with markers displayed at each data value']] },
    { id: 'pie', label: 'Pie|chart', subs: [['pie', L.N('Pie|chart')]] },
    { id: 'scatter', label: 'XY (Scatter)', subs: [['scatter', 'Scatter. Compares pairs of values.']] },
    { id: 'area', label: 'Area|chart', subs: [['area', L.N('Area|chart')], ['areaStacked', 'Stacked Area']] },
    { id: 'doughnut', label: 'Doughnut', subs: [['doughnut', L.N('Doughnut')]] },
  ];
  /** a chart sub-type's name (English, shown translated) */
  const subName = (k) => { for (const t of TYPES) for (const [id, l] of t.subs) if (id === k) return l; return k; };
  const typeIcon = (kind) => {
    const s = 40;
    const bars = (pts, horiz) => pts.map(([x, y, w, hh, col]) => (horiz ? `<rect x="${esc(y)}" y="${esc(x)}" width="${esc(hh)}" height="${esc(w)}" fill="${esc(col)}" stroke="#000" stroke-width=".5"/>` : `<rect x="${esc(x)}" y="${s - 4 - hh - y}" width="${esc(w)}" height="${esc(hh)}" fill="${esc(col)}" stroke="#000" stroke-width=".5"/>`)).join('');
    const c1 = '#9999FF', c2 = '#993366', c3 = '#FFFFCC';
    let body = '';
    switch (kind) {
      case 'col': body = bars([[6, 0, 5, 14, c1], [11, 0, 5, 22, c2], [20, 0, 5, 18, c1], [25, 0, 5, 28, c2]]); break;
      case 'colStacked': body = bars([[8, 0, 8, 12, c1], [8, 12, 8, 8, c2], [22, 0, 8, 18, c1], [22, 18, 8, 10, c2]]); break;
      case 'colPct': body = bars([[8, 0, 8, 18, c1], [8, 18, 8, 14, c2], [22, 0, 8, 10, c1], [22, 10, 8, 22, c2]]); break;
      case 'bar': body = bars([[6, 4, 5, 14, c1], [11, 4, 5, 22, c2], [20, 4, 5, 18, c1], [25, 4, 5, 28, c2]], true); break;
      case 'barStacked': body = bars([[8, 4, 8, 12, c1], [8, 16, 8, 8, c2], [22, 4, 8, 18, c1], [22, 22, 8, 10, c2]], true); break;
      case 'line': case 'lineMarkers': body = `<polyline points="4,30 14,20 24,24 36,8" fill="none" stroke="#000080" stroke-width="1.5"/><polyline points="4,34 14,28 24,30 36,22" fill="none" stroke="#FF00FF" stroke-width="1.5"/>` + (kind === 'lineMarkers' ? [[4, 30], [14, 20], [24, 24], [36, 8]].map(([x, y]) => `<rect x="${x - 2}" y="${y - 2}" width="4" height="4" fill="#000080"/>`).join('') : ''); break;
      case 'pie': body = `<circle cx="20" cy="20" r="14" fill="${esc(c1)}" stroke="#000" stroke-width=".5"/><path d="M20,20 L20,6 A14,14 0 0 1 33,25 Z" fill="${esc(c2)}" stroke="#000" stroke-width=".5"/><path d="M20,20 L33,25 A14,14 0 0 1 14,33 Z" fill="${esc(c3)}" stroke="#000" stroke-width=".5"/>`; break;
      case 'doughnut': body = `<circle cx="20" cy="20" r="14" fill="${esc(c1)}" stroke="#000" stroke-width=".5"/><path d="M20,20 L20,6 A14,14 0 0 1 33,25 Z" fill="${esc(c2)}" stroke="#000" stroke-width=".5"/><circle cx="20" cy="20" r="6" fill="#fff" stroke="#000" stroke-width=".5"/>`; break;
      case 'scatter': body = [[6, 30], [10, 24], [16, 26], [22, 14], [28, 16], [34, 8]].map(([x, y]) => `<rect x="${x - 2}" y="${y - 2}" width="4" height="4" fill="#000080"/>`).join(''); break;
      case 'area': case 'areaStacked': body = `<polygon points="4,36 4,20 16,12 26,18 36,6 36,36" fill="${esc(c1)}" stroke="#000" stroke-width=".5"/><polygon points="4,36 4,28 16,24 26,28 36,20 36,36" fill="${esc(c2)}" stroke="#000" stroke-width=".5"/>`; break;
      default: break;
    }
    return `<svg width="${esc(s)}" height="${esc(s)}" viewBox="0 0 ${esc(s)} ${esc(s)}"><rect x="0" y="0" width="${esc(s)}" height="${esc(s)}" fill="#fff"/>${body}</svg>`;
  };
  const CW = (L.chartWizard = {});
  CW.TYPES = TYPES;
  CW.typeIcon = typeIcon;
  CW.typeMenu = function (at) {
    const d = L.grid.selectedObject();
    const kinds = TYPES.flatMap((t) => t.subs.map((s) => s[0]));
    L.ui.openMenu([{ custom: (close) => {
      const g = L.h('div', { class: 'ctype-grid' });
      for (const k of kinds) { const b = L.h('button', { type: 'button', class: 'ctype-b', html: typeIcon(k), 'data-tip': subName(k), 'aria-label': subName(k) }); b.addEventListener('click', () => { close(); if (d && d.kind === 'chart' && d.chart) CW.setKind(d, k); }); g.appendChild(b); }
      return g;
    } }], at);
  };
  CW.setKind = function (d, kind) {
    const sh = L.grid.sheet();
    const nc = Object.assign(XC.plain(d.chart), { kind, dirty: true });
    const nd = Object.assign({}, d, { chart: nc });
    L.ops.tx(sh.wb, 'Chart Type', () => L.ops.setDrawings(sh, sh.drawings.map((x) => (x === d ? nd : x))));
    L.grid.selectObject(nd); L.grid.syncObjects(true);
  };
  /**
   * The four-step Chart Wizard. opts: {sheet: true to start with "As new sheet", edit: drawing to edit}
   */
  CW.open = function (opts) {
    opts = opts || {};
    const ui = L.ui, h = L.h, G = L.grid;
    const sh = G.sheet(), wb = G.wb;
    const editing = opts.edit || null;
    /* the selection: every area of a multiple one (a label column and the value columns picked with Ctrl); one cell
       stands for the list around it */
    let areas = (G.ranges().length > 1 ? G.ranges() : [G.range()]).map((x) => O_clip(sh, x));
    if (areas.length > 1 && !tableOf(areas)) areas = areas.slice(0, 1);   // no table together: the first one, as the series are read
    if (areas.length === 1 && areas[0].r1 === areas[0].r2 && areas[0].c1 === areas[0].c2) areas = [L.ops.currentRegion(sh, areas[0].r1, areas[0].c1)];
    const rg = { r1: Math.min(...areas.map((a) => a.r1)), c1: Math.min(...areas.map((a) => a.c1)), r2: Math.max(...areas.map((a) => a.r2)), c2: Math.max(...areas.map((a) => a.c2)) };
    const st = {
      kind: editing ? editing.chart.kind : 'col', step: 1,
      range: editing ? null : areas.map((a) => F.quoteSheet(sh.name) + '!' + F.absRangeName(a)).join(','), byRows: null,
      title: editing ? editing.chart.title || '' : '', axX: editing ? editing.chart.axTitleX || '' : '', axY: editing ? editing.chart.axTitleY || '' : '',
      gridY: editing ? editing.chart.gridY !== false : true, legend: editing ? editing.chart.legend || 'none' : 'r', labels: editing ? !!editing.chart.labels : false,
      where: opts.sheet ? 'sheet' : 'object', sheetName: wb.nextSheetName('Chart'),
      series: editing ? editing.chart.series.map((s) => Object.assign({}, s)) : null,
    };
    const body = h('div', { class: 'cw' });
    const stepBox = h('div', { class: 'cw-step' });
    const preview = h('div', { class: 'cw-preview' });
    body.append(stepBox, preview);
    const model = () => {
      let series = st.series;
      if (!editing || st.rangeChanged) {
        const p = parseRange(st.range);
        if (p) { const fr = XC.fromRange(p.sheet, p.areas, st.byRows, st.kind); series = fr.series; if (st.byRows == null) st.byRows = fr.byRows; }
        else series = [];
      }
      return { kind: st.kind, title: st.title, axTitleX: st.axX, axTitleY: st.axY, gridY: st.gridY, legend: st.legend, labels: st.labels, series: series || [], cats: [], fsz: 10 };
    };
    /* the range typed or selected: one range, or several on one sheet with commas between them */
    function parseRange(t) {
      if (!t) return null;
      try {
        /* several ranges come with commas between them, as Excel shows them; a union is written in parentheses */
        const text = String(t).trim().replace(/^=/, '');
        let ast;
        try { ast = F.parse(text); } catch (e) { ast = F.parse('(' + text + ')'); }
        const v = C.ev(ast, C.ctx(wb, sh, 0, 0));
        const list = v instanceof C.RefList ? v.list : [v];
        if (!list.length || !list.every((a) => a instanceof C.Ref && a.sheet === list[0].sheet)) return null;
        return { sheet: list[0].sheet, areas: list.map((a) => O_clip(a.sheet, a)) };
      } catch (e) { return null; }
    }
    function drawPreview() {
      preview.textContent = '';
      const m = model();
      if (!m.series.length) { preview.appendChild(h('div', { class: 'cw-empty', text: 'Select the data range for the chart.' })); return; }
      try { preview.appendChild(XC.render(m, wb, sh, 300, 200, 0.75)); } catch (e) { preview.appendChild(h('div', { text: String(e.message || e) })); }
    }
    function step1() {
      stepBox.textContent = '';
      const list = h('div', { class: 'cw-types', role: 'listbox' });
      const subs = h('div', { class: 'cw-subs' });
      const desc = h('div', { class: 'cw-desc' });
      let curType = TYPES.find((t) => t.subs.some((s) => s[0] === st.kind)) || TYPES[0];
      const drawSubs = () => {
        subs.textContent = '';
        for (const [k, label] of curType.subs) {
          const b = h('button', { type: 'button', class: 'cw-sub' + (k === st.kind ? ' on' : ''), html: typeIcon(k), 'aria-label': label });
          b.addEventListener('click', () => { st.kind = k; desc.textContent = L.t(label); drawSubs(); drawPreview(); });
          subs.appendChild(b);
        }
        const cur = curType.subs.find((s) => s[0] === st.kind);
        desc.textContent = cur ? L.t(cur[1]) : '';
      };
      for (const t of TYPES) {
        const it = h('div', { class: 'cw-type' + (t === curType ? ' on' : ''), role: 'option', html: typeIcon(t.subs[0][0]).replace(/width="40" height="40"/, 'width="20" height="20"') + `<span>${L.esc(L.t(t.label))}</span>` });
        it.addEventListener('click', () => { curType = t; if (!t.subs.some((s) => s[0] === st.kind)) st.kind = t.subs[0][0]; L.$$('.cw-type', list).forEach((x) => x.classList.toggle('on', x === it)); drawSubs(); drawPreview(); });
        list.appendChild(it);
      }
      stepBox.append(h('div', { class: 'cw-cols' }, h('div', { class: 'col' }, h('label', { text: 'Chart type:' }), list), h('div', { class: 'col' }, h('label', { text: 'Chart sub-type:' }), subs, desc)));
      drawSubs();
    }
    function step2() {
      stepBox.textContent = '';
      const inp = h('input', { type: 'text', value: st.range || '', style: 'width:100%' });
      inp.addEventListener('change', () => { st.range = inp.value; st.rangeChanged = true; st.byRows = null; drawPreview(); });
      const rows = ui.radio('cw-by', '&Rows', st.byRows === true, () => { st.byRows = true; st.rangeChanged = true; drawPreview(); });
      const cols = ui.radio('cw-by', 'Colu&mns', st.byRows !== true, () => { st.byRows = false; st.rangeChanged = true; drawPreview(); });
      stepBox.append(ui.field('&Data range:', inp), h('div', { class: 'row', style: 'gap:16px' }, h('span', { text: 'Series in:' }), rows, cols));
      if (editing && !st.rangeChanged) stepBox.appendChild(h('div', { class: 'hint', text: 'Leave the range empty to keep the chart\'s current series.' }));
    }
    function step3() {
      stepBox.textContent = '';
      const tIn = (key, label) => { const i = h('input', { type: 'text', value: st[key], style: 'width:100%' }); i.addEventListener('input', () => { st[key] = i.value; drawPreview(); }); return ui.field(label, i); };
      const titles = h('div', { class: 'col' }, tIn('title', 'Chart &title:'), tIn('axX', '&Category (X) axis:'), tIn('axY', '&Value (Y) axis:'));
      const grid = h('div', { class: 'col' }, ui.check('&Major gridlines (Value axis)', st.gridY, (v) => { st.gridY = v; drawPreview(); }));
      const leg = h('div', { class: 'col' }, ui.check('&Show legend', st.legend !== 'none', (v) => { st.legend = v ? 'r' : 'none'; drawPreview(); }),
        ...[['b', '&Bottom'], ['tr', 'C&orner'], ['t', 'To&p'], ['r', '&Right'], ['l', '&Left']].map(([k, l]) => ui.radio('cw-leg', l, st.legend === k, () => { st.legend = k; drawPreview(); })));
      const lab = h('div', { class: 'col' }, ui.check('&Value', st.labels, (v) => { st.labels = v; drawPreview(); }));
      stepBox.appendChild(ui.tabs([{ label: 'Titles', body: titles }, { label: 'Gridlines|chart', body: grid }, { label: 'Legend', body: leg }, { label: 'Data Labels', body: lab }]));
    }
    function step4() {
      stepBox.textContent = '';
      const nm = h('input', { type: 'text', value: st.sheetName, style: 'width:180px' });
      nm.addEventListener('input', () => { st.sheetName = nm.value; });
      stepBox.append(h('div', { text: 'Place chart:' }),
        h('div', { class: 'row', style: 'gap:8px;margin:6px 0' }, ui.radio('cw-where', 'As new &sheet:', st.where === 'sheet', () => { st.where = 'sheet'; }), nm),
        h('div', { class: 'row', style: 'gap:8px;margin:6px 0' }, ui.radio('cw-where', 'As &object in:', st.where === 'object', () => { st.where = 'object'; }), h('span', { translate: 'no', text: sh.name })));
    }
    const steps = editing ? [step1, step2, step3] : [step1, step2, step3, step4];
    const titles = ['Chart Type', 'Chart Source Data', 'Chart Options', 'Chart Location'];
    return new Promise((resolve) => {
      let ok = false;
      const d = ui.dialog({
        title: L.t('Chart Wizard - Step {0} of {1} - {2}', 1, steps.length, L.t(titles[0])), body, width: 640,
        buttons: [
          { label: 'Cancel' },
          { label: '< &Back', onClick: () => { if (st.step > 1) { st.step--; show(); } return false; } },
          { label: '&Next >', onClick: () => { if (st.step < steps.length) { st.step++; show(); } return false; } },
          { label: '&Finish', primary: true, onClick: () => { ok = true; } },
        ],
      });
      function show() { steps[st.step - 1](); d.el.querySelector('.dlg-ttl').textContent = L.t('Chart Wizard - Step {0} of {1} - {2}', st.step, steps.length, L.t(titles[st.step - 1])); d.buttons[1].disabled = st.step === 1; d.buttons[2].disabled = st.step === steps.length; drawPreview(); }
      show();
      d.done.then(() => {
        if (!ok) { resolve(null); return; }
        const m = model();
        if (!m.series.length) { ui.msg('The chart has no data. Select a range with numbers first.', { icon: 'warn' }); resolve(null); return; }
        const chart = Object.assign(editing ? XC.plain(editing.chart) : {}, m, { dirty: true, imported: editing ? editing.chart.imported : false });
        delete chart.refs;
        if (editing) {
          const nd = Object.assign({}, editing, { chart });
          L.ops.tx(wb, 'Chart Options', () => L.ops.setDrawings(sh, sh.drawings.map((x) => (x === editing ? nd : x))));
          G.selectObject(nd); G.syncObjects(true);
          resolve(nd); return;
        }
        if (st.where === 'sheet') {
          let name = (st.sheetName || '').trim() || wb.nextSheetName('Chart');
          if (wb.sheetByName(name)) name = wb.nextSheetName('Chart');
          let ns;
          L.ops.tx(wb, 'Insert Chart', () => {
            ns = L.ops.addSheet(wb, name, wb.active);
            ns.kind = 'chartsheet';
            ns.view.grid = false; ns.view.headings = false;
            L.ops.setDrawings(ns, [{ kind: 'chart', name: 'Chart 1', id: 2, chart, anchor: { type: 'abs', x: 0, y: 0, w: 640, h: 440 } }]);
          });
          wb.active = wb.sheets.indexOf(ns);
          L.app.renderTabs(); G.paint(true); G.syncObjects(true);
          resolve(ns); return;
        }
        const s = G.sel();
        const g = L.layout.geo(sh);
        const startC = Math.min(rg.c2 + 2, M.MAXC - 8), startR = Math.max(0, rg.r1);
        const dr = { kind: 'chart', name: 'Chart ' + (sh.drawings.filter((x) => x.kind === 'chart').length + 1), id: Math.max(1, ...sh.drawings.map((x) => x.id || 0)) + 1, chart, anchor: { type: 'two', editAs: 'twoCell', from: { r: startR, c: startC, rOff: 0, cOff: 0 }, to: { r: startR, c: startC, rOff: 0, cOff: 0 } } };
        /* about 5 × 3 inches, like Excel's default */
        const wpx = 480, hpx = 288;
        let cc = startC, acc = 0; while (acc + g.cols.size(cc) <= wpx && cc < M.MAXC - 1) { acc += g.cols.size(cc); cc++; }
        dr.anchor.to.c = cc; dr.anchor.to.cOff = (wpx - acc) * 0.75;
        let rr = startR; acc = 0; while (acc + g.rows.size(rr) <= hpx && rr < M.MAXR - 1) { acc += g.rows.size(rr); rr++; }
        dr.anchor.to.r = rr; dr.anchor.to.rOff = (hpx - acc) * 0.75;
        void s;
        L.ops.tx(wb, 'Insert Chart', () => L.ops.setDrawings(sh, sh.drawings.concat([dr])));
        G.selectObject(dr); G.syncObjects(true);
        L.app.updateToolbars();
        resolve(dr);
      });
    });
  };
  const O_clip = (sh, rg) => L.ops.clip(sh, rg);
})(typeof window !== 'undefined' ? window : globalThis);
