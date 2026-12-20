/* The chart part (c:chartSpace) written from a chart model: the simple model of the charts made here (charts.js) and
 * the model of the charts read from files (chart-read.js), once they are edited. Quire and Lectern save through it,
 * each with its own DrawingML writers, because their colours differ (Lectern's can be the design's).
 *   L.chart.xml(c, { clr(colour, alpha) -> the colour element, fill(fill) -> the fill element, line(line) -> a:ln })
 */
(function (root) {
  'use strict';
  const L = root.L, CH = L.chart;
  const X = L.xesc;
  const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

  CH.xml = function (c, dml) {
    const v2 = c.v === 2;
    const v = (x) => `<c:v>${X(x)}</c:v>`;
    const cats = c.cats || [];
    const strLit = (arr) => `<c:strLit><c:ptCount val="${X(arr.length)}"/>${arr.map((x, i) => `<c:pt idx="${X(i)}">${v(x == null ? '' : x)}</c:pt>`).join('')}</c:strLit>`;
    const numLit = (arr, fmt) => `<c:numLit><c:formatCode>${X(fmt || 'General')}</c:formatCode><c:ptCount val="${X(arr.length)}"/>${arr.map((x, i) => (x == null || x === '' || !isFinite(+x) ? '' : `<c:pt idx="${X(i)}">${v(+x)}</c:pt>`)).join('')}</c:numLit>`;
    const pal = L.chart.PALETTE;
    const series = c.series || [];
    const pie = c.kind === 'pie' || c.kind === 'doughnut';
    const g0 = (v2 && c.groups && c.groups[0]) || {};
    const font = c.font === '+mn' ? '+mn-lt' : c.font === '+mj' ? '+mj-lt' : c.font || (v2 ? '+mn-lt' : 'Arial');
    /* series formatting: Lectern's own charts keep the 2003 look (black outlines); imported ones keep theirs */
    const colOf = (s, i) => s.color || pal[i % pal.length];
    const spFill = (s, i) => {
      if (!v2) return `<c:spPr><a:solidFill>${dml.clr(colOf(s, i))}</a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr>`;
      const f = s.fill && s.fill.t !== 'img' ? dml.fill(s.fill) : `<a:solidFill>${dml.clr(colOf(s, i))}</a:solidFill>`;
      const ln = s.line ? dml.line(Object.assign({ c: colOf(s, i), w: 0.75 }, s.line)) : '';
      return `<c:spPr>${f}${ln}</c:spPr>`;
    };
    const spLine = (s, i) => {
      if (s.line && s.line.t === 'none') return '<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr>';
      const ln = Object.assign({ c: colOf(s, i), w: 2.25 }, s.line && s.line.t !== 'none' ? s.line : {});
      delete ln.t;
      return `<c:spPr>${dml.line(ln)}</c:spPr>`;
    };
    const markerXML = (s, i, sym) => {
      if (sym === 'none') return '<c:marker><c:symbol val="none"/></c:marker>';
      const m = s.marker || {};
      const f = m.fill && m.fill.t !== 'img' ? dml.fill(m.fill) : `<a:solidFill>${dml.clr(colOf(s, i))}</a:solidFill>`;
      const ln = dml.line(Object.assign({ c: colOf(s, i), w: 0.75 }, m.line && m.line.t !== 'none' ? m.line : {}));
      return `<c:marker><c:symbol val="${X(m.sym && m.sym !== 'auto' ? m.sym : sym || 'square')}"/><c:size val="${L.clamp(Math.round(m.size || (v2 ? 7 : 6)), 2, 72)}"/><c:spPr>${f}${ln}</c:spPr></c:marker>`;
    };
    const lblXML = (s) => {
      const on = v2 ? s.lbl : c.labels ? (pie ? { showPercent: true } : { showVal: true }) : null;
      if (!on) return '';
      const fmt = on.fmt || (!v2 && c.numFmt) || null;
      const b = (k) => `<c:${k} val="${on[k] ? 1 : 0}"/>`;
      /* label positions each chart type accepts */
      const POS = { __proto__: null, col: 'ctr inEnd inBase outEnd', bar: 'ctr inEnd inBase outEnd', colStacked: 'ctr inEnd inBase', barStacked: 'ctr inEnd inBase', colPct: 'ctr inEnd inBase', barPct: 'ctr inEnd inBase', line: 't b l r ctr', lineMarkers: 't b l r ctr', scatter: 't b l r ctr', bubble: 't b l r ctr', pie: 'bestFit ctr inEnd outEnd' }[c.kind] || '';
      const pos = on.pos && POS.split(' ').includes(on.pos) ? on.pos : null;
      return `<c:dLbls>${fmt ? `<c:numFmt formatCode="${X(fmt)}" sourceLinked="0"/>` : ''}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${pos ? `<c:dLblPos val="${X(pos)}"/>` : ''}${b('showLegendKey')}${b('showVal')}${b('showCatName')}${b('showSerName')}${b('showPercent')}${b('showBubbleSize')}</c:dLbls>`;
    };
    const head = (s, i) => `<c:idx val="${X(i)}"/><c:order val="${X(i)}"/><c:tx>${v(s.name || 'Series ' + (i + 1))}</c:tx>`;
    const catVal = (s) => `<c:cat>${strLit(cats)}</c:cat><c:val>${numLit(s.vals, s.fmt || (!v2 && c.numFmt))}</c:val>`;
    const xsOf = (s) => (s.xs && s.xs.length ? s.xs : cats.map((x, k) => (isFinite(parseFloat(x)) ? parseFloat(x) : k + 1)));
    const sers = (kind, keep) => series.map((s, i) => {
      if (keep && !keep(s, i)) return '';
      if (kind === 'overlay') return `<c:ser>${head(s, i)}${s.overlay === 'markers' ? '<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr>' : spLine(s, i)}${markerXML(s, i, s.overlay === 'line' ? 'none' : 'square')}${lblXML(s)}${catVal(s)}<c:smooth val="0"/></c:ser>`;
      if (kind === 'pie') {
        const dpts = cats.map((_, k) => {
          const pt = s.pts && s.pts[k];
          const f = pt && pt.fill && pt.fill.t !== 'img' ? dml.fill(pt.fill) : `<a:solidFill>${dml.clr((c.pieColors && c.pieColors[k]) || pal[k % pal.length])}</a:solidFill>`;
          const ln = v2 ? (s.line ? dml.line(Object.assign({ c: '#FFFFFF', w: 0.75 }, s.line)) : '') : '<a:ln w="6350"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>';
          return `<c:dPt><c:idx val="${X(k)}"/><c:bubble3D val="0"/>${pt && pt.expl ? `<c:explosion val="${Math.round(pt.expl)}"/>` : ''}<c:spPr>${f}${ln}</c:spPr></c:dPt>`;
        }).join('');
        return `<c:ser>${head(s, i)}${s.expl ? `<c:explosion val="${Math.round(s.expl)}"/>` : ''}${dpts}${lblXML(s)}${catVal(s)}</c:ser>`;
      }
      if (kind === 'line') return `<c:ser>${head(s, i)}${spLine(s, i)}${markerXML(s, i, c.kind === 'lineMarkers' ? (v2 ? 'circle' : 'square') : 'none')}${lblXML(s)}${catVal(s)}<c:smooth val="${s.smooth ? 1 : 0}"/></c:ser>`;
      if (kind === 'radar') return `<c:ser>${head(s, i)}${c.kind === 'radarFilled' ? spFill(s, i) : spLine(s, i)}${markerXML(s, i, c.kind === 'radarFilled' ? 'none' : 'circle')}${lblXML(s)}${catVal(s)}</c:ser>`;
      if (kind === 'scatter') return `<c:ser>${head(s, i)}${spLine(s, i)}${markerXML(s, i, 'square')}${lblXML(s)}<c:xVal>${numLit(xsOf(s))}</c:xVal><c:yVal>${numLit(s.vals, s.fmt)}</c:yVal><c:smooth val="${s.smooth ? 1 : 0}"/></c:ser>`;
      if (kind === 'bubble') return `<c:ser>${head(s, i)}${spFill(s, i)}<c:invertIfNegative val="0"/>${lblXML(s)}<c:xVal>${numLit(xsOf(s))}</c:xVal><c:yVal>${numLit(s.vals, s.fmt)}</c:yVal><c:bubbleSize>${numLit(s.sizes || s.vals.map(() => 1))}</c:bubbleSize><c:bubble3D val="0"/></c:ser>`;
      if (kind === 'area') return `<c:ser>${head(s, i)}${spFill(s, i)}${lblXML(s)}${catVal(s)}</c:ser>`;
      return `<c:ser>${head(s, i)}${spFill(s, i)}<c:invertIfNegative val="0"/>${lblXML(s)}${catVal(s)}</c:ser>`;
    }).join('');
    const AX1 = 50010001, AX2 = 50010002;
    const axIds = `<c:axId val="${X(AX1)}"/><c:axId val="${X(AX2)}"/>`;
    const ax = (v2 && c.ax) || {};
    const gridXML = (gl) => (gl && (gl.c || gl.w) ? `<c:majorGridlines><c:spPr>${dml.line(Object.assign({ c: '#D9D9D9', w: 0.75 }, gl))}</c:spPr></c:majorGridlines>` : '<c:majorGridlines/>');
    const grid = c.gridY !== false ? gridXML(ax.v && ax.v.grid) : '';
    const txPrXML = (o, rot) => {
      if (!o && rot == null) return '';
      o = o || {};
      const attrs = [];
      if (o.sz) attrs.push(`sz="${Math.round(o.sz * 100)}"`);
      if (o.b != null) attrs.push(`b="${o.b ? 1 : 0}"`);
      if (o.i != null) attrs.push(`i="${o.i ? 1 : 0}"`);
      const inner = o.color ? `<a:solidFill>${dml.clr(o.color)}</a:solidFill>` : '';
      return `<c:txPr><a:bodyPr${rot != null ? ` rot="${Math.round(rot * 60000)}" vert="horz"` : ''}/><a:lstStyle/><a:p><a:pPr><a:defRPr${attrs.length ? ' ' + attrs.join(' ') : ''}${inner ? `>${inner}</a:defRPr>` : '/>'}</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
    };
    const axLine = (a) => (v2 && a && a.line ? `<c:spPr>${dml.line(Object.assign({ c: '#868686', w: 0.75 }, a.line))}</c:spPr>` : '');
    /* an axis title: the axis's own in a chart from a file, with its size, weight, colour and direction; in the
       simple model the title of the axis that lies that way (axTitleX the horizontal one's). One up a vertical axis
       reads upwards unless the file turned it otherwise (the simple model: axTitleYHoriz, a title left level) */
    const axTitle = (a, pos) => {
      const upright = /[lr]/.test(pos), text = v2 ? a.title : upright ? c.axTitleY : c.axTitleX;
      if (!text || a.del) return '';
      const o = (v2 && a.titleTx) || {};
      /* only what the file said: a size or weight it left to Office's default stays there */
      const at = (o.sz ? ` sz="${Math.round(o.sz * 100)}"` : '') + (o.b != null ? ` b="${o.b ? 1 : 0}"` : '') + (o.i != null ? ` i="${o.i ? 1 : 0}"` : '');
      const rot = o.rot != null ? o.rot : upright ? (!v2 && c.axTitleYHoriz ? 0 : -90) : null;
      const col = o.color ? `<a:solidFill>${dml.clr(o.color)}</a:solidFill>` : '';
      return `<c:title><c:tx><c:rich><a:bodyPr${rot != null ? ` rot="${Math.round(rot * 60000)}" vert="horz"` : ''}/><a:lstStyle/>${String(text).split('\n').map((t) => `<a:p><a:pPr><a:defRPr${at}/></a:pPr><a:r><a:rPr lang="en-US"${at}${col ? `>${col}</a:rPr>` : '/>'}<a:t>${X(t)}</a:t></a:r></a:p>`).join('')}</c:rich></c:tx><c:overlay val="0"/></c:title>`;
    };
    const catAx = (pos, rev) => { const a = ax.c || {}; return `<c:catAx><c:axId val="${X(AX1)}"/><c:scaling><c:orientation val="${rev ? 'maxMin' : 'minMax'}"/></c:scaling><c:delete val="${a.del ? 1 : 0}"/><c:axPos val="${X(pos)}"/>${axTitle(a, pos)}<c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="${X(a.tick || 'out')}"/><c:minorTickMark val="none"/><c:tickLblPos val="${X(a.lblPos || 'nextTo')}"/>${axLine(a)}${txPrXML(v2 ? a.tx : null, c.catRot ? c.catRot : null)}<c:crossAx val="${X(AX2)}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`; };
    const valAx = (pos, id, cross, g, fmtDef, a, crossBetween) => {
      a = a || {};
      const sc = (a.max != null ? `<c:max val="${X(a.max)}"/>` : '') + (a.min != null ? `<c:min val="${X(a.min)}"/>` : '');
      return `<c:valAx><c:axId val="${X(id)}"/><c:scaling>${a.log ? `<c:logBase val="${X(a.log)}"/>` : ''}<c:orientation val="${a.rev ? 'maxMin' : 'minMax'}"/>${sc}</c:scaling><c:delete val="${a.del ? 1 : 0}"/><c:axPos val="${X(pos)}"/>${g ? grid : ''}${axTitle(a, pos)}<c:numFmt formatCode="${X(c.axisFmt || fmtDef || 'General')}" sourceLinked="0"/><c:majorTickMark val="${X(a.tick || 'out')}"/><c:minorTickMark val="none"/><c:tickLblPos val="${X(a.lblPos || 'nextTo')}"/>${axLine(a)}${txPrXML(v2 ? a.tx : null)}<c:crossAx val="${X(cross)}"/><c:crosses val="autoZero"/><c:crossBetween val="${X(crossBetween || 'between')}"/>${a.major ? `<c:majorUnit val="${X(a.major)}"/>` : ''}</c:valAx>`;
    };
    const gap = g0.type === 'bar' && g0.gap != null ? Math.round(g0.gap) : 150;
    const ovl = (st) => (st ? 100 : g0.type === 'bar' && g0.overlap ? Math.round(g0.overlap) : 0);
    let plot;
    switch (c.kind) {
      case 'bar': case 'barStacked': case 'barPct': {
        const grp = c.kind === 'barPct' ? 'percentStacked' : c.kind === 'barStacked' ? 'stacked' : 'clustered';
        plot = `<c:barChart><c:barDir val="bar"/><c:grouping val="${X(grp)}"/><c:varyColors val="0"/>${sers('bar', (x) => !x.overlay)}<c:gapWidth val="${X(gap)}"/>${grp !== 'clustered' ? '<c:overlap val="100"/>' : ovl(false) ? `<c:overlap val="${X(ovl(false))}"/>` : ''}${axIds}</c:barChart>${catAx('l', v2 ? !!(ax.c && ax.c.rev) : true)}${valAx('b', AX2, AX1, true, c.kind === 'barPct' ? '0%' : null, ax.v)}`;
        break;
      }
      case 'line': case 'lineMarkers':
        plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers('line')}<c:marker val="1"/>${axIds}</c:lineChart>${catAx('b', ax.c && ax.c.rev)}${valAx('l', AX2, AX1, true, null, ax.v)}`;
        break;
      case 'area': case 'areaStacked': case 'areaPct':
        plot = `<c:areaChart><c:grouping val="${c.kind === 'areaPct' ? 'percentStacked' : c.kind === 'areaStacked' ? 'stacked' : 'standard'}"/><c:varyColors val="0"/>${sers('area')}${axIds}</c:areaChart>${catAx('b', ax.c && ax.c.rev)}${valAx('l', AX2, AX1, true, c.kind === 'areaPct' ? '0%' : null, ax.v, 'midCat')}`;
        break;
      // A pie plots the first series. Each series in a doughnut is a separate ring.
      case 'pie':
        plot = `<c:pieChart><c:varyColors val="1"/>${sers('pie', (_, i) => i === 0)}<c:firstSliceAng val="${Math.round(g0.firstAng || 0)}"/></c:pieChart>`;
        break;
      case 'doughnut':
        plot = `<c:doughnutChart><c:varyColors val="1"/>${sers('pie')}<c:firstSliceAng val="${Math.round(g0.firstAng || 0)}"/><c:holeSize val="${L.clamp(Math.round(g0.hole || 50), 10, 90)}"/></c:doughnutChart>`;
        break;
      case 'radar': case 'radarFilled':
        plot = `<c:radarChart><c:radarStyle val="${c.kind === 'radarFilled' ? 'filled' : 'marker'}"/><c:varyColors val="0"/>${sers('radar')}${axIds}</c:radarChart>${catAx('b')}${valAx('l', AX2, AX1, true, null, ax.v, 'between')}`;
        break;
      case 'bubble':
        plot = `<c:bubbleChart><c:varyColors val="0"/>${sers('bubble')}<c:bubbleScale val="${Math.round(g0.bubbleScale || 100)}"/><c:showNegBubbles val="0"/>${axIds}</c:bubbleChart>${valAx('b', AX1, AX2, false, null, ax.c, 'midCat')}${valAx('l', AX2, AX1, true, null, ax.v, 'midCat')}`;
        break;
      case 'scatter':
        plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers('scatter')}${axIds}</c:scatterChart>${valAx('b', AX1, AX2, false, null, ax.c, 'midCat')}${valAx('l', AX2, AX1, true, null, ax.v, 'midCat')}`;
        break;
      default: {
        const grp = c.kind === 'colStacked' ? 'stacked' : c.kind === 'colPct' ? 'percentStacked' : 'clustered';
        plot = `<c:barChart><c:barDir val="col"/><c:grouping val="${X(grp)}"/><c:varyColors val="0"/>${sers('bar', (x) => !x.overlay)}<c:gapWidth val="${X(gap)}"/>${grp !== 'clustered' ? '<c:overlap val="100"/>' : ovl(false) ? `<c:overlap val="${X(ovl(false))}"/>` : ''}${axIds}</c:barChart>${series.some((x) => x.overlay) ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers('overlay', (x) => x.overlay)}<c:marker val="1"/>${axIds}</c:lineChart>` : ''}${catAx('b', ax.c && ax.c.rev)}${valAx('l', AX2, AX1, true, c.kind === 'colPct' ? '0%' : null, ax.v)}`;
      }
    }
    const tsz = v2 ? (c.titleTx && c.titleTx.sz) || (c.fsz || 10) * 1.2 : (c.fsz || 12) * 1.4;
    const tb = v2 && c.titleTx && c.titleTx.b === false ? 0 : 1;
    const tcol = v2 && c.titleTx && c.titleTx.color ? `<a:solidFill>${dml.clr(c.titleTx.color)}</a:solidFill>` : '';
    const titleLines = String(c.title || '').split('\n');
    const title = c.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/>${titleLines.map((t) => `<a:p><a:pPr><a:defRPr sz="${Math.round(tsz * 100)}" b="${X(tb)}"/></a:pPr><a:r><a:rPr lang="en-US" sz="${Math.round(tsz * 100)}" b="${X(tb)}"${tcol ? `>${tcol}</a:rPr>` : '/>'}<a:t>${X(t)}</a:t></a:r></a:p>`).join('')}</c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>';
    const legend = c.legend && c.legend !== 'none' ? `<c:legend><c:legendPos val="${X(c.legend)}"/><c:overlay val="0"/>${v2 ? txPrXML(c.legendTx) : ''}</c:legend>` : '';
    const area = v2 ? `<c:spPr>${c.bg ? dml.fill(c.bg) : '<a:noFill/>'}${c.border ? dml.line(Object.assign({ c: '#868686', w: 0.75 }, c.border)) : '<a:ln><a:noFill/></a:ln>'}</c:spPr>` : '';
    const tcolor = v2 && c.textColor ? `<a:solidFill>${dml.clr(c.textColor)}</a:solidFill>` : '';
    return HEAD + `<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"><c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/>${plot}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>${area}<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${Math.round((c.fsz || 12) * 100)}">${tcolor}<a:latin typeface="${X(font)}"/></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:chartSpace>`;
  };
})(typeof window !== 'undefined' ? window : globalThis);
