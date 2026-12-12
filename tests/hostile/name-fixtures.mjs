// Each factory is self-contained for use in a disposable browser tab or the Node workbook engine.
export function quire() {
  const K = L.opc, N = K.NS;
  const own = () => [Object.getOwnPropertyNames(Object.prototype).sort().join(), Object.getOwnPropertyNames(Object).sort().join(), Object.getOwnPropertyNames(Array.prototype).sort().join()].join('#');
  const base = own();
  const type = kind => `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`;
  const rel = (id, kind, target, ext) => `<Relationship Id="${id}" Type="${N.rel}/${kind}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`;
  const p = (text, ppr = '', rpr = '') => `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:t>${text}</w:t></w:r></w:p>`;
  const style = (t, id, name, body = '', def = '') => `<w:style w:type="${t}"${def} w:styleId="${id}"><w:name w:val="${name}"/>${body}</w:style>`;
  const normal = style('paragraph', 'Normal', 'Normal', '', ' w:default="1"');
  const pkg = (o) => {
    const docRels = [rel('rId1', 'styles', 'styles.xml')].concat(o.rels || []);
    const files = [
      { name: '[Content_Types].xml', data: `<Types xmlns="${N.ct}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${type('document.main')}"/><Override PartName="/word/styles.xml" ContentType="${type('styles')}"/>${o.types || ''}</Types>` },
      { name: '_rels/.rels', data: `<Relationships xmlns="${N.pkg}">${rel('rId1', 'officeDocument', 'word/document.xml')}${o.rootRels || ''}</Relationships>` },
      { name: 'word/_rels/document.xml.rels', data: `<Relationships xmlns="${N.pkg}">${docRels.join('')}</Relationships>` },
      { name: 'word/document.xml', data: `<w:document xmlns:w="${N.w}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${o.body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>` },
      { name: 'word/styles.xml', data: `<w:styles xmlns:w="${N.w}">${normal}${o.styles || ''}</w:styles>` },
    ].concat(o.parts || []);
    return files;
  };
  const W = `xmlns:w="${N.w}"`;
  const CASES = {
    'paragraph style id': k => pkg({ styles: style('paragraph', k, 'Evil', '<w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr>'), body: p('styled', `<w:pStyle w:val="${k}"/>`) + p('plain') }),
    'style id used, not defined': k => pkg({ body: p('styled', `<w:pStyle w:val="${k}"/>`) + p('plain') }),
    'character style id': k => pkg({ styles: style('character', k, 'Evil Char', '<w:rPr><w:i/></w:rPr>'), body: p('styled', '', `<w:rStyle w:val="${k}"/>`) }),
    'style name': k => pkg({ styles: style('paragraph', 'Evil', k, '<w:basedOn w:val="Normal"/>'), body: p('styled', '<w:pStyle w:val="Evil"/>') }),
    'hyperlink relationship id': k => pkg({ rels: [rel(k, 'hyperlink', 'https://example.com/', true)], body: `<w:p><w:hyperlink r:id="${k}"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>` }),
    'bookmark name': k => pkg({ body: `<w:p><w:bookmarkStart w:id="0" w:name="${k}"/><w:r><w:t>marked</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p><w:p><w:hyperlink w:anchor="${k}"><w:r><w:t>go</w:t></w:r></w:hyperlink></w:p>` }),
    'comment id': k => pkg({ rels: [rel('rId9', 'comments', 'comments.xml')], types: `<Override PartName="/word/comments.xml" ContentType="${type('comments')}"/>`,
      parts: [{ name: 'word/comments.xml', data: `<w:comments ${W}><w:comment w:id="${k}" w:author="A" w:initials="A">${p('note')}</w:comment></w:comments>` }],
      body: `<w:p><w:commentRangeStart w:id="${k}"/><w:r><w:t>commented</w:t></w:r><w:commentRangeEnd w:id="${k}"/><w:r><w:commentReference w:id="${k}"/></w:r></w:p>` }),
    'footnote id': k => pkg({ rels: [rel('rId9', 'footnotes', 'footnotes.xml')], types: `<Override PartName="/word/footnotes.xml" ContentType="${type('footnotes')}"/>`,
      parts: [{ name: 'word/footnotes.xml', data: `<w:footnotes ${W}><w:footnote w:id="${k}">${p('the note')}</w:footnote></w:footnotes>` }],
      body: `<w:p><w:r><w:t>text</w:t></w:r><w:r><w:footnoteReference w:id="${k}"/></w:r></w:p>` }),
    'numbering ids': k => pkg({ rels: [rel('rId9', 'numbering', 'numbering.xml')], types: `<Override PartName="/word/numbering.xml" ContentType="${type('numbering')}"/>`,
      parts: [{ name: 'word/numbering.xml', data: `<w:numbering ${W}><w:abstractNum w:abstractNumId="${k}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="${k}"><w:abstractNumId w:val="${k}"/></w:num></w:numbering>` }],
      body: p('one', `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${k}"/></w:numPr>`) + p('two', `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${k}"/></w:numPr>`) }),
    'font name': k => pkg({ body: p('in a font', '', `<w:rFonts w:ascii="${k}" w:hAnsi="${k}"/>`) }),
    'enum values (jc, u, highlight, color)': k => pkg({ body: p('aligned', `<w:jc w:val="${k}"/>`, `<w:u w:val="${k}"/><w:highlight w:val="${k}"/><w:color w:val="${k}"/><w:lang w:val="${k}"/>`) }),
    'unknown elements': k => pkg({ body: `<w:p><w:pPr><w:${k} w:val="1"/></w:pPr><w:r><w:rPr><w:${k}/></w:rPr><w:t>text</w:t></w:r><w:r><w:${k}/></w:r><w:${k}/></w:p><w:${k}/>` }),
    'field name': k => pkg({ body: `<w:p><w:fldSimple w:instr=" ${k} \\* MERGEFORMAT "><w:r><w:t>result</w:t></w:r></w:fldSimple></w:p><w:p><w:fldSimple w:instr=" REF ${k} \\h "><w:r><w:t>ref</w:t></w:r></w:fldSimple></w:p><w:p><w:fldSimple w:instr=" DOCPROPERTY ${k} "><w:r><w:t>prop</w:t></w:r></w:fldSimple></w:p><w:p><w:fldSimple w:instr=" STYLEREF ${k} "><w:r><w:t>sr</w:t></w:r></w:fldSimple></w:p>` }),
    'custom property name': k => pkg({ rootRels: rel('rId7', 'custom-properties', 'docProps/custom.xml'), types: '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>',
      parts: [{ name: 'docProps/custom.xml', data: `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="${k}"><vt:lpwstr>value</vt:lpwstr></property></Properties>` }],
      body: p('text') }),
    'table style id': k => pkg({ styles: style('table', k, 'Evil Table', '<w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr>'),
      body: `<w:tbl><w:tblPr><w:tblStyle w:val="${k}"/><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p('cell')}</w:tc></w:tr></w:tbl>` + p('after') }),
    'default extension': k => pkg({ types: `<Default Extension="${k}" ContentType="image/png"/>`, body: p('text') }),
  };
  const count = (files, k) => { let n = 0; for (const f of files) { const s = typeof f.data === 'string' ? f.data : ''; n += s.split('"' + k + '"').length - 1 + (s.split('<w:' + k).length - 1) + (s.split(' ' + k + ' ').length - 1); } return n; };
  const attributes = Object.fromEntries(['u', 'highlight', 'effect', 'em'].map(tag => [tag, value =>
    pkg({ body: p('text', '', `<w:${tag} w:val="${value}"/>`) })]));
  return { cases: CASES, count, attributes };
}

export async function lectern() {
  const blank = await L.zip.read(new Uint8Array(await (await L.pptx.write(L.pres)).arrayBuffer()));
  const original = [];
  for (const [name, e] of blank) original.push({ name, data: /\.(xml|rels)$/.test(name) ? await e.text() : await e.bytes() });
  const slide = original.find(f => /^ppt\/slides\/slide\d+\.xml$/.test(f.name)).name;
  const shape = (o = {}) => `<p:sp><p:nvSpPr><p:cNvPr id="900" name="${o.name || 'Probe'}"/><p:cNvSpPr/><p:nvPr>${o.nvPr || ''}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>${o.geom || '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'}${o.fill || ''}${o.line || ''}</p:spPr><p:txBody><a:bodyPr${o.body || ''}/><a:lstStyle/><a:p><a:pPr${o.pattr || ''}>${o.bullet || ''}</a:pPr>${o.run || `<a:r><a:rPr lang="${o.lang || 'en-US'}"${o.rattr || ''}>${o.rchild || ''}</a:rPr><a:t>probe</a:t></a:r>`}</a:p></p:txBody></p:sp>`;
  const withShape = (o) => original.map(f => f.name === slide ? { name: f.name, data: f.data.replace('</p:spTree>', shape(o) + '</p:spTree>') } : f);
  const edit = (name, fn) => original.map(f => (typeof name === 'string' ? f.name === name : name.test(f.name)) ? { name: f.name, data: fn(f.data) } : f);
  const CASES = {
    'shape, nothing odd': () => withShape({}),
    'shape name': k => withShape({ name: k }),
    'preset shape': k => withShape({ geom: `<a:prstGeom prst="${k}"><a:avLst/></a:prstGeom>` }),
    'adjust name': k => withShape({ geom: `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="${k}" fmla="val 30000"/></a:avLst></a:prstGeom>` }),
    'custom geometry guide': k => withShape({ geom: `<a:custGeom><a:avLst/><a:gdLst><a:gd name="g1" fmla="*/ ${k} 1 2"/></a:gdLst><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="${k}" y="g1"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>` }),
    'scheme colour': k => withShape({ fill: `<a:solidFill><a:schemeClr val="${k}"/></a:solidFill>` }),
    'preset colour': k => withShape({ fill: `<a:solidFill><a:prstClr val="${k}"/></a:solidFill>` }),
    'system colour': k => withShape({ fill: `<a:solidFill><a:sysClr val="${k}" lastClr="000000"/></a:solidFill>` }),
    'pattern fill': k => withShape({ fill: `<a:pattFill prst="${k}"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>` }),
    'line dash and ends': k => withShape({ line: `<a:ln w="12700" cap="${k}" cmpd="${k}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="${k}"/><a:headEnd type="${k}" w="${k}" len="${k}"/></a:ln>` }),
    'font': k => withShape({ rchild: `<a:latin typeface="${k}"/><a:ea typeface="${k}"/>` }),
    'theme font reference': k => withShape({ rchild: `<a:latin typeface="+mn-${k}"/>` }),
    'language': k => withShape({ lang: k }),
    'run attributes': k => withShape({ rattr: ` u="${k}" strike="${k}" cap="${k}"` }),
    'paragraph attributes': k => withShape({ pattr: ` algn="${k}" fontAlgn="${k}"`, bullet: `<a:buAutoNum type="${k}"/>` }),
    'body attributes': k => withShape({ body: ` anchor="${k}" vert="${k}" wrap="${k}"` }),
    'field type': k => withShape({ run: `<a:fld id="{B0C1D2E3-0000-0000-0000-000000000001}" type="${k}"><a:rPr lang="en-US"/><a:t>field</a:t></a:fld>` }),
    'placeholder type': k => withShape({ nvPr: `<p:ph type="${k}"/>` }),
    'placeholder index': k => withShape({ nvPr: `<p:ph idx="${k}"/>` }),
    'unknown elements': k => withShape({ rchild: `<a:${k}/>`, bullet: `<a:${k}/>`, fill: `<a:${k}/>`, nvPr: `<p:${k}/>` }),
    'unknown element among the shapes': k => edit(slide, s => s.replace('</p:spTree>', `<p:${k}/></p:spTree>`)),
    'transition': k => edit(slide, s => s.replace('</p:cSld>', `</p:cSld><p:transition spd="${k}"><p:${k}/></p:transition>`)),
    'relationship ids': k => original.map(f => /presentation\.xml(\.rels)?$/.test(f.name) ? { name: f.name, data: f.data.replace(/"rId1"/g, `"${k}"`) } : f),
    'slide relationship id': k => edit(new RegExp('^' + slide.replace('slides/', 'slides/_rels/').replace(/\./g, '\\.') + '\\.rels$'), s => s.replace(/Id="[^"]+"/, `Id="${k}"`)),
    'default extension': k => edit('[Content_Types].xml', s => s.replace('<Default ', `<Default Extension="${k}" ContentType="image/png"/><Default `)),
    'table style': k => edit(slide, s => s.replace('</p:spTree>', `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="901" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="400000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"><a:tableStyleId>${k}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="2000000"/></a:tblGrid><a:tr h="400000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree>`)),
  };
  const count = (files, k) => files.reduce((n, f) => n + (typeof f.data === 'string' ? f.data.split('"' + k + '"').length - 1 + f.data.split(':' + k + '/').length - 1 + f.data.split('>' + k + '<').length - 1 + f.data.split('-' + k + '"').length - 1 + f.data.split(' ' + k + ' ').length - 1 : 0), 0);
  const attributes = { dash: value => withShape({ line: `<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="${value}"/></a:ln>` }) };
  return { cases: CASES, count, attributes };
}

export function ledger() {
  const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  const rel = (id, kind, target, ext) => `<Relationship Id="${id}" Type="${R}/${kind}" Target="${target}"${ext ? ' TargetMode="External"' : ''}/>`;
  const pkg = (o) => [
    { name: '[Content_Types].xml', data: `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}styles+xml"/>${o.types || ''}</Types>` },
    { name: '_rels/.rels', data: `<Relationships xmlns="${PKG}">${rel('rId1', 'officeDocument', 'xl/workbook.xml')}${o.rootRels || ''}</Relationships>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `<Relationships xmlns="${PKG}">${rel(o.sheetRel || 'rId1', 'worksheet', 'worksheets/sheet1.xml')}${rel('rId2', 'styles', 'styles.xml')}</Relationships>` },
    { name: 'xl/workbook.xml', data: `<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="${o.sheet || 'Sheet1'}" sheetId="1"${o.state ? ` state="${o.state}"` : ''} r:id="${o.sheetRel || 'rId1'}"/></sheets>${o.names ? `<definedNames>${o.names}</definedNames>` : ''}</workbook>` },
    { name: 'xl/styles.xml', data: `<styleSheet xmlns="${S}"><fonts count="1"><font>${o.rgb ? `<color rgb="${o.rgb}"/>` : ''}<sz val="11"/><name val="${o.font || 'Calibri'}"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="${o.pattern || 'gray125'}"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="${o.cellStyle || 'Normal'}" xfId="0" builtinId="0"/></cellStyles></styleSheet>` },
    { name: 'xl/worksheets/sheet1.xml', data: `<worksheet xmlns="${S}" xmlns:r="${R}"><sheetData><row r="1"><c r="A1"><v>5</v></c><c r="B1"${o.ctype ? ` t="${o.ctype}"` : ''}>${o.formula ? `<f>${o.formula}</f>` : ''}<v>10</v></c></row>${o.rows || ''}</sheetData>${o.afterData || ''}</worksheet>` },
  ].concat(o.sheetRels ? [{ name: 'xl/worksheets/_rels/sheet1.xml.rels', data: `<Relationships xmlns="${PKG}">${o.sheetRels}</Relationships>` }] : [], o.parts || []);
  const CASES = {
    'sheet name': k => pkg({ sheet: k }),
    'worksheet relationship id': k => pkg({ sheetRel: k }),
    'defined name': k => pkg({ names: `<definedName name="${k}">Sheet1!$A$1</definedName>`, formula: `${k}*2` }),
    'name used, not defined': k => pkg({ formula: `${k}*2` }),
    'function name': k => pkg({ formula: `${k}(A1)` }),
    'sheet named in a formula, missing': k => pkg({ formula: `'${k}'!A1*2` }),
    'cell style name': k => pkg({ cellStyle: k }),
    'font name': k => pkg({ font: k }),
    'fill pattern': k => pkg({ pattern: k }),
    'cell type': k => pkg({ ctype: k }),
    'sheet state': k => pkg({ state: k }),
    'hyperlink relationship id': k => pkg({ afterData: `<hyperlinks><hyperlink ref="A1" r:id="${k}"/></hyperlinks>`, sheetRels: rel(k, 'hyperlink', 'https://example.com/', true) }),
    'conditional format type': k => pkg({ afterData: `<conditionalFormatting sqref="A1"><cfRule type="${k}" priority="1" operator="${k}"><formula>1</formula></cfRule></conditionalFormatting>` }),
    'data validation type': k => pkg({ afterData: `<dataValidations count="1"><dataValidation type="${k}" operator="${k}" errorStyle="${k}" sqref="A1"><formula1>1</formula1></dataValidation></dataValidations>` }),
    'unknown elements': k => pkg({ afterData: `<${k} val="1"/>`, rows: `<row r="2"><c r="A2"><${k}/><v>1</v></c></row>` }),
    'table and column names': k => pkg({ rows: `<row r="3"><c r="A3" t="str"><v>${k}</v></c><c r="B3" t="str"><v>other</v></c></row><row r="4"><c r="A4"><v>1</v></c><c r="B4"><f>SUM(${k}[${k}])</f><v>1</v></c></row>`,
      afterData: `<tableParts count="1"><tablePart r:id="rId5"/></tableParts>`, sheetRels: rel('rId5', 'table', '../tables/table1.xml'), types: `<Override PartName="/xl/tables/table1.xml" ContentType="${CT}table+xml"/>`,
      parts: [{ name: 'xl/tables/table1.xml', data: `<table xmlns="${S}" id="1" name="${k}" displayName="${k}" ref="A3:B4"><autoFilter ref="A3:B4"/><tableColumns count="2"><tableColumn id="1" name="${k}"/><tableColumn id="2" name="other"/></tableColumns></table>` }] }),
    'custom property name': k => pkg({ rootRels: rel('rId7', 'custom-properties', 'docProps/custom.xml'), types: '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>',
      parts: [{ name: 'docProps/custom.xml', data: `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="${k}"><vt:lpwstr>value</vt:lpwstr></property></Properties>` }] }),
  };
  const count = (files, k) => files.reduce((n, f) => n + (typeof f.data === 'string' ? f.data.split('"' + k + '"').length - 1 + f.data.split('<' + k).length - 1 + f.data.split('>' + k).length - 1 + f.data.split(k + '[').length - 1 + f.data.split(k + '*').length - 1 + f.data.split(k + '(').length - 1 + f.data.split("'" + k + "'").length - 1 : 0), 0);
  return { cases: CASES, count, attributes: { rgb: rgb => pkg({ rgb }) } };
}
