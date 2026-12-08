// Dựng WordprocessingML: run, đoạn, hình, bảng; đóng gói .docx (JSZip) hoặc Flat OPC (insertOoxml)
import JSZip from 'jszip';
import { esc } from './xml.js';
import { texToOmml } from './math.js';

export const PAGE = { w: 11906, h: 16838, top: 851, bottom: 851, left: 1134, right: 851 };
export const TEXT_W = PAGE.w - PAGE.left - PAGE.right; // twips
const EMU_PER_PX = 9525;
const EMU_PER_TWIP = 635;

const W_NS =
  'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:o="urn:schemas-microsoft-com:office:office" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
  'xmlns:v="urn:schemas-microsoft-com:vml" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:w10="urn:schemas-microsoft-com:office:word" ' +
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

const MIME_EXT = {
  'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp',
  'image/x-emf': 'emf', 'image/emf': 'emf', 'image/x-wmf': 'wmf', 'image/wmf': 'wmf', 'image/tiff': 'tiff',
};

export class DocContext {
  constructor(settings = {}) {
    this.font = settings.font || 'Times New Roman';
    this.size = Math.round((settings.size || 12) * 2);
    this.media = []; // {rid, name, data(base64), mime}
    this.mediaKey = new Map();
    this.footers = []; // {rid, name, xml}
    this.nextId = 1;
    this.mathErrors = 0;
  }
  addImage(data, mime) {
    const key = mime + ':' + data.length + ':' + data.slice(0, 64) + data.slice(-64);
    if (this.mediaKey.has(key)) return this.mediaKey.get(key);
    const ext = MIME_EXT[mime] || 'png';
    const n = this.media.length + 1;
    const rid = 'rIdImg' + n;
    this.media.push({ rid, name: `image${n}.${ext}`, data, mime });
    this.mediaKey.set(key, rid);
    return rid;
  }
  addFooter(xml) {
    const n = this.footers.length + 1;
    const rid = 'rIdFtr' + n;
    this.footers.push({ rid, name: `footer${n}.xml`, xml });
    return rid;
  }
  id() {
    return this.nextId++;
  }
}

export function rPr(ctx, f = {}) {
  let x = `<w:rFonts w:ascii="${esc(ctx.font)}" w:hAnsi="${esc(ctx.font)}" w:cs="${esc(ctx.font)}"/>`;
  if (f.b) x += '<w:b/><w:bCs/>';
  if (f.i) x += '<w:i/><w:iCs/>';
  if (f.color) x += `<w:color w:val="${f.color}"/>`;
  const sz = f.size ? Math.round(f.size * 2) : ctx.size;
  x += `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`;
  if (f.u) x += '<w:u w:val="single"/>';
  return `<w:rPr>${x}</w:rPr>`;
}

export function run(ctx, text, f = {}) {
  const pieces = String(text).split(/(\t|\n)/);
  let inner = '';
  for (const p of pieces) {
    if (p === '\t') inner += '<w:tab/>';
    else if (p === '\n') inner += '<w:br/>';
    else if (p) inner += `<w:t xml:space="preserve">${esc(p)}</w:t>`;
  }
  return inner ? `<w:r>${rPr(ctx, f)}${inner}</w:r>` : '';
}

export function tab(ctx) {
  return `<w:r>${rPr(ctx)}<w:tab/></w:r>`;
}

export function imageRun(ctx, img, maxTwips = TEXT_W) {
  const rid = ctx.addImage(img.data, img.mime || 'image/png');
  let cx = Math.round((img.w || 200) * EMU_PER_PX);
  let cy = Math.round((img.h || 150) * EMU_PER_PX);
  const maxEmu = maxTwips * EMU_PER_TWIP;
  if (cx > maxEmu) {
    cy = Math.round((cy * maxEmu) / cx);
    cx = maxEmu;
  }
  const id = ctx.id();
  return (
    `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:docPr id="${id}" name="Hinh ${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="${id}" name="hinh${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  );
}

// Bỏ khai báo namespace thừa của OMML (đã có ở gốc tài liệu)
function cleanOmml(xml) {
  return xml.replace(/<\?xml[^>]*\?>/, '').replace(/\s+xmlns:(m|w)="[^"]*"/g, '');
}

export function tokensXml(ctx, tokens, opts = {}) {
  let x = '';
  for (const t of tokens || []) {
    if (t.t === 'text') x += run(ctx, t.v, { b: t.b, i: t.i, u: t.u, color: t.color, ...(opts.fmt || {}) });
    else if (t.t === 'math') {
      const om = texToOmml(t.tex);
      if (om) x += cleanOmml(om);
      else {
        ctx.mathErrors++;
        x += run(ctx, `$${t.tex}$`, { color: 'C00000' });
      }
    } else if (t.t === 'omml') x += cleanOmml(t.xml);
    else if (t.t === 'img') x += imageRun(ctx, t, opts.maxImgTwips);
  }
  return x;
}

export function para(inner, p = {}) {
  let pp = '';
  if (p.style) pp += `<w:pStyle w:val="${p.style}"/>`;
  if (p.keepNext) pp += '<w:keepNext/>';
  if (p.pageBreakBefore) pp += '<w:pageBreakBefore/>';
  if (p.border) pp += '<w:pBdr><w:top w:val="single" w:sz="6" w:space="1" w:color="auto"/><w:left w:val="single" w:sz="6" w:space="4" w:color="auto"/><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/><w:right w:val="single" w:sz="6" w:space="4" w:color="auto"/></w:pBdr>';
  if (p.tabs && p.tabs.length) pp += `<w:tabs>${p.tabs.map((t) => `<w:tab w:val="${t.val || 'left'}" w:pos="${t.pos}"/>`).join('')}</w:tabs>`;
  pp += `<w:spacing w:before="${p.before || 0}" w:after="${p.after ?? 0}" w:line="${p.line || 276}" w:lineRule="auto"/>`;
  if (p.left != null || p.hanging != null || p.firstLine != null) {
    pp += `<w:ind w:left="${p.left || 0}"${p.hanging ? ` w:hanging="${p.hanging}"` : ''}${p.firstLine ? ` w:firstLine="${p.firstLine}"` : ''}/>`;
  }
  if (p.jc) pp += `<w:jc w:val="${p.jc}"/>`;
  if (p.sectPr) pp += p.sectPr;
  return `<w:p><w:pPr>${pp}</w:pPr>${inner}</w:p>`;
}

export function pageBreak() {
  return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
}

export function fieldRuns(ctx, instr, f = {}) {
  return (
    `<w:r>${rPr(ctx, f)}<w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r>${rPr(ctx, f)}<w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
    `<w:r>${rPr(ctx, f)}<w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r>${rPr(ctx, f)}<w:t>1</w:t></w:r>` +
    `<w:r>${rPr(ctx, f)}<w:fldChar w:fldCharType="end"/></w:r>`
  );
}

export function table(rowsXml, { widths, borders = true, jc } = {}) {
  const b = borders
    ? '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>'
    : '<w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>';
  const grid = `<w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, c) => a + c, 0)}" w:type="dxa"/>${jc ? `<w:jc w:val="${jc}"/>` : ''}${b}<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="57" w:type="dxa"/><w:right w:w="57" w:type="dxa"/></w:tblCellMar></w:tblPr>${grid}${rowsXml}</w:tbl>`;
}

export function row(cellsXml) {
  return `<w:tr>${cellsXml}</w:tr>`;
}

export function cell(innerParas, width, { shade, vAlign, boxed } = {}) {
  const bd = boxed
    ? '<w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="8" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="8" w:space="0" w:color="auto"/></w:tcBorders>'
    : '';
  return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${bd}${shade ? `<w:shd w:val="clear" w:color="auto" w:fill="${shade}"/>` : ''}${vAlign ? `<w:vAlign w:val="${vAlign}"/>` : ''}</w:tcPr>${innerParas || '<w:p/>'}</w:tc>`;
}

export function sectPr({ footerRid, titlePg = false, restart = true } = {}) {
  return (
    `<w:sectPr>${footerRid ? `<w:footerReference w:type="default" r:id="${footerRid}"/>` : ''}` +
    `<w:type w:val="nextPage"/><w:pgSz w:w="${PAGE.w}" w:h="${PAGE.h}"/>` +
    `<w:pgMar w:top="${PAGE.top}" w:right="${PAGE.right}" w:bottom="${PAGE.bottom}" w:left="${PAGE.left}" w:header="425" w:footer="425" w:gutter="0"/>` +
    `${restart ? '<w:pgNumType w:start="1"/>' : ''}${titlePg ? '<w:titlePg/>' : ''}</w:sectPr>`
  );
}

function documentXml(body) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W_NS}><w:body>${body}</w:body></w:document>`;
}

function stylesXml(ctx) {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${esc(ctx.font)}" w:eastAsia="${esc(ctx.font)}" w:hAnsi="${esc(ctx.font)}" w:cs="${esc(ctx.font)}"/><w:sz w:val="${ctx.size}"/><w:szCs w:val="${ctx.size}"/><w:lang w:val="vi-VN"/></w:rPr></w:rPrDefault>` +
    `<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/></w:style>` +
    `<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>` +
    `</w:styles>`
  );
}

const SETTINGS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
  '<w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>' +
  '<m:mathPr><m:mathFont m:val="Cambria Math"/><m:brkBin m:val="before"/><m:brkBinSub m:val="--"/><m:smallFrac m:val="0"/><m:dispDef/><m:lMargin m:val="0"/><m:rMargin m:val="0"/><m:defJc m:val="centerGroup"/><m:wrapIndent m:val="1440"/><m:intLim m:val="subSup"/><m:naryLim m:val="undOvr"/></m:mathPr>' +
  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>';

export function footerXml(inner) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${W_NS}>${inner}</w:ftr>`;
}

function docRels(ctx, withMeta) {
  let r = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
  if (withMeta) {
    r += '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';
    r += '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>';
    for (const f of ctx.footers)
      r += `<Relationship Id="${f.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="${f.name}"/>`;
  }
  for (const m of ctx.media)
    r += `<Relationship Id="${m.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${m.name}"/>`;
  return r + '</Relationships>';
}

const ROOT_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';

// Tạo file .docx (trả về base64 hoặc Uint8Array)
export async function buildDocx(ctx, body, type = 'base64') {
  const zip = new JSZip();
  let ct =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>';
  const exts = new Set(ctx.media.map((m) => m.name.split('.').pop()));
  const extMime = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', emf: 'image/x-emf', wmf: 'image/x-wmf', tiff: 'image/tiff' };
  for (const e of exts) ct += `<Default Extension="${e}" ContentType="${extMime[e] || 'application/octet-stream'}"/>`;
  ct += '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>';
  ct += '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>';
  ct += '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>';
  for (const f of ctx.footers)
    ct += `<Override PartName="/word/${f.name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`;
  ct += '</Types>';
  zip.file('[Content_Types].xml', ct);
  zip.file('_rels/.rels', ROOT_RELS);
  zip.file('word/document.xml', documentXml(body));
  zip.file('word/styles.xml', stylesXml(ctx));
  zip.file('word/settings.xml', SETTINGS_XML);
  zip.file('word/_rels/document.xml.rels', docRels(ctx, true));
  for (const f of ctx.footers) zip.file('word/' + f.name, f.xml);
  for (const m of ctx.media) zip.file('word/media/' + m.name, m.data, { base64: true });
  return zip.generateAsync({ type, compression: 'DEFLATE' });
}

// Flat OPC cho Word.Range.insertOoxml (không có header/footer, không ngắt section)
export function buildFlatOpc(ctx, body) {
  let x =
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>' +
    ROOT_RELS.replace(/<\?xml[^>]*\?>/, '') +
    '</pkg:xmlData></pkg:part>' +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>' +
    documentXml(body).replace(/<\?xml[^>]*\?>/, '') +
    '</pkg:xmlData></pkg:part>';
  if (ctx.media.length) {
    x +=
      '<pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>' +
      docRels(ctx, false).replace(/<\?xml[^>]*\?>/, '') +
      '</pkg:xmlData></pkg:part>';
    for (const m of ctx.media)
      x += `<pkg:part pkg:name="/word/media/${m.name}" pkg:contentType="${m.mime}" pkg:compression="store"><pkg:binaryData>${m.data}</pkg:binaryData></pkg:part>`;
  }
  return x + '</pkg:package>';
}
