// Đọc câu hỏi từ Word: Flat OPC (Office.js getOoxml) hoặc file .docx
// Quy ước (giống TNPro và mở rộng cho đề 2025):
//  - "PHẦN I/II/III" (tùy chọn) xác định loại câu cho các câu phía sau
//  - "Câu N." hoặc "Câu N:" mở đầu câu hỏi
//  - Trắc nghiệm: các phương án "A. ", "B. ", "C. ", "D. " (có thể nhiều phương án trên một dòng, cách nhau bằng tab)
//    Đáp án đúng: gạch chân hoặc tô đỏ chữ cái phương án (hoặc dòng "Đáp án: B" / "Chọn B" trong lời giải)
//  - Đúng/Sai: các ý "a) ", "b) ", "c) ", "d) "; ý đúng được gạch chân/tô đỏ chữ cái, hoặc dòng "Đáp án: ĐSĐS"
//  - Trả lời ngắn: câu không có phương án, có dòng "Đáp án: ..." (hoặc "Trả lời:", "KQ:")
//  - "Lời giải" / "Hướng dẫn giải": các đoạn tiếp theo là lời giải
//  - Thẻ mức độ tùy chọn ở câu dẫn: (NB) (TH) (VD) (VDC) hoặc [2D1-1.1-2] (số cuối là mức độ)
import JSZip from 'jszip';
import { NS, parseXml, serialize, children, child, attr } from './xml.js';
import { textToTokens, mergeText, trimTokens, isBlank } from './rich.js';
import { uid, LETTERS } from './model.js';
import { imageInfo } from './imgsize.js';

const EXT_MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', emf: 'image/x-emf', wmf: 'image/x-wmf', tif: 'image/tiff', tiff: 'image/tiff' };

// ---------- Đọc gói tài liệu ----------
export function loadFlatOpc(xml) {
  const doc = parseXml(xml);
  const parts = {};
  for (const p of doc.getElementsByTagNameNS(NS.pkg, 'part')) {
    const name = p.getAttributeNS(NS.pkg, 'name') || p.getAttribute('pkg:name');
    const xd = child(p, NS.pkg, 'xmlData');
    const bd = child(p, NS.pkg, 'binaryData');
    parts[name] = xd ? { xml: children(xd)[0] } : bd ? { b64: bd.textContent.replace(/\s+/g, '') } : {};
  }
  const docPart = parts['/word/document.xml'];
  if (!docPart) throw new Error('Không tìm thấy /word/document.xml trong OOXML');
  const relsEl = parts['/word/_rels/document.xml.rels']?.xml;
  const rels = {};
  if (relsEl) for (const r of children(relsEl)) rels[r.getAttribute('Id')] = r.getAttribute('Target');
  const media = (target) => {
    if (!target) return null;
    const path = '/word/' + target.replace(/^\/?word\//, '').replace(/^\.\.\//, '');
    const part = parts[path] || parts['/' + target.replace(/^\//, '')];
    return part?.b64 ? { b64: part.b64, ext: path.split('.').pop().toLowerCase() } : null;
  };
  return { body: child(docPart.xml, NS.w, 'body'), rels, media };
}

export async function loadDocx(arrayBuffer) {
  const zip = await JSZip.loadAsync(arrayBuffer);
  const docXml = await zip.file('word/document.xml').async('string');
  const relsFile = zip.file('word/_rels/document.xml.rels');
  const rels = {};
  if (relsFile) {
    const rd = parseXml(await relsFile.async('string'));
    for (const r of children(rd.documentElement)) rels[r.getAttribute('Id')] = r.getAttribute('Target');
  }
  const cache = {};
  for (const [id, target] of Object.entries(rels)) {
    const path = 'word/' + target.replace(/^\/?word\//, '');
    const f = zip.file(path);
    if (f && /\.(png|jpe?g|gif|bmp|emf|wmf|tiff?)$/i.test(path)) cache[target] = { b64: await f.async('base64'), ext: path.split('.').pop().toLowerCase() };
  }
  const doc = parseXml(docXml);
  return { body: child(doc.documentElement, NS.w, 'body'), rels, media: (t) => cache[t] || null };
}

// ---------- Tài liệu -> danh sách đoạn (token) ----------
function runFormat(r) {
  const pr = child(r, NS.w, 'rPr');
  if (!pr) return {};
  const f = {};
  const on = (el) => el && !['0', 'false', 'none'].includes(attr(el, NS.w, 'val') || '');
  if (on(child(pr, NS.w, 'b'))) f.b = true;
  if (on(child(pr, NS.w, 'i'))) f.i = true;
  const u = child(pr, NS.w, 'u');
  if (u && (attr(u, NS.w, 'val') || 'single') !== 'none') f.u = true;
  const c = child(pr, NS.w, 'color');
  const cv = c && attr(c, NS.w, 'val');
  if (cv && cv !== 'auto' && cv !== '000000') f.color = cv.toUpperCase();
  const hl = child(pr, NS.w, 'highlight');
  if (hl && attr(hl, NS.w, 'val') && attr(hl, NS.w, 'val') !== 'none') f.hl = true;
  return f;
}

function imageToken(pkg, rid, extentEmu) {
  const target = pkg.rels[rid];
  const m = pkg.media(target);
  if (!m) return null;
  const mime = EXT_MIME[m.ext] || 'image/png';
  let w = 0;
  let h = 0;
  if (extentEmu) {
    w = Math.round(extentEmu.cx / 9525);
    h = Math.round(extentEmu.cy / 9525);
  } else {
    const info = imageInfo(m.b64);
    if (info?.w) ({ w, h } = info);
  }
  return { t: 'img', data: m.b64, mime, w: w || 200, h: h || 150 };
}

function drawingTokens(pkg, el) {
  const out = [];
  const walk = (n) => {
    for (const c of children(n)) {
      if (c.localName === 'inline' || c.localName === 'anchor') {
        const ext = child(c, NS.wp, 'extent');
        const extent = ext ? { cx: +ext.getAttribute('cx'), cy: +ext.getAttribute('cy') } : null;
        const blips = c.getElementsByTagNameNS(NS.a, 'blip');
        if (blips.length) {
          const rid = attr(blips[0], NS.r, 'embed');
          const tk = imageToken(pkg, rid, extent);
          if (tk) out.push(tk);
        }
      } else walk(c);
    }
  };
  walk(el);
  return out;
}

function vmlTokens(pkg, el) {
  const out = [];
  for (const im of el.getElementsByTagNameNS(NS.v, 'imagedata')) {
    const rid = attr(im, NS.r, 'id');
    const shape = im.parentNode;
    const style = shape?.getAttribute?.('style') || '';
    const pt = (k) => {
      const m = style.match(new RegExp(k + ':\\s*([\\d.]+)pt'));
      return m ? parseFloat(m[1]) * (96 / 72) : 0;
    };
    const tk = imageToken(pkg, rid, null);
    if (tk) {
      if (pt('width')) {
        tk.w = Math.round(pt('width'));
        tk.h = Math.round(pt('height'));
      }
      out.push(tk);
    }
  }
  return out;
}

function runTokens(pkg, r, out) {
  const f = runFormat(r);
  for (const c of children(r)) {
    if (c.namespaceURI === NS.w) {
      switch (c.localName) {
        case 't': out.push({ t: 'text', v: c.textContent, ...f }); break;
        case 'tab': out.push({ t: 'text', v: '\t', ...f }); break;
        case 'br': case 'cr': out.push({ t: 'text', v: '\n', ...f }); break;
        case 'noBreakHyphen': out.push({ t: 'text', v: '-', ...f }); break;
        case 'sym': out.push({ t: 'text', v: String.fromCharCode(parseInt(attr(c, NS.w, 'char') || '20', 16) & 0xfff) || ' ', ...f }); break;
        case 'drawing': out.push(...drawingTokens(pkg, c)); break;
        case 'pict': case 'object': out.push(...vmlTokens(pkg, c)); break;
        default: break;
      }
    } else if (c.namespaceURI === 'http://schemas.openxmlformats.org/markup-compatibility/2006' && c.localName === 'AlternateContent') {
      const fb = children(c).find((x) => x.localName === 'Choice') || children(c)[0];
      if (fb) for (const d of children(fb)) {
        if (d.localName === 'drawing') out.push(...drawingTokens(pkg, d));
        else if (d.localName === 'pict') out.push(...vmlTokens(pkg, d));
      }
    }
  }
}

function inlineTokens(pkg, el, out) {
  for (const c of children(el)) {
    if (c.namespaceURI === NS.w) {
      if (c.localName === 'r') runTokens(pkg, c, out);
      else if (['hyperlink', 'ins', 'smartTag', 'sdt', 'sdtContent', 'fldSimple', 'customXml', 'bdo', 'dir'].includes(c.localName)) inlineTokens(pkg, c, out);
      // w:del: bỏ qua phần đã xóa
    } else if (c.namespaceURI === NS.m && (c.localName === 'oMath' || c.localName === 'oMathPara')) {
      const maths = c.localName === 'oMathPara' ? children(c, NS.m, 'oMath') : [c];
      for (const m of maths) {
        const xml = serialize(m);
        out.push({ t: 'omml', xml: xml.includes('xmlns:m=') ? xml : xml.replace('<m:oMath', `<m:oMath xmlns:m="${NS.m}"`) });
      }
    }
  }
}

// Chuyển chuỗi LaTeX $...$ trong text thành token công thức
function splitTexInText(tokens) {
  const out = [];
  for (const t of tokens) {
    if (t.t === 'text' && t.v.includes('$')) {
      const { t: _t, v, ...fmt } = t;
      out.push(...textToTokens(v, fmt));
    } else out.push(t);
  }
  return out;
}

export function documentParagraphs(pkg) {
  const paras = [];
  const walk = (el) => {
    for (const c of children(el)) {
      if (c.namespaceURI !== NS.w) continue;
      if (c.localName === 'p') {
        const toks = [];
        inlineTokens(pkg, c, toks);
        paras.push(splitTexInText(mergeText(toks)));
      } else if (c.localName === 'tbl' || c.localName === 'tr' || c.localName === 'tc' || c.localName === 'sdt' || c.localName === 'sdtContent' || c.localName === 'customXml') {
        walk(c);
      }
    }
  };
  walk(pkg.body);
  return paras.map((p) => p).filter((p) => p.length && !isBlank(p));
}

// ---------- Tách nhãn (A. B. C. D. / a) b) c) d)) trong một đoạn ----------
const PLAIN = (toks) => toks.map((t) => (t.t === 'text' ? t.v : '\u0001')).join('');

/**
 * Tách đoạn tại các nhãn. Trả về [{label, marked, tokens}] (phần trước nhãn đầu tiên bỏ qua nếu rỗng).
 * labelRe: regex toàn cục có nhóm 1 là chữ cái nhãn; chỉ tìm trong token text.
 */
export function splitLabels(tokens, labelRe) {
  // Ghép văn bản cả đoạn (công thức/hình = 1 ký tự giữ chỗ) để nhãn tách run vẫn nhận ra
  let S = '';
  const starts = [];
  for (const t of tokens) {
    starts.push(S.length);
    S += t.t === 'text' ? t.v : '\u0001';
  }
  const tokAt = (pos) => {
    let k = 0;
    while (k + 1 < starts.length && starts[k + 1] <= pos) k++;
    return k;
  };
  const slice = (a, b) => {
    const out = [];
    tokens.forEach((t, k) => {
      const s0 = starts[k];
      const len = t.t === 'text' ? t.v.length : 1;
      const s1 = s0 + len;
      if (s1 <= a || s0 >= b) return;
      if (t.t !== 'text') out.push(t);
      else out.push({ ...t, v: t.v.slice(Math.max(0, a - s0), Math.min(len, b - s0)) });
    });
    return out.filter((t) => !(t.t === 'text' && t.v === ''));
  };
  const marks = [];
  labelRe.lastIndex = 0;
  let m;
  while ((m = labelRe.exec(S))) {
    const letterPos = m.index + m[0].indexOf(m[1]);
    marks.push({ label: m[1], letterPos, start: letterPos, end: m.index + m[0].length });
    if (labelRe.lastIndex > 0 && /[\s\t\u00A0]$/.test(m[0])) labelRe.lastIndex--;
  }
  const segs = [];
  if (!marks.length) return [{ label: null, marked: false, tokens }];
  const pre = slice(0, marks[0].start);
  if (!isBlank(pre)) segs.push({ label: null, marked: false, tokens: pre });
  marks.forEach((mk, i) => {
    const t = tokens[tokAt(mk.letterPos)];
    segs.push({
      label: mk.label,
      marked: !!(t && (t.u || (t.color && isRed(t.color)) || t.hl)),
      tokens: slice(mk.end, i + 1 < marks.length ? marks[i + 1].start : S.length),
    });
  });
  return segs;
}

function isRed(c) {
  const r = parseInt(c.slice(0, 2), 16);
  const g = parseInt(c.slice(2, 4), 16);
  const b = parseInt(c.slice(4, 6), 16);
  return r > 180 && g < 90 && b < 90;
}

// Nhãn gạch chân/tô đỏ nhưng tách run (VD "A" gạch chân, "." không): kiểm tra token chứa chữ cái
function segMarkedFromTokens(seg) {
  if (seg.marked) return true;
  const allText = seg.tokens.filter((t) => t.t === 'text' && t.v.trim());
  if (!allText.length) return false;
  // Toàn bộ nội dung phương án gạch chân/tô đỏ
  return allText.every((t) => t.u || (t.color && isRed(t.color)));
}

const RE_MCQ_LABEL = /(?:^|[\s\t ])([A-D])\s?\.(?=[\s \t]|$)/g;
const RE_MCQ_START = /^[\s ]*[A-D]\s?\.(?=[\s \t]|$)/;
const RE_TF_LABEL = /(?:^|[\s\t ])([a-d])\s?\)(?=[\s \t]|$)/g;
const RE_TF_START = /^[\s ]*[a-d]\s?\)(?=[\s \t]|$)/;
const RE_QUESTION = /^[\s ]*Câu\s*(\d+)\s*[.:]\s*/i;
const RE_PART = /^[\s ]*PH[ẦA]N\s+(I{1,3}|[123])\b/i;
const RE_SOLUTION = /^[\s ]*(Lời giải|Hướng dẫn giải|Hướng dẫn|Giải)\s*(chi tiết)?\s*[.:]?\s*/i;
const RE_ANSWER = /^[\s ]*(Đáp án|Trả lời|KQ|Kết quả|Đáp số)\s*[.:]\s*(.*)$/i;
const RE_END = /^[\s\u00A0]*[-–—_.]*\s*HẾT\s*[-–—_.]*\s*$/i;
const RE_CHON = /Chọn(?:\s+đáp án)?\s+([A-D])\b/;

// Bỏ phần tiền tố khớp regex khỏi token đầu
function stripPrefix(tokens, re) {
  const out = tokens.map((t) => ({ ...t }));
  for (let i = 0; i < out.length; i++) {
    if (out[i].t !== 'text') break;
    const m = out[i].v.match(re);
    if (m) {
      out[i].v = out[i].v.slice(m[0].length);
      return trimTokens(out);
    }
    if (out[i].v.trim()) break;
  }
  return trimTokens(out);
}

function levelFromTags(q) {
  const first = q.stem[0];
  if (!first || first[0]?.t !== 'text') return;
  let v = first[0].v;
  const tag = v.match(/^\s*\((NB|TH|VD|VDC)\)\s*/i) || v.match(/\((NB|TH|VDC|VD)\)\s*$/i);
  const code = v.match(/^\s*\[([^\]]*?)-(\d)\]\s*/);
  const map = { NB: 1, TH: 2, VD: 3, VDC: 4 };
  if (tag) {
    q.level = map[tag[1].toUpperCase()];
    first[0] = { ...first[0], v: v.replace(tag[0], '') };
  } else if (code && +code[2] >= 1 && +code[2] <= 4) {
    q.level = +code[2];
    q.code = code[1];
    first[0] = { ...first[0], v: v.replace(code[0], '') };
  }
}

function parseTFAnswer(s) {
  const t = s.toUpperCase().replace(/[^ĐSTF01]/g, '');
  if (t.length < 2) return null;
  return [...t].map((c) => c === 'Đ' || c === 'T' || c === '1');
}

/**
 * Phân tích danh sách đoạn thành câu hỏi.
 * defaults: { topic, category, level, type? }
 */
export function parseQuestions(paragraphs, defaults = {}) {
  const qs = [];
  let partType = defaults.type || null;
  let q = null;
  let mode = null; // 'stem' | 'opt' | 'tf' | 'sol'

  const finish = () => {
    if (!q) return;
    finalize(q);
    qs.push(q);
    q = null;
  };

  for (const para of paragraphs) {
    const plain = PLAIN(para);
    const partM = plain.match(RE_PART);
    if (partM && !RE_QUESTION.test(plain)) {
      finish();
      const r = partM[1].toUpperCase();
      partType = { I: 'mcq', 1: 'mcq', II: 'tf', 2: 'tf', III: 'short', 3: 'short' }[r] || partType;
      continue;
    }
    if (RE_END.test(plain)) {
      finish();
      mode = null;
      continue;
    }
    const qm = plain.match(RE_QUESTION);
    if (qm) {
      finish();
      q = {
        id: uid(), type: partType, topic: defaults.topic || '', category: defaults.category || '', level: Number(defaults.level) || 1,
        stem: [], options: [], optMarks: [], statements: [], tfMarks: [], solution: [], answer: null, explicitAnswer: null,
        number: +qm[1], source: defaults.source || '', createdAt: Date.now(), warnings: [],
      };
      const rest = stripPrefix(para, RE_QUESTION);
      mode = 'stem';
      if (!rest.length) continue;
      // Câu dẫn và phương án có thể chung một đoạn? -> không tách, xử lý như câu dẫn
      q.stem.push(rest);
      continue;
    }
    if (!q) continue; // văn bản trước câu đầu tiên (tiêu đề...) bỏ qua

    const ansM = plain.match(RE_ANSWER);
    if (ansM && mode !== 'sol' && !RE_MCQ_START.test(plain)) {
      q.explicitAnswer = ansM[2].trim();
      continue;
    }
    if (RE_SOLUTION.test(plain) && plain.replace(RE_SOLUTION, '').length < plain.length) {
      const m = plain.match(RE_SOLUTION);
      // "Lời giải" đứng đầu đoạn
      if (m && m.index === 0) {
        mode = 'sol';
        const rest = stripPrefix(para, RE_SOLUTION);
        if (rest.length) q.solution.push(rest);
        continue;
      }
    }
    if (mode === 'sol') {
      if (ansM) q.explicitAnswer = q.explicitAnswer ?? ansM[2].trim();
      q.solution.push(para);
      continue;
    }
    if (q.type !== 'tf' && q.type !== 'short' && RE_MCQ_START.test(plain)) {
      mode = 'opt';
      for (const seg of splitLabels(para, RE_MCQ_LABEL)) {
        if (!seg.label) continue;
        q.options.push([trimTokens(seg.tokens)]);
        q.optMarks.push(segMarkedFromTokens(seg));
      }
      continue;
    }
    if (q.type !== 'mcq' && q.type !== 'short' && RE_TF_START.test(plain)) {
      mode = 'tf';
      for (const seg of splitLabels(para, RE_TF_LABEL)) {
        if (!seg.label) continue;
        q.statements.push([trimTokens(seg.tokens)]);
        q.tfMarks.push(segMarkedFromTokens(seg));
      }
      continue;
    }
    if (mode === 'opt' && q.options.length) {
      // đoạn tiếp theo của phương án cuối (VD: hình)
      q.options[q.options.length - 1].push(para);
      continue;
    }
    if (mode === 'tf' && q.statements.length) {
      q.statements[q.statements.length - 1].push(para);
      continue;
    }
    q.stem.push(para);
  }
  finish();
  return qs;
}

function finalize(q) {
  levelFromTags(q);
  if (!q.type) q.type = q.options.length ? 'mcq' : q.statements.length ? 'tf' : 'short';
  if (q.type === 'mcq') {
    const marked = q.optMarks.map((m, i) => (m ? i : -1)).filter((i) => i >= 0);
    if (marked.length === 1) q.answer = LETTERS[marked[0]];
    else if (marked.length > 1) q.warnings.push('Có nhiều hơn một phương án được đánh dấu đúng');
    const exp = (q.explicitAnswer || '').toUpperCase().match(/^[A-D]\b/);
    if (!q.answer && exp) q.answer = exp[0];
    if (!q.answer) {
      for (const p of q.solution) {
        const m = PLAIN(p).match(RE_CHON);
        if (m) { q.answer = m[1]; break; }
      }
    }
    if (q.options.length !== 4) q.warnings.push(`Tìm thấy ${q.options.length}/4 phương án (cần "A. " có dấu chấm và khoảng trắng)`);
    delete q.statements;
  } else if (q.type === 'tf') {
    const exp = q.explicitAnswer && parseTFAnswer(q.explicitAnswer);
    if (exp && exp.length === q.statements.length) q.answer = exp;
    else q.answer = q.tfMarks.map(Boolean);
    if (!exp && !q.tfMarks.some(Boolean)) q.warnings.push('Không ý nào được đánh dấu đúng (gạch chân chữ a), b)...) - kiểm tra lại');
    if (q.statements.length !== 4) q.warnings.push(`Tìm thấy ${q.statements.length}/4 ý a) b) c) d)`);
    delete q.options;
  } else {
    q.answer = q.explicitAnswer ?? null;
    if (q.answer == null) q.warnings.push('Không thấy dòng "Đáp án: ..." cho câu trả lời ngắn');
    delete q.options;
    delete q.statements;
  }
  q.stem = q.stem.map(trimTokens).filter((p) => p.length);
  q.solution = q.solution.map(trimTokens).filter((p) => p.length);
  if (!q.stem.length) q.warnings.push('Câu dẫn rỗng');
  delete q.optMarks;
  delete q.tfMarks;
  delete q.explicitAnswer;
}

export async function importDocx(arrayBuffer, defaults) {
  const pkg = await loadDocx(arrayBuffer);
  return parseQuestions(documentParagraphs(pkg), defaults);
}

export function importFlatOpc(xml, defaults) {
  const pkg = loadFlatOpc(xml);
  return parseQuestions(documentParagraphs(pkg), defaults);
}
