// Chuyển LaTeX -> MathML (temml) -> OMML (Equation gốc của Word)
import temml from 'temml';
import { mml2omml } from 'mathml2omml';
import { NS, parseXml, serialize, children } from './xml.js';

const OPEN = '';
const CLOSE = '';
const cache = new Map();

function readGroup(s, i) {
  // s[i] === '{' -> trả về [nội dung, vị trí sau '}']
  let depth = 0;
  for (let j = i; j < s.length; j++) {
    if (s[j] === '\\') { j++; continue; }
    if (s[j] === '{') depth++;
    else if (s[j] === '}' && --depth === 0) return [s.slice(i + 1, j), j + 1];
  }
  return null;
}

function fixUnderset(s) {
  let out = '';
  let i = 0;
  for (;;) {
    const k = s.indexOf('\\underset', i);
    if (k < 0) return out + s.slice(i);
    let p = k + 9;
    while (s[p] === ' ') p++;
    const g1 = s[p] === '{' ? readGroup(s, p) : null;
    let q = g1 ? g1[1] : -1;
    while (q >= 0 && s[q] === ' ') q++;
    const g2 = g1 && s[q] === '{' ? readGroup(s, q) : null;
    if (!g2) { out += s.slice(i, k + 9); i = k + 9; continue; }
    const body = g2[0].replace(/\\[,;:! ]/g, ' ').replace(/\\(mathop|text|mathrm|operatorname\*?)\s*\{/g, '').replace(/[{}]/g, '').replace(/\\/g, '').trim();
    const m = body.match(/^(lim|max|min|sup|inf)\b\s*(.*)$/i);
    out += s.slice(i, k);
    if (m) out += `\\${m[1].toLowerCase()}\\limits_{${g1[0]}}${m[2] ? ' ' + m[2] : ''}`;
    else out += `\\underset{${g1[0]}}{${g2[0]}}`;
    i = g2[1];
  }
}

export function prepTex(tex) {
  let s = String(tex).replace(/[\r\n]+/g, ' ').trim();
  // Các môi trường căn hàng hiển thị -> aligned (dùng được trong công thức nội dòng)
  s = s.replace(/\\begin\{(align\*?|flalign\*?|eqnarray\*?|gather\*?)\}/g, '\\begin{aligned}');
  s = s.replace(/\\end\{(align\*?|flalign\*?|eqnarray\*?|gather\*?)\}/g, '\\end{aligned}');
  s = s.replace(/\\mathrm\{~d\}/g, '\\mathrm{d}');
  // \underset{x\to 0}{\mathop{\lim }} (kiểu MathType) -> \lim\limits_{x\to 0}
  s = fixUnderset(s);
  s = s.replace(/\\mathop\{\s*(\\[a-zA-Z]+)\s*\}/g, '$1');
  s = s.replace(/\\mathop\{((?:[^{}]|\{[^{}]*\})*)\}/g, '\\operatorname*{$1}');
  // Cột kiểu {*{35}{l}} của MathType -> {l}
  s = s.replace(/\{\s*\*\s*\{\d+\}\s*\{([lcr])\}\s*\}/g, '{$1}');
  // \text{\bar{z}} -> \bar{z}
  s = s.replace(/\\text\{\s*(\\[a-zA-Z]+\{[^{}]*\})\s*\}/g, '$1');
  s = s.replace(/\\underset\{((?:[^{}]|\{(?:[^{}]|\{[^{}]*\})*\})*)\}\{\s*\\(lim|max|min|sup|inf|limsup|liminf)\s*\}/g, '\\$2\\limits_{$1}');
  // MathType/TNPro không thoát dấu % (trong TeX % là chú thích)
  s = s.replace(/(^|[^\\])%/g, '$1\\%');
  // Gói ngoài cùng kiểu {{...}} của MathType không ảnh hưởng, giữ nguyên
  return s;
}

// Đánh dấu cặp \left ... \right để sau đó dựng m:d (ngoặc co giãn) trong OMML
function markFences(mml) {
  return mml
    .replace(/<mo fence="true" form="prefix"[^>]*>([^<]*)<\/mo>/g, (_, c) => `<mi>${OPEN}${c || ' '}</mi>`)
    .replace(/<mo fence="true" form="postfix"[^>]*>([^<]*)<\/mo>/g, (_, c) => `<mi>${CLOSE}${c || ' '}</mi>`)
    .replace(/<mo fence="true" form="prefix"[^>]*\/>/g, `<mi>${OPEN} </mi>`)
    .replace(/<mo fence="true" form="postfix"[^>]*\/>/g, `<mi>${CLOSE} </mi>`);
}

function runText(r) {
  if (r.namespaceURI !== NS.m || r.localName !== 'r') return null;
  const ts = children(r, NS.m, 't');
  if (ts.length !== 1) return null;
  return ts[0].textContent;
}

function mEl(doc, local) {
  return doc.createElementNS(NS.m, 'm:' + local);
}

// Tách các m:r chứa ký tự đánh dấu thành run riêng
function splitMarkerRuns(doc, parent) {
  for (const r of children(parent)) {
    const t = runText(r);
    if (t == null || !/[]/.test(t) || t.length <= 2) continue;
    const parts = t.split(/([].)/).filter((p) => p !== '');
    if (parts.length <= 1) continue;
    for (const p of parts) {
      const nr = r.cloneNode(true);
      children(nr, NS.m, 't')[0].textContent = p;
      parent.insertBefore(nr, r);
    }
    parent.removeChild(r);
  }
}

function fixFencesIn(doc, parent) {
  splitMarkerRuns(doc, parent);
  let kids = children(parent);
  const stack = [];
  for (let i = 0; i < kids.length; i++) {
    const t = runText(kids[i]);
    if (t && t[0] === OPEN && t.length <= 2) stack.push(i);
    else if (t && t[0] === CLOSE && t.length <= 2 && stack.length) {
      const s = stack.pop();
      const openCh = runText(kids[s]).slice(1) || "";
      const closeCh = t.slice(1);
      const d = mEl(doc, 'd');
      const dPr = mEl(doc, 'dPr');
      const beg = mEl(doc, 'begChr');
      beg.setAttributeNS(NS.m, 'm:val', openCh.trim());
      const end = mEl(doc, 'endChr');
      end.setAttributeNS(NS.m, 'm:val', closeCh.trim());
      dPr.appendChild(beg);
      dPr.appendChild(end);
      d.appendChild(dPr);
      const e = mEl(doc, 'e');
      for (let j = s + 1; j < i; j++) e.appendChild(kids[j]);
      d.appendChild(e);
      parent.insertBefore(d, kids[s]);
      parent.removeChild(kids[s]);
      parent.removeChild(kids[i]);
      kids = children(parent);
      i = s; // tiếp tục sau phần tử m:d mới
    }
  }
  for (const c of children(parent)) fixFencesIn(doc, c);
}

const ACCENT_OF = { '→': '\u20D7', '⟶': '\u20D7', 'ˆ': '\u0302', '^': '\u0302', '~': '\u0303', '˜': '\u0303', '¯': '\u0305', '˙': '\u0307', '¨': '\u0308' };

function soleRunText(el) {
  const rs = children(el);
  return rs.length === 1 ? runText(rs[0]) : null;
}

function makeAcc(doc, chr, eEl) {
  const acc = mEl(doc, 'acc');
  const pr = mEl(doc, 'accPr');
  const c = mEl(doc, 'chr');
  c.setAttributeNS(NS.m, 'm:val', chr);
  pr.appendChild(c);
  acc.appendChild(pr);
  const e = mEl(doc, 'e');
  while (eEl.firstChild) e.appendChild(eEl.firstChild);
  acc.appendChild(e);
  return acc;
}

// Chuẩn hóa dấu mũ/vectơ/gạch trên về dạng Word dùng (m:acc, m:bar) và sửa thuộc tính không hợp lệ
function fixAccents(doc, el) {
  for (const c of children(el)) fixAccents(doc, c);
  if (el.namespaceURI !== NS.m) return;
  const name = el.localName;
  if (name === 'groupChr') {
    const pr = children(el, NS.m, 'groupChrPr')[0];
    const chrEl = pr && children(pr, NS.m, 'chr')[0];
    const e = children(el, NS.m, 'e')[0];
    if (!chrEl || !e) return;
    const ch = chrEl.getAttributeNS(NS.m, 'val') || chrEl.getAttribute('m:val');
    const pos = chrEl.getAttribute('m:pos');
    if (pos === 'top' && ACCENT_OF[ch]) {
      el.parentNode.replaceChild(makeAcc(doc, ACCENT_OF[ch], e), el);
      return;
    }
    if (pos) {
      chrEl.removeAttribute('m:pos');
      const p = mEl(doc, 'pos');
      p.setAttributeNS(NS.m, 'm:val', pos === 'top' ? 'top' : 'bot');
      pr.appendChild(p);
      const vj = mEl(doc, 'vertJc');
      vj.setAttributeNS(NS.m, 'm:val', pos === 'top' ? 'bot' : 'top');
      pr.appendChild(vj);
    }
  } else if (name === 'limUpp') {
    const e = children(el, NS.m, 'e')[0];
    const lim = children(el, NS.m, 'lim')[0];
    const t = lim && soleRunText(lim);
    if (e && t && ACCENT_OF[t.trim()]) el.parentNode.replaceChild(makeAcc(doc, ACCENT_OF[t.trim()], e), el);
  } else if (name === 'borderBox') {
    const pr = children(el, NS.m, 'borderBoxPr')[0];
    const e = children(el, NS.m, 'e')[0];
    if (!pr || !e) return;
    const flags = children(pr).map((x) => x.localName + '=' + (x.getAttribute('m:val') || '')).sort().join(',');
    if (flags === 'hideBot=on,hideLeft=on,hideRight=on') {
      const bar = mEl(doc, 'bar');
      const bpr = mEl(doc, 'barPr');
      const p = mEl(doc, 'pos');
      p.setAttributeNS(NS.m, 'm:val', 'top');
      bpr.appendChild(p);
      bar.appendChild(bpr);
      const ne = mEl(doc, 'e');
      while (e.firstChild) ne.appendChild(e.firstChild);
      bar.appendChild(ne);
      el.parentNode.replaceChild(bar, el);
    }
  }
}

function cleanupMarkers(xml) {
  return xml.replace(/ ?| ?/g, (m) => (m.length > 1 ? '' : '')).replace(/[]/g, '');
}

// mml2omml không thoát ký tự < > & trong m:t
function escapeMathText(omml) {
  return (omml || '').replace(/(<m:t(?:\s[^>]*)?>)([\s\S]*?)(<\/m:t>)/g, (_, a, t, b) =>
    a + t.replace(/&(?!(amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);)/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') + b
  );
}

export function texToOmml(tex) {
  const key = String(tex);
  if (cache.has(key)) return cache.get(key);
  let out = null;
  try {
    const mml = temml.renderToString(prepTex(tex), { xml: true, throwOnError: true });
    let omml = escapeMathText(mml2omml(markFences(mml)));
    if (omml && omml.includes('<m:oMath')) {
      omml = omml
        .replace(/<w:rPr\/>/g, '')
        .replace(/<m:rPr><m:nor\/><m:sty m:val="undefined"\/><\/m:rPr>/g, '<m:rPr><m:sty m:val="p"/></m:rPr>')
        .replace(/<m:sty m:val="undefined"\/>/g, '<m:sty m:val="p"/>');
      const doc = parseXml(omml);
      fixFencesIn(doc, doc.documentElement);
      fixAccents(doc, doc.documentElement);
      omml = cleanupMarkers(serialize(doc.documentElement));
      out = omml.replace(/<\?xml[^>]*\?>/, '');
    }
  } catch (e) {
    out = null;
  }
  cache.set(key, out);
  return out;
}

// Văn bản thô của OMML (dùng để ước lượng độ dài & xem trước)
export function ommlText(xml) {
  const parts = [];
  xml.replace(/<m:t[^>]*>([^<]*)<\/m:t>/g, (_, t) => parts.push(t));
  return parts.join('');
}
