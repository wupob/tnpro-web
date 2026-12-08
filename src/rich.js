// Nội dung "giàu" của câu hỏi: mảng đoạn (paragraph), mỗi đoạn là mảng token nội dòng.
// Token: {t:'text', v, b?, i?, u?, color?} | {t:'math', tex} | {t:'omml', xml} | {t:'img', data, mime, w, h}
import { ommlText } from './math.js';

// Tách chuỗi có công thức $...$ / ${...}$ / \( \) thành token
export function textToTokens(str, fmt = {}) {
  const out = [];
  const s = String(str ?? '');
  const re = /\$\$([\s\S]+?)\$\$|\$([^$]+?)\$|\\\(([\s\S]+?)\\\)|\\\[([\s\S]+?)\\\]/g;
  let last = 0;
  let m;
  while ((m = re.exec(s))) {
    if (m.index > last) out.push({ t: 'text', v: s.slice(last, m.index), ...fmt });
    const tex = (m[1] ?? m[2] ?? m[3] ?? m[4]).replace(/[\r\n]+/g, ' ').trim();
    if (tex) out.push({ t: 'math', tex });
    last = re.lastIndex;
  }
  if (last < s.length) out.push({ t: 'text', v: s.slice(last), ...fmt });
  return mergeText(out);
}

// Chuỗi nhiều dòng (\r hoặc \n ngoài công thức) -> mảng đoạn
export function textToRich(str) {
  const s = String(str ?? '');
  // Thay ký tự xuống dòng bên trong $...$ bằng khoảng trắng trước khi tách dòng
  const fixed = s.replace(/\$[^$]*\$/g, (x) => x.replace(/[\r\n]+/g, ' '));
  return fixed
    .split(/\r\n|\r|\n/)
    .map((line) => textToTokens(line))
    .filter((p) => p.length && !isBlank(p));
}

export function mergeText(tokens) {
  const out = [];
  for (const tk of tokens) {
    const prev = out[out.length - 1];
    if (tk.t === 'text' && tk.v === '') continue;
    if (prev && prev.t === 'text' && tk.t === 'text' && sameFmt(prev, tk)) prev.v += tk.v;
    else out.push({ ...tk });
  }
  return out;
}

function sameFmt(a, b) {
  return !!a.b === !!b.b && !!a.i === !!b.i && !!a.u === !!b.u && (a.color || '') === (b.color || '');
}

export function isBlank(tokens) {
  return tokens.every((t) => t.t === 'text' && !t.v.trim());
}

export function tokensToPlain(tokens, { mathAs = 'tex' } = {}) {
  return tokens
    .map((t) => {
      if (t.t === 'text') return t.v;
      if (t.t === 'math') return mathAs === 'tex' ? `$${t.tex}$` : t.tex;
      if (t.t === 'omml') return mathAs === 'tex' ? `[${ommlText(t.xml)}]` : ommlText(t.xml);
      if (t.t === 'img') return '[hình]';
      return '';
    })
    .join('');
}

export function richToPlain(rich, opts) {
  return (rich || []).map((p) => tokensToPlain(p, opts)).join('\n');
}

// Ước lượng độ rộng hiển thị (số ký tự) để chọn cách xếp phương án
export function estimateWidth(tokens) {
  let w = 0;
  for (const t of tokens) {
    if (t.t === 'text') w += t.v.length;
    else if (t.t === 'math') w += estimateTexWidth(t.tex);
    else if (t.t === 'omml') w += ommlText(t.xml).length * 0.9 + 1;
    else if (t.t === 'img') w += 100;
  }
  return w;
}

function estimateTexWidth(tex) {
  let s = tex;
  // phân số: lấy phần dài hơn giữa tử và mẫu
  s = s.replace(/\\[dt]?frac\{([^{}]*)\}\{([^{}]*)\}/g, (_, a, b) => (a.length > b.length ? a : b));
  s = s.replace(/\\(left|right|mathrm|text|displaystyle|limits)\b/g, '');
  s = s.replace(/\\[a-zA-Z]+/g, 'x');
  s = s.replace(/[{}_^\s]/g, '');
  return s.length * 0.9 + 1;
}

// Trim khoảng trắng đầu/cuối của đoạn
export function trimTokens(tokens) {
  const out = tokens.map((t) => ({ ...t }));
  while (out.length && out[0].t === 'text' && !out[0].v.trim()) out.shift();
  while (out.length && out[out.length - 1].t === 'text' && !out[out.length - 1].v.trim()) out.pop();
  if (out.length && out[0].t === 'text') out[0].v = out[0].v.replace(/^[\s ]+/, '');
  const l = out[out.length - 1];
  if (l && l.t === 'text') l.v = l.v.replace(/[\s ]+$/, '');
  return out.filter((t) => !(t.t === 'text' && t.v === ''));
}
