// Trình bày câu hỏi / đề thi thành WordprocessingML
import { DocContext, TEXT_W, run, tab, tokensXml, para, pageBreak, table, row, cell, sectPr, fieldRuns, footerXml, buildDocx, buildFlatOpc } from './docx.js';
import { LETTERS, TF_LABELS } from './model.js';
import { estimateWidth } from './rich.js';
import { itemAnswer, answerKey } from './exam.js';

const INDENT = 283; // 0,5 cm
const LABEL_COLOR = '0000FF';
const KEY_COLOR = 'FF0000';
const ROMAN = { mcq: 'I', tf: 'II', short: 'III' };

export const PART_TITLES = {
  mcq: (n) => `Câu trắc nghiệm nhiều phương án lựa chọn. Thí sinh trả lời từ câu 1 đến câu ${n}. Mỗi câu hỏi thí sinh chỉ chọn một phương án.`,
  tf: (n) => `Câu trắc nghiệm đúng sai. Thí sinh trả lời từ câu 1 đến câu ${n}. Trong mỗi ý a), b), c), d) ở mỗi câu, thí sinh chọn đúng hoặc sai.`,
  short: (n) => `Câu trắc nghiệm trả lời ngắn. Thí sinh trả lời từ câu 1 đến câu ${n}.`,
};

// Số phương án trên mỗi dòng
export function chooseLayout(q, order) {
  if ([1, 2, 4].includes(Number(q.layout))) return Number(q.layout);
  const opts = order.map((i) => q.options[i] || []);
  const flat = opts.map((o) => o.flat ? o.flat() : o);
  const widths = flat.map((o) => estimateWidth(o));
  const multiPara = opts.some((o) => o.length > 1);
  if (multiPara) return 1;
  const max = Math.max(...widths);
  if (max <= 15) return 4;
  if (max <= 36) return 2;
  return 1;
}

function stemXml(ctx, q, number, { numbering = true } = {}) {
  const paras = q.stem && q.stem.length ? q.stem : [[]];
  let x = '';
  paras.forEach((p, i) => {
    let inner = '';
    if (i === 0 && numbering) inner += run(ctx, `Câu ${number}. `, { b: true, color: LABEL_COLOR });
    inner += tokensXml(ctx, p, { maxImgTwips: TEXT_W });
    const onlyImg = p.length && p.every((t) => t.t === 'img' || (t.t === 'text' && !t.v.trim()));
    x += para(inner, { keepNext: true, jc: onlyImg && i > 0 ? 'center' : 'both', before: i === 0 ? 60 : 0 });
  });
  return x;
}

function optionXml(ctx, q, origIdx, pos, showKey, maxImg) {
  const correct = LETTERS.indexOf(q.answer) === origIdx;
  const mark = showKey && correct;
  const lab = run(ctx, LETTERS[pos] + '.', { b: true, color: mark ? KEY_COLOR : LABEL_COLOR, u: mark });
  const body = (q.options[origIdx] || []).map((p) => tokensXml(ctx, p, { maxImgTwips: maxImg })).join(run(ctx, '\n'));
  return lab + run(ctx, ' ') + body;
}

function mcqOptionsXml(ctx, q, order, showKey) {
  const k = chooseLayout(q, order);
  const colW = Math.floor((TEXT_W - INDENT) / k);
  const tabs = Array.from({ length: k - 1 }, (_, i) => ({ pos: INDENT + colW * (i + 1) }));
  let x = '';
  for (let start = 0; start < 4; start += k) {
    let inner = '';
    for (let pos = start; pos < start + k; pos++) {
      if (pos > start) inner += tab(ctx);
      inner += optionXml(ctx, q, order[pos], pos, showKey, colW - 200);
    }
    x += para(inner, { left: INDENT, tabs, keepNext: start + k < 4 });
  }
  return x;
}

function tfStatementsXml(ctx, q, order, showKey) {
  let x = '';
  order.forEach((orig, pos) => {
    const truth = q.answer?.[orig];
    const mark = showKey && truth === true;
    let inner = run(ctx, TF_LABELS[pos] + ')', { b: true, color: mark ? KEY_COLOR : LABEL_COLOR, u: mark }) + run(ctx, ' ');
    inner += (q.statements[orig] || []).map((p) => tokensXml(ctx, p)).join(run(ctx, '\n'));
    x += para(inner, { left: INDENT, keepNext: pos < order.length - 1 });
  });
  return x;
}

// Thay "Chọn B" trong lời giải theo thứ tự phương án mới
function remapSolution(sol, q, order) {
  if (q.type !== 'mcq') return sol;
  return sol.map((p) =>
    p.map((t) => {
      if (t.t !== 'text') return t;
      return { ...t, v: t.v.replace(/(Chọn(?:\s+đáp án)?\s+)([A-D])\b/g, (m, a, L) => a + LETTERS[order.indexOf(LETTERS.indexOf(L))]) };
    })
  );
}

function stripSolutionTitle(sol) {
  const out = sol.slice();
  while (out.length && /^\s*(Lời giải|Hướng dẫn giải|Giải|Lời giải chi tiết)\s*[.:]?\s*$/i.test(out[0].map((t) => (t.t === 'text' ? t.v : '#')).join(''))) out.shift();
  return out;
}

function solutionXml(ctx, q, order, ans) {
  let x = '';
  x += para(run(ctx, 'Lời giải', { b: true, color: KEY_COLOR }), { jc: 'center', keepNext: true, before: 60 });
  const sol = remapSolution(stripSolutionTitle(q.solution || []), q, order);
  for (const p of sol) x += para(tokensXml(ctx, p), { jc: 'both' });
  if (q.type === 'short' || q.type === 'tf') x += para(run(ctx, 'Đáp án: ', { b: true }) + run(ctx, ans, { b: true, color: KEY_COLOR }));
  return x;
}

export function questionXml(ctx, q, number, { order, showKey = false, showSolution = false, numbering = true } = {}) {
  const ord = order || [0, 1, 2, 3].slice(0, q.type === 'tf' ? (q.statements?.length || 4) : 4);
  let x = stemXml(ctx, q, number, { numbering });
  if (q.type === 'mcq') x += mcqOptionsXml(ctx, q, ord, showKey);
  else if (q.type === 'tf') x += tfStatementsXml(ctx, q, ord, showKey);
  else if (showKey && !showSolution) x += para(run(ctx, 'Đáp án: ', { b: true }) + run(ctx, String(q.answer ?? ''), { b: true, color: KEY_COLOR }), { left: INDENT });
  if (showSolution) x += solutionXml(ctx, q, ord, itemAnswer({ q, order: ord }));
  return x;
}

function headerXml(ctx, h, code, totalQ) {
  const lw = Math.round(TEXT_W * 0.42);
  const rw = TEXT_W - lw;
  const c = (text, f = {}, pp = {}) => para(run(ctx, text, f), { jc: 'center', ...pp });
  const left =
    c((h.dept || 'SỞ GIÁO DỤC VÀ ĐÀO TẠO').toUpperCase()) +
    c((h.school || 'TRƯỜNG THPT ...').toUpperCase(), { b: true }) +
    c('────────', {}) +
    (h.note ? c(h.note, { i: true }) : '');
  const right =
    c((h.title || 'ĐỀ KIỂM TRA').toUpperCase(), { b: true }) +
    (h.year ? c(h.year, { b: true }) : '') +
    c(`Môn: ${h.subject || 'TOÁN 12'}`, { b: true }) +
    c(`Thời gian làm bài: ${h.time || 90} phút, không kể thời gian phát đề`, { i: true });
  let x = table(row(cell(left, lw) + cell(right, rw)), { widths: [lw, rw], borders: false });
  x += para(run(ctx, ''), {});
  const codeW = 1900;
  const infoW = TEXT_W - codeW;
  const info =
    para(run(ctx, 'Họ và tên thí sinh: ', { b: true }) + run(ctx, '.....................................................................')) +
    para(run(ctx, 'Số báo danh: ', { b: true }) + run(ctx, '...............................................................................'));
  const codeCell = para(run(ctx, `Mã đề ${code}`, { b: true, size: 13 }), { jc: 'center', before: 40, after: 40 });
  x += table(row(cell(info, infoW, { vAlign: 'center' }) + cell(codeCell, codeW, { vAlign: 'center', boxed: true })), { widths: [infoW, codeW], borders: false });
  x += para(run(ctx, ''), { after: 60 });
  return x;
}

function partHeader(ctx, type, n) {
  return para(run(ctx, `PHẦN ${ROMAN[type]}. `, { b: true }) + run(ctx, PART_TITLES[type](n), { b: false }), { jc: 'both', before: 120, after: 60, keepNext: true });
}

function versionBody(ctx, v, cfg, { showKey, showSolution }) {
  let x = '';
  if (cfg.header !== false) x += headerXml(ctx, cfg.headerInfo || {}, v.code);
  let num = 0;
  const multiPart = v.parts.length > 1 || cfg.alwaysPartHeaders;
  for (const p of v.parts) {
    if (multiPart || cfg.alwaysPartHeaders) x += partHeader(ctx, p.type, p.items.length);
    if (!cfg.continuousNumbering) num = 0;
    for (const it of p.items) x += questionXml(ctx, it.q, ++num, { order: it.order, showKey, showSolution });
  }
  x += para(run(ctx, '------ HẾT ------', { b: true }), { jc: 'center', before: 240 });
  return x;
}

function footerFor(ctx, code) {
  return footerXml(
    para(
      run(ctx, `Mã đề ${code} - Trang `, { i: true, size: 10 }) +
        fieldRuns(ctx, 'PAGE', { i: true, size: 10 }) +
        run(ctx, '/', { i: true, size: 10 }) +
        fieldRuns(ctx, 'SECTIONPAGES', { i: true, size: 10 }),
      { jc: 'center' }
    )
  );
}

export function answerKeyXml(ctx, versions, title = 'ĐÁP ÁN') {
  const keys = answerKey(versions);
  let x = para(run(ctx, title, { b: true, size: 14 }), { jc: 'center', after: 120 });
  const types = [...new Set(keys.flatMap((k) => k.parts.map((p) => p.type)))];
  for (const type of types) {
    x += para(run(ctx, `PHẦN ${ROMAN[type]}`, { b: true }), { before: 120, after: 60 });
    const n = Math.max(...keys.map((k) => k.parts.find((p) => p.type === type)?.answers.length || 0));
    const perTable = type === 'mcq' ? 20 : type === 'tf' ? 10 : 10;
    for (let s = 0; s < n; s += perTable) {
      const cols = Math.min(perTable, n - s);
      const firstW = 1000;
      const w = Math.floor((TEXT_W - firstW) / perTable);
      const widths = [firstW, ...Array(cols).fill(w)];
      const ce = (t, wd, f = {}, shade) => cell(para(run(ctx, t, { size: 11, ...f }), { jc: 'center' }), wd, { shade, vAlign: 'center' });
      let rows = row(ce('Mã đề', firstW, { b: true }, 'D9E2F3') + Array.from({ length: cols }, (_, i) => ce(String(s + i + 1), w, { b: true }, 'D9E2F3')).join(''));
      for (const k of keys) {
        const ans = k.parts.find((p) => p.type === type)?.answers || [];
        rows += row(ce(k.code, firstW, { b: true }) + Array.from({ length: cols }, (_, i) => ce(ans[s + i] ?? '', w)).join(''));
      }
      x += table(rows, { widths, jc: 'center' }) + para('', { after: 60 });
    }
  }
  return x;
}

/**
 * Tạo .docx đầy đủ: mỗi mã đề một section (đánh số trang riêng), cuối cùng là bảng đáp án.
 * opts: { settings, cfg, withSolutions: bool, answerKey: bool }
 */
export async function examDocx(versions, cfg, settings = {}, { showSolution = false, showKey = false, includeKey = true } = {}) {
  const ctx = new DocContext(settings);
  let body = '';
  versions.forEach((v, i) => {
    const rid = ctx.addFooter(footerFor(ctx, v.code));
    body += versionBody(ctx, v, cfg, { showKey, showSolution });
    if (i === versions.length - 1 && !includeKey) body += sectPr({ footerRid: rid });
    else body += para('', { sectPr: sectPr({ footerRid: rid }) });
  });
  if (includeKey) {
    const rid = ctx.addFooter(footerXml(para('')));
    body += answerKeyXml(ctx, versions) + sectPr({ footerRid: rid });
  }
  const b64 = await buildDocx(ctx, body, 'base64');
  return { base64: b64, mathErrors: ctx.mathErrors };
}

// OOXML để chèn vào tài liệu đang mở (ngắt trang giữa các mã đề)
export function examFlatOpc(versions, cfg, settings = {}, { showSolution = false, showKey = false, includeKey = true } = {}) {
  const ctx = new DocContext(settings);
  let body = '';
  versions.forEach((v, i) => {
    if (i > 0) body += pageBreak();
    body += versionBody(ctx, v, cfg, { showKey, showSolution });
  });
  if (includeKey) body += pageBreak() + answerKeyXml(ctx, versions);
  return { ooxml: buildFlatOpc(ctx, body), mathErrors: ctx.mathErrors };
}

// Một hay nhiều câu (không tiêu đề), dùng cho "Chèn vào vị trí con trỏ" / "Định dạng lại"
export function questionsFlatOpc(questions, settings = {}, { startNumber = 1, showKey = false, showSolution = false } = {}) {
  const ctx = new DocContext(settings);
  let body = '';
  questions.forEach((q, i) => (body += questionXml(ctx, q, startNumber + i, { showKey, showSolution })));
  return { ooxml: buildFlatOpc(ctx, body), mathErrors: ctx.mathErrors };
}

export async function questionsDocx(questions, settings = {}, opts = {}) {
  const ctx = new DocContext(settings);
  let body = '';
  questions.forEach((q, i) => (body += questionXml(ctx, q, (opts.startNumber || 1) + i, opts)));
  body += sectPr({});
  return { base64: await buildDocx(ctx, body, 'base64'), mathErrors: ctx.mathErrors };
}
