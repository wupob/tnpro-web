// Chọn câu theo ma trận, trộn câu/phương án, sinh nhiều mã đề và bảng đáp án
import { LETTERS, answerText } from './model.js';
import { tokensToPlain } from './rich.js';

export function rng(seed) {
  let a = (seed >>> 0) || 0x9e3779b9;
  return () => {
    a |= 0;
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

export function shuffle(arr, rand) {
  const a = arr.slice();
  for (let i = a.length - 1; i > 0; i--) {
    const j = Math.floor(rand() * (i + 1));
    [a[i], a[j]] = [a[j], a[i]];
  }
  return a;
}

const PART_ORDER = ['mcq', 'tf', 'short'];

// Lọc câu theo một dòng ma trận
export function matchRow(q, r) {
  if (r.topic && q.topic !== r.topic) return false;
  if (r.category && q.category !== r.category) return false;
  if (r.type && q.type !== r.type) return false;
  if (r.level && Number(q.level) !== Number(r.level)) return false;
  return true;
}

// rows: [{topic, category, type, level, count}]
export function selectByMatrix(bank, rows, rand, exclude = new Set()) {
  const used = new Set(exclude);
  const picked = [];
  const shortages = [];
  for (const r of rows) {
    const n = Number(r.count) || 0;
    if (!n) continue;
    const pool = shuffle(bank.filter((q) => !used.has(q.id) && matchRow(q, r)), rand);
    const take = pool.slice(0, n);
    take.forEach((q) => used.add(q.id));
    picked.push(...take);
    if (take.length < n) shortages.push({ row: r, need: n, got: take.length });
  }
  return { picked, shortages };
}

// Phương án kiểu "Cả A và B", "Tất cả đều đúng" -> không đảo
export function shouldLockOptions(q) {
  if (q.noShuffle) return true;
  const re = /(cả\s+[A-D]\b|tất cả|đều đúng|đều sai|[A-D]\s*(và|,)\s*[A-D]\b|không có phương án|cả ba|cả hai)/i;
  return (q.options || []).some((o) => o.some((t) => t.t === 'text' && re.test(t.v)));
}

/**
 * cfg: { count, codes?: [], startCode, randomCodes, shuffleQuestions, shuffleOptions, shuffleStatements,
 *        keepLevelOrder, seed }
 * Trả về [{code, parts: [{type, items: [{q, order}]}]}]
 */
export function makeVersions(questions, cfg) {
  const seed = cfg.seed ?? Math.floor(Math.random() * 2 ** 31);
  const rand = rng(seed);
  const count = Math.max(1, Number(cfg.count) || 1);
  const codes = cfg.codes?.length ? cfg.codes.slice(0, count) : genCodes(count, cfg, rand);
  const byType = Object.fromEntries(PART_ORDER.map((t) => [t, questions.filter((q) => q.type === t)]));
  const versions = [];
  for (let v = 0; v < count; v++) {
    const isOriginal = cfg.firstIsOriginal && v === 0;
    const parts = [];
    for (const type of PART_ORDER) {
      let qs = byType[type];
      if (!qs.length) continue;
      if (cfg.shuffleQuestions && !isOriginal) {
        if (cfg.keepLevelOrder) {
          const levels = [...new Set(qs.map((q) => Number(q.level) || 1))].sort();
          qs = levels.flatMap((l) => shuffle(qs.filter((q) => (Number(q.level) || 1) === l), rand));
        } else qs = shuffle(qs, rand);
      }
      const items = qs.map((q) => {
        let order = [0, 1, 2, 3];
        if (!isOriginal) {
          if (type === 'mcq' && cfg.shuffleOptions && !shouldLockOptions(q)) order = shuffle(order, rand);
          if (type === 'tf' && cfg.shuffleStatements) order = shuffle(order, rand);
        }
        return { q, order };
      });
      parts.push({ type, items });
    }
    versions.push({ code: String(codes[v]), parts });
  }
  return { seed, versions };
}

function genCodes(n, cfg, rand) {
  if (cfg.randomCodes) {
    const set = new Set();
    while (set.size < n) set.add(String(100 + Math.floor(rand() * 900)));
    return [...set];
  }
  const start = Number(cfg.startCode) || 101;
  return Array.from({ length: n }, (_, i) => String(start + i));
}

// Đáp án của 1 câu sau khi trộn
export function itemAnswer({ q, order }) {
  if (q.type === 'mcq') return LETTERS[order.indexOf(LETTERS.indexOf(q.answer))] || '?';
  if (q.type === 'tf') return answerText(q, order.map((i) => q.answer?.[i]));
  return answerText(q);
}

export function answerKey(versions) {
  return versions.map((v) => ({
    code: v.code,
    parts: v.parts.map((p) => ({ type: p.type, answers: p.items.map(itemAnswer) })),
  }));
}

export function answerKeyCsv(versions) {
  const lines = ['Ma de,Phan,Cau,Dap an'];
  const partName = { mcq: 'I', tf: 'II', short: 'III' };
  for (const k of answerKey(versions))
    for (const p of k.parts) p.answers.forEach((a, i) => lines.push(`${k.code},${partName[p.type]},${i + 1},"${String(a).replace(/"/g, '""')}"`));
  return '﻿' + lines.join('\r\n');
}

// Kiểm tra câu trùng nhau (theo văn bản câu dẫn)
export function findDuplicates(questions) {
  const map = new Map();
  const dups = [];
  for (const q of questions) {
    const key = (q.stem || []).map((p) => tokensToPlain(p)).join(' ').replace(/\s+/g, ' ').trim().toLowerCase();
    if (!key) continue;
    if (map.has(key)) dups.push([map.get(key), q]);
    else map.set(key, q);
  }
  return dups;
}
