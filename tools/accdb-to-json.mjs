#!/usr/bin/env node
// Chuyển ngân hàng câu hỏi TNPro (Nganhang.accdb) sang JSON của add-in mới.
// Cần mdbtools (Linux/macOS: apt install mdbtools / brew install mdbtools).
// Dùng: node tools/accdb-to-json.mjs Nganhang.accdb nganhang.json
import { execFileSync } from 'node:child_process';
import { writeFileSync } from 'node:fs';
import { textToRich, textToTokens } from '../src/rich.js';
import { imageInfo } from '../src/imgsize.js';

const [, , input, output = 'nganhang.json'] = process.argv;
if (!input) {
  console.error('Dùng: node tools/accdb-to-json.mjs <Nganhang.accdb> [output.json]');
  process.exit(1);
}
const tables = execFileSync('mdb-tables', ['-1', input], { encoding: 'utf8' }).split('\n').map((s) => s.trim()).filter(Boolean);
const LAYOUT = { 1: 4, 2: 2, 4: 1 };
const questions = [];
const stats = {};
let n = 0;

function cleanSolution(s) {
  const rich = textToRich(s || '');
  if (rich.length && /^\s*(Lời giải|Hướng dẫn giải|Giải)\s*[.:]?\s*$/i.test(rich[0].map((t) => t.v || '').join(''))) rich.shift();
  return rich;
}

for (const table of tables) {
  const raw = execFileSync('mdb-json', [input, table], { encoding: 'utf8', maxBuffer: 1 << 30 });
  let count = 0;
  for (const line of raw.split('\n')) {
    if (!line.trim()) continue;
    const r = JSON.parse(line);
    if (!r.CauDan && !r.A) continue;
    const stem = textToRich(r.CauDan);
    const photo = r.Photo && r.Photo.$binary;
    if (photo) {
      const info = imageInfo(photo);
      if (info && !info.offset) {
        if (stem.length === 1 && stem[0].length === 1 && /^\s*X{2,}\s*$/i.test(stem[0][0].v || '')) stem.length = 0;
        stem.push([{ t: 'img', data: photo, mime: info.mime, w: info.w, h: info.h }]);
      }
    }
    const options = ['A', 'B', 'C', 'D'].map((k) => [textToTokens(String(r[k] ?? '').replace(/[\r\n]+/g, ' ').trim())]);
    const ans = String(r.DA || '').trim().toUpperCase().slice(0, 1);
    questions.push({
      id: `tnpro-${table}-${r.ID}`.replace(/\s+/g, '_'),
      type: 'mcq',
      topic: table,
      category: (r.Phanloai || '').trim(),
      level: Math.min(4, Math.max(1, Number(r.MucDo) || 1)),
      stem,
      options,
      answer: ans,
      solution: cleanSolution(r.LoiGiai),
      layout: LAYOUT[r.n] || 0,
      source: 'TNPro Nganhang.accdb',
      createdAt: Date.now(),
    });
    count++;
    n++;
  }
  stats[table] = count;
}
writeFileSync(output, JSON.stringify({ format: 'tnpro-web-bank', version: 1, questions }));
console.log(JSON.stringify(stats, null, 1));
console.log(`Tổng: ${n} câu -> ${output}`);
