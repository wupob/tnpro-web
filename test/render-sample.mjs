// Sinh đề mẫu từ ngân hàng đã chuyển đổi: node test/render-sample.mjs out.docx
import './setup.js';
import { readFileSync, writeFileSync } from 'node:fs';
import { makeVersions, selectByMatrix, rng } from '../src/exam.js';
import { examDocx } from '../src/render.js';
import { textToRich, textToTokens } from '../src/rich.js';

const bank = JSON.parse(readFileSync(new URL('../data/nganhang-toan12.json', import.meta.url), 'utf8')).questions;
const { picked } = selectByMatrix(bank, [
  { topic: 'PHUONG PHAP TOA DO TRONG KHONG GIAN', count: 3 },
  { topic: 'NGUYEN HAM', level: 2, count: 3 },
  { topic: 'SO PHUC', count: 3 },
  { topic: 'HINH HOC KHONG GIAN', count: 2 },
  { topic: 'BBT', count: 1 },
], rng(7));
const tf = {
  id: 'tf1', type: 'tf', topic: 'Demo', level: 2,
  stem: textToRich('Cho hàm số $f(x)=x^3-3x+1$.'),
  statements: ['Hàm số đồng biến trên $(1;+\\infty)$.', 'Đạo hàm $f\'(x)=3x^2-3$.', 'Giá trị cực đại của hàm số bằng $-1$.', '$\\int_0^1 f(x)\\,dx=-\\dfrac{1}{4}$.'].map((s) => [textToTokens(s)]),
  answer: [true, true, false, false],
  solution: textToRich('a) Đúng vì $f\'(x)>0$ khi $x>1$.\nc) Sai: $f(-1)=3$.'),
};
const sa = {
  id: 's1', type: 'short', topic: 'Demo', level: 3,
  stem: textToRich('Tính $\\displaystyle\\lim_{x\\to 2}\\frac{x^2-4}{x-2}$.'), answer: '4', solution: textToRich('Ta có $\\frac{x^2-4}{x-2}=x+2\\to 4$.'),
};
const qs = [...picked, tf, { ...tf, id: 'tf2' }, sa, { ...sa, id: 's2', answer: '-0,5' }];
const { versions } = makeVersions(qs, { count: 2, startCode: 101, shuffleQuestions: true, shuffleOptions: true, seed: 42 });
const cfg = { headerInfo: { dept: 'Sở GD&ĐT An Giang', school: 'Trường THPT Demo', title: 'Đề kiểm tra giữa kỳ I', year: 'Năm học 2026 - 2027', subject: 'TOÁN 12', time: 90 } };
const out = process.argv[2] || 'sample.docx';
const r = await examDocx(versions, cfg, {}, {});
writeFileSync(out, Buffer.from(r.base64, 'base64'));
const r2 = await examDocx(versions.slice(0, 1), cfg, {}, { showSolution: true, showKey: true, includeKey: false });
writeFileSync(out.replace(/\.docx$/, '-loigiai.docx'), Buffer.from(r2.base64, 'base64'));
console.log('ok', out, 'mathErrors', r.mathErrors);
