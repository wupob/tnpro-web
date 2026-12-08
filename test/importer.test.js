import './setup.js';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { textToRich, textToTokens, tokensToPlain } from '../src/rich.js';
import { makeVersions, itemAnswer } from '../src/exam.js';
import { examDocx } from '../src/render.js';
import { importDocx, parseQuestions, splitLabels } from '../src/importer.js';
import { validateQuestion } from '../src/model.js';

const T = (s, f = {}) => ({ t: 'text', v: s, ...f });

test('splitLabels tách nhiều phương án trên một dòng, nhận gạch chân', () => {
  const para = [T('A. '), { t: 'math', tex: 'x=1' }, T('\tB. 2\t'), T('C', { u: true }), T('. 3\tD. 4')];
  const segs = splitLabels(para, /(?:^|[\s\t ])([A-D])\s?\.(?=[\s \t]|$)/g);
  assert.deepEqual(segs.map((s) => s.label), ['A', 'B', 'C', 'D']);
});

test('parseQuestions: đủ 3 phần, đáp án theo gạch chân và dòng Đáp án', () => {
  const P = (s) => textToTokens(s);
  const paras = [
    P('PHẦN I. Trắc nghiệm'),
    P('Câu 1. (TH) Giá trị của $1+1$ là'),
    [T('A. 1\tB. '), T('B', { u: true }), T('x\tC. 2\tD. 3')].map((t) => t),
    P('Lời giải'),
    P('Ta có $1+1=2$. Chọn C'),
    P('Câu 2: Điểm A. nằm trên đường thẳng nào?'),
    P('A. d1'), P('B. d2'), [T('C', { color: 'FF0000' }), T('. d3')], P('D. d4'),
    P('PHẦN II'),
    P('Câu 1. Cho hàm số $y=x^2$.'),
    [T('a', { u: true }), T(') Hàm số chẵn.')],
    P('b) Đồng biến trên R.'),
    [T('c', { u: true }), T(') $y(0)=0$.')],
    P('d) $y(1)=2$.'),
    P('PHẦN III'),
    P('Câu 1. Tính $2^3$.'),
    P('Đáp án: 8'),
    P('------ HẾT ------'),
  ];
  const qs = parseQuestions(paras, { topic: 'X' });
  assert.equal(qs.length, 4);
  // Câu 1: gạch chân chữ B nằm trong nội dung phương án B ("Bx") -> không phải nhãn; đáp án lấy từ "Chọn C"
  assert.equal(qs[0].type, 'mcq');
  assert.equal(qs[0].level, 2);
  assert.equal(qs[0].options.length, 4);
  assert.equal(qs[0].answer, 'C');
  assert.equal(qs[1].answer, 'C');
  assert.match(tokensToPlain(qs[1].stem[0]), /Điểm A\. nằm/);
  assert.equal(qs[2].type, 'tf');
  assert.deepEqual(qs[2].answer, [true, false, true, false]);
  assert.equal(qs[3].type, 'short');
  assert.equal(qs[3].answer, '8');
  for (const q of qs) assert.deepEqual(validateQuestion(q), [], JSON.stringify(q.warnings));
});

test('Khứ hồi: sinh đề có đánh dấu đáp án -> đọc lại đúng đáp án', async () => {
  const mk = (i) => ({
    id: 'm' + i, type: 'mcq', topic: 'T', level: 1,
    stem: textToRich(`Câu hỏi số ${i}: tính $\\frac{${i}}{2}+\\sqrt{${i}}$.`),
    options: ['1', '2', '$\\dfrac{1}{3}$', '4'].map((s) => [textToTokens(s)]), answer: 'ABCD'[i % 4], solution: textToRich('Chọn ' + 'ABCD'[i % 4]),
  });
  const qs = [mk(1), mk(2), mk(3), mk(4),
    { id: 't', type: 'tf', topic: 'T', level: 2, stem: textToRich('Cho $f(x)=x$.'), statements: ['a', 'b', 'c', 'd'].map((s) => [textToTokens('Ý ' + s)]), answer: [false, true, true, false], solution: [] },
    { id: 's', type: 'short', topic: 'T', level: 3, stem: textToRich('Tính $3+4$.'), answer: '7', solution: [] }];
  const { versions } = makeVersions(qs, { count: 1, shuffleQuestions: true, shuffleOptions: true, seed: 3 });
  const { base64 } = await examDocx(versions, {}, {}, { showKey: true, showSolution: true, includeKey: true });
  const back = await importDocx(Buffer.from(base64, 'base64'), {});
  const expected = versions[0].parts.flatMap((p) => p.items.map(itemAnswer));
  assert.equal(back.length, 6);
  assert.deepEqual(back.map((q) => (q.type === 'tf' ? q.answer.map((x) => (x ? 'Đ' : 'S')).join('') : q.answer)), expected);
  assert.ok(back.every((q) => q.warnings.length === 0), JSON.stringify(back.map((q) => q.warnings)));
  // công thức được đọc lại dưới dạng OMML
  assert.ok(back[0].stem[0].some((t) => t.t === 'omml'));
});
