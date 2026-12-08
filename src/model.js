// Mô hình câu hỏi
// {
//   id, type: 'mcq' | 'tf' | 'short',
//   topic: chủ đề (chuyên đề), category: dạng/phân loại, level: 1..4,
//   stem: Rich,                       // câu dẫn
//   options: [Rich x4]  (mcq)  answer: 'A'..'D'
//   statements: [Rich x4] (tf) answer: [true,false,...]
//   answer: '3,5' (short)
//   solution: Rich, noShuffle: bool, layout: 0 (tự động) | 1 | 2 | 4 (số phương án mỗi dòng)
//   source, createdAt
// }
export const TYPES = {
  mcq: 'Trắc nghiệm 4 lựa chọn',
  tf: 'Đúng/Sai',
  short: 'Trả lời ngắn',
};
export const TYPE_SHORT = { mcq: 'TN', tf: 'Đ/S', short: 'TLN' };
export const LEVELS = { 1: 'Nhận biết', 2: 'Thông hiểu', 3: 'Vận dụng', 4: 'Vận dụng cao' };
export const LETTERS = ['A', 'B', 'C', 'D'];
export const TF_LABELS = ['a', 'b', 'c', 'd'];

export function uid() {
  if (globalThis.crypto?.randomUUID) return crypto.randomUUID();
  return 'q' + Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
}

export function validateQuestion(q) {
  const errs = [];
  if (!q.stem || !q.stem.length) errs.push('Thiếu câu dẫn');
  if (q.type === 'mcq') {
    if (!q.options || q.options.length !== 4) errs.push(`Có ${q.options?.length || 0}/4 phương án`);
    else if (q.options.some((o) => !o || !o.length)) errs.push('Có phương án rỗng');
    if (!LETTERS.includes(q.answer)) errs.push('Chưa xác định đáp án đúng');
  } else if (q.type === 'tf') {
    if (!q.statements || q.statements.length !== 4) errs.push(`Có ${q.statements?.length || 0}/4 ý a) b) c) d)`);
    if (!Array.isArray(q.answer) || q.answer.length !== (q.statements?.length || 4) || q.answer.some((x) => typeof x !== 'boolean'))
      errs.push('Chưa xác định đủ đúng/sai cho các ý');
  } else if (q.type === 'short') {
    if (q.answer == null || String(q.answer).trim() === '') errs.push('Chưa có đáp án (thêm dòng "Đáp án: ...")');
    else if (String(q.answer).replace(/\s/g, '').length > 4) errs.push('Đáp án trả lời ngắn nên tối đa 4 ký tự (theo phiếu trả lời)');
  }
  return errs;
}

export function answerText(q, ans = q.answer) {
  if (q.type === 'tf') return (ans || []).map((x) => (x === true ? 'Đ' : x === false ? 'S' : '?')).join('');
  return ans == null ? '' : String(ans);
}
