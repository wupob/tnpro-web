import temml from 'temml';
import { store, settings } from './store.js';
import { importDocx, importFlatOpc } from './importer.js';
import { TYPES, TYPE_SHORT, LEVELS, LETTERS, TF_LABELS, validateQuestion, answerText } from './model.js';
import { tokensToPlain } from './rich.js';
import { ommlText } from './math.js';
import { selectByMatrix, makeVersions, answerKeyCsv, findDuplicates, rng, matchRow } from './exam.js';
import { examDocx, examFlatOpc, questionsFlatOpc, questionsDocx } from './render.js';

const $ = (id) => document.getElementById(id);
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);

const state = {
  bank: [],
  byId: new Map(),
  basket: settings.get('basket', []),
  preview: [],
  page: 0,
  pageSize: 25,
  selected: new Set(),
  matrix: settings.get('matrix', []),
  hasWord: false,
};

// ---------- Trạng thái ----------
let statusTimer;
function status(msg, kind = '') {
  const el = $('status');
  el.hidden = !msg;
  el.className = 'status ' + kind;
  el.onclick = () => (el.hidden = true);
  el.textContent = msg || '';
  clearTimeout(statusTimer);
  if (msg && kind !== 'busy') statusTimer = setTimeout(() => (el.hidden = true), kind === 'err' ? 12000 : 6000);
}
async function busy(msg, fn) {
  status(msg + '...', 'busy');
  document.body.style.cursor = 'progress';
  try {
    const r = await fn();
    return r;
  } catch (e) {
    console.error(e);
    status('Lỗi: ' + (e.message || e), 'err');
  } finally {
    document.body.style.cursor = '';
  }
}

// ---------- Hiển thị câu hỏi ----------
function tokHtml(t) {
  if (t.t === 'text') {
    let h = esc(t.v).replace(/\t/g, ' &nbsp; ').replace(/\n/g, '<br>');
    if (t.b) h = `<b>${h}</b>`;
    if (t.i) h = `<i>${h}</i>`;
    if (t.u) h = `<u>${h}</u>`;
    return h;
  }
  if (t.t === 'math') {
    try {
      return temml.renderToString(t.tex, { throwOnError: false });
    } catch {
      return `<span class="omml">${esc(t.tex)}</span>`;
    }
  }
  if (t.t === 'omml') return `<span class="omml">${esc(ommlText(t.xml))}</span>`;
  if (t.t === 'img') return `<img src="data:${t.mime};base64,${t.data}" alt="hình" />`;
  return '';
}
const richHtml = (rich, max = 99) => (rich || []).slice(0, max).map((p) => p.map(tokHtml).join('')).join('<br>');

function questionCard(q, { checkbox = true, checked = false, full = false, extraBtns = '' } = {}) {
  const errs = q.warnings?.length ? q.warnings : validateQuestion(q);
  let opts = '';
  if (q.type === 'mcq')
    opts = (q.options || []).map((o, i) => `<span class="${LETTERS[i] === q.answer ? 'ok' : ''}">${LETTERS[i]}. ${richHtml(o)}</span>`).join(' &nbsp; ');
  else if (q.type === 'tf')
    opts = (q.statements || []).map((o, i) => `<div class="${q.answer?.[i] ? 'ok' : ''}">${TF_LABELS[i]}) ${richHtml(o)} ${q.answer?.[i] === true ? '(Đ)' : q.answer?.[i] === false ? '(S)' : ''}</div>`).join('');
  const ans = answerText(q);
  return `<div class="q ${errs.length ? 'warn' : ''}" data-id="${q.id}">
    ${checkbox ? `<input type="checkbox" class="sel" ${checked ? 'checked' : ''} />` : ''}
    <div class="body">
      <div class="meta"><span class="tag">${TYPE_SHORT[q.type] || '?'}</span><span>${esc(q.topic || '(chưa có chủ đề)')}</span>${q.category ? `<span>· ${esc(q.category)}</span>` : ''}<span>· Mức ${q.level || '?'}</span>${ans ? `<span class="tag ans">ĐA: ${esc(ans)}</span>` : ''}${q.solution?.length ? '<span>· có lời giải</span>' : ''}</div>
      <div class="stem">${richHtml(q.stem, full ? 99 : 3)}</div>
      ${opts ? `<div class="opts">${opts}</div>` : ''}
      ${errs.length ? `<div class="w">⚠ ${errs.map(esc).join(' · ')}</div>` : ''}
      ${extraBtns}
    </div></div>`;
}

// ---------- Ngân hàng ----------
async function loadBank() {
  state.bank = await store.all();
  state.byId = new Map(state.bank.map((q) => [q.id, q]));
  state.basket = state.basket.filter((id) => state.byId.has(id) || state.previewBasket?.has(id));
  refreshLists();
}

function topics() {
  return [...new Set(state.bank.map((q) => q.topic).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'vi'));
}
function categories(topic) {
  return [...new Set(state.bank.filter((q) => !topic || q.topic === topic).map((q) => q.category).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'vi'));
}
function fillSelect(sel, values, allLabel = 'Tất cả') {
  const cur = sel.value;
  sel.innerHTML = `<option value="">${allLabel}</option>` + values.map((v) => `<option>${esc(v)}</option>`).join('');
  if (values.includes(cur)) sel.value = cur;
}

function refreshLists() {
  const tps = topics();
  $('dl-topics').innerHTML = tps.map((t) => `<option value="${esc(t)}">`).join('');
  $('dl-cats').innerHTML = categories().map((t) => `<option value="${esc(t)}">`).join('');
  fillSelect($('f-topic'), tps);
  fillSelect($('f-cat'), categories($('f-topic').value));
  renderBank();
  renderMatrix();
  renderBasket();
  $('s-info').textContent = `Ngân hàng hiện có ${state.bank.length} câu, ${tps.length} chủ đề.`;
}

function filtered() {
  const t = $('f-topic').value;
  const c = $('f-cat').value;
  const ty = $('f-type').value;
  const lv = $('f-level').value;
  const txt = $('f-text').value.trim().toLowerCase();
  return state.bank.filter(
    (q) =>
      (!t || q.topic === t) && (!c || q.category === c) && (!ty || q.type === ty) && (!lv || String(q.level) === lv) &&
      (!txt || (q.stem || []).some((p) => tokensToPlain(p).toLowerCase().includes(txt)))
  );
}

function renderBank() {
  const list = filtered();
  const pages = Math.max(1, Math.ceil(list.length / state.pageSize));
  state.page = Math.min(state.page, pages - 1);
  const items = list.slice(state.page * state.pageSize, (state.page + 1) * state.pageSize);
  $('bank-count').textContent = `${list.length} câu · đã chọn ${state.selected.size}`;
  $('pg-info').textContent = `${state.page + 1}/${pages}`;
  $('bank-list').innerHTML = items.length
    ? items.map((q) => questionCard(q, { checked: state.selected.has(q.id) })).join('')
    : '<p class="muted">Không có câu hỏi. Vào tab <b>Nhập</b> để thêm, hoặc <b>⚙</b> để nạp ngân hàng TNPro.</p>';
  $('bank-selall').checked = items.length > 0 && items.every((q) => state.selected.has(q.id));
}

// ---------- Word ----------
async function wordRun(fn) {
  if (!state.hasWord) throw new Error('Chức năng này cần mở add-in trong Microsoft Word');
  return Word.run(fn);
}
async function readOoxml(whole) {
  return wordRun(async (ctx) => {
    const range = whole ? ctx.document.body : ctx.document.getSelection();
    const ox = range.getOoxml();
    await ctx.sync();
    return ox.value;
  });
}
async function insertOoxml(ooxml, where = 'Replace') {
  return wordRun(async (ctx) => {
    const sel = ctx.document.getSelection();
    sel.insertOoxml(ooxml, where);
    await ctx.sync();
  });
}
async function openNewDocument(base64) {
  const can = Office.context.requirements.isSetSupported('WordApi', '1.3');
  if (!can) return false;
  await Word.run(async (ctx) => {
    const d = ctx.application.createDocument(base64);
    await ctx.sync();
    d.open();
    await ctx.sync();
  });
  return true;
}
function download(name, data, mime) {
  const blob = data instanceof Blob ? data : new Blob([data], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(url);
    a.remove();
  }, 2000);
}
const b64ToBlob = (b64, mime) => new Blob([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], { type: mime });
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function getSettings() {
  return { font: settings.get('font', 'Times New Roman'), size: settings.get('size', 12) };
}

// ---------- Nhập ----------
function importDefaults() {
  return { topic: $('imp-topic').value.trim(), category: $('imp-cat').value.trim(), level: +$('imp-level').value, type: $('imp-type').value || null, source: 'Word' };
}
function showPreview(qs) {
  state.preview = qs;
  const bad = qs.filter((q) => q.warnings.length).length;
  const byType = Object.keys(TYPES).map((t) => `${qs.filter((q) => q.type === t).length} ${TYPE_SHORT[t]}`).join(', ');
  $('imp-summary').innerHTML = qs.length
    ? `Đọc được <b>${qs.length}</b> câu (${byType}). ${bad ? `<b style="color:#b45309">${bad} câu cần kiểm tra</b> (đánh dấu vàng).` : 'Không có lỗi.'}`
    : 'Không tìm thấy câu hỏi nào. Kiểm tra lại quy ước "Câu 1." ở phần hướng dẫn.';
  $('imp-list').innerHTML = qs.map((q) => questionCard(q, { checked: true, full: true })).join('');
  $('imp-actions').hidden = !qs.length;
}
function previewChecked() {
  const ids = new Set([...$('imp-list').querySelectorAll('.q')].filter((d) => d.querySelector('.sel').checked).map((d) => d.dataset.id));
  return state.preview.filter((q) => ids.has(q.id));
}
function cleanForSave(q) {
  const { warnings, number, ...rest } = q;
  return rest;
}

// ---------- Ma trận ----------
function availFor(r) {
  return state.bank.filter((q) => matchRow(q, r)).length;
}
function renderMatrix() {
  const tps = topics();
  const rows = state.matrix;
  $('mx-rows').innerHTML = rows
    .map((r, i) => {
      const cats = categories(r.topic);
      const av = availFor(r);
      return `<div class="mx" data-i="${i}">
        <select data-k="topic"><option value="">Chủ đề: tất cả</option>${tps.map((t) => `<option ${t === r.topic ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select>
        <select data-k="category"><option value="">Dạng: tất cả</option>${cats.map((t) => `<option ${t === r.category ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select>
        <select data-k="type"><option value="">Loại</option>${Object.entries(TYPE_SHORT).map(([k, v]) => `<option value="${k}" ${k === r.type ? 'selected' : ''}>${v}</option>`).join('')}</select>
        <select data-k="level"><option value="">Mức</option>${[1, 2, 3, 4].map((l) => `<option value="${l}" ${String(l) === String(r.level) ? 'selected' : ''}>${l}</option>`).join('')}</select>
        <input data-k="count" type="number" min="0" value="${r.count || 0}" />
        <button data-act="del" title="Xóa dòng">✕</button>
        <div class="avail ${av < (r.count || 0) ? 'bad' : ''}">Có sẵn ${av} câu${av < (r.count || 0) ? ' — không đủ!' : ''}</div>
      </div>`;
    })
    .join('');
  const total = rows.reduce((a, r) => a + (+r.count || 0), 0);
  $('mx-total').textContent = rows.length ? `Tổng: ${total} câu` : 'Chưa có dòng nào.';
  renderStats();
}
function renderStats() {
  const tps = topics();
  if (!tps.length) return ($('mx-stats').innerHTML = '<p class="muted">Ngân hàng trống.</p>');
  let h = '<table><tr><th>Chủ đề</th><th>NB</th><th>TH</th><th>VD</th><th>VDC</th><th>TN</th><th>Đ/S</th><th>TLN</th></tr>';
  for (const t of tps) {
    const qs = state.bank.filter((q) => q.topic === t);
    const c = (f) => qs.filter(f).length || '';
    h += `<tr><td>${esc(t)}</td>${[1, 2, 3, 4].map((l) => `<td>${c((q) => +q.level === l)}</td>`).join('')}${['mcq', 'tf', 'short'].map((ty) => `<td>${c((q) => q.type === ty)}</td>`).join('')}</tr>`;
  }
  $('mx-stats').innerHTML = h + '</table>';
}
function saveMatrix() {
  settings.set('matrix', state.matrix);
}

// ---------- Đề ----------
function basketQuestions() {
  return state.basket.map((id) => state.byId.get(id) || state.extra?.get(id)).filter(Boolean);
}
function renderBasket() {
  const qs = basketQuestions();
  const c = (t) => qs.filter((q) => q.type === t).length;
  const lv = [1, 2, 3, 4].map((l) => qs.filter((q) => +q.level === l).length);
  const invalid = qs.filter((q) => validateQuestion(q).length).length;
  $('basket-summary').innerHTML = qs.length
    ? `<b>Đề hiện có ${qs.length} câu</b>: Phần I ${c('mcq')} câu · Phần II ${c('tf')} câu · Phần III ${c('short')} câu<br><span class="muted">Mức độ: NB ${lv[0]} · TH ${lv[1]} · VD ${lv[2]} · VDC ${lv[3]}</span>${invalid ? `<br><span style="color:#c62828">${invalid} câu thiếu đáp án/phương án, sẽ được trình bày nhưng bảng đáp án có dấu ?</span>` : ''}`
    : 'Đề chưa có câu nào. Thêm câu từ tab <b>Ngân hàng</b> hoặc lấy theo <b>Ma trận</b>.';
  ['btn-x-new', 'btn-x-insert', 'btn-x-download', 'btn-x-csv'].forEach((id) => {
    $(id).disabled = !qs.length;
    $(id).title = qs.length ? '' : 'Đề chưa có câu hỏi: lấy câu ở tab Ma trận hoặc Ngân hàng trước';
  });
  $('basket-list').innerHTML = qs.map((q) => questionCard(q, { checkbox: false, extraBtns: `<button class="mini" data-rm="${q.id}">Bỏ khỏi đề</button>` })).join('');
}
function setBasket(ids) {
  state.basket = [...new Set(ids)];
  settings.set('basket', state.basket);
  renderBasket();
}

function examConfig() {
  return {
    count: +$('x-count').value || 1,
    startCode: +$('x-start').value || 101,
    randomCodes: $('x-randcodes').checked,
    shuffleQuestions: $('x-shq').checked,
    keepLevelOrder: $('x-level').checked,
    shuffleOptions: $('x-sho').checked,
    shuffleStatements: $('x-shs').checked,
    firstIsOriginal: $('x-orig').checked,
    continuousNumbering: $('x-cont').checked,
    headerInfo: {
      dept: $('h-dept').value, school: $('h-school').value, title: $('h-title').value,
      year: $('h-year').value, subject: $('h-subject').value, time: $('h-time').value,
    },
  };
}
const HEADER_IDS = ['h-dept', 'h-school', 'h-title', 'h-year', 'h-subject', 'h-time', 'x-count', 'x-start'];
const CHECK_IDS = ['x-randcodes', 'x-shq', 'x-level', 'x-sho', 'x-shs', 'x-orig', 'x-cont', 'x-key', 'x-sol'];
function saveExamForm() {
  const f = {};
  HEADER_IDS.forEach((id) => (f[id] = $(id).value));
  CHECK_IDS.forEach((id) => (f[id] = $(id).checked));
  settings.set('examForm', f);
}
function loadExamForm() {
  const f = settings.get('examForm', null);
  if (!f) return;
  HEADER_IDS.forEach((id) => f[id] != null && ($(id).value = f[id]));
  CHECK_IDS.forEach((id) => f[id] != null && ($(id).checked = f[id]));
}

let lastVersions = null;
function buildVersions() {
  const qs = basketQuestions();
  if (!qs.length) throw new Error('Đề chưa có câu hỏi nào');
  const cfg = examConfig();
  saveExamForm();
  const { versions, seed } = makeVersions(qs, cfg);
  lastVersions = { versions, cfg, seed };
  return lastVersions;
}

// ---------- Sự kiện ----------
function bind() {
  document.querySelectorAll('#tabs button').forEach((b) =>
    b.addEventListener('click', () => {
      document.querySelectorAll('#tabs button').forEach((x) => x.classList.toggle('active', x === b));
      document.querySelectorAll('.tab').forEach((t) => t.classList.toggle('active', t.id === 'tab-' + b.dataset.tab));
    })
  );

  // Nhập
  $('btn-read-sel').onclick = () => busy('Đang đọc vùng chọn', async () => {
    const xml = await readOoxml(false);
    showPreview(importFlatOpc(xml, importDefaults()));
    status('');
  });
  $('btn-read-doc').onclick = () => busy('Đang đọc tài liệu', async () => {
    const xml = await readOoxml(true);
    showPreview(importFlatOpc(xml, importDefaults()));
    status('');
  });
  $('file-docx').onchange = (e) => busy('Đang đọc file', async () => {
    const f = e.target.files[0];
    if (!f) return;
    const d = importDefaults();
    if (!d.topic) d.topic = f.name.replace(/\.docx$/i, '');
    showPreview(await importDocx(await f.arrayBuffer(), { ...d, source: f.name }));
    e.target.value = '';
    status('');
  });
  $('btn-reformat').onclick = () => busy('Đang chuẩn hóa', async () => {
    const xml = await readOoxml(false);
    const qs = importFlatOpc(xml, importDefaults());
    if (!qs.length) throw new Error('Vùng chọn không có câu hỏi dạng "Câu 1."');
    const { ooxml, mathErrors } = questionsFlatOpc(qs, getSettings(), { showKey: true, showSolution: qs.some((q) => q.solution.length), startNumber: qs[0].number || 1 });
    await insertOoxml(ooxml, 'Replace');
    status(`Đã chuẩn hóa ${qs.length} câu.${mathErrors ? ` ${mathErrors} công thức LaTeX không chuyển được (tô đỏ).` : ''}`, 'ok');
  });
  $('btn-imp-save').onclick = () => busy('Đang lưu', async () => {
    const qs = previewChecked().map(cleanForSave);
    if (!qs.length) throw new Error('Chưa chọn câu nào');
    await store.putMany(qs);
    await loadBank();
    showPreview([]);
    status(`Đã lưu ${qs.length} câu vào ngân hàng.`, 'ok');
  });
  $('btn-imp-basket').onclick = () => busy('Đang thêm', async () => {
    const qs = previewChecked().map(cleanForSave);
    await store.putMany(qs);
    await loadBank();
    setBasket([...state.basket, ...qs.map((q) => q.id)]);
    showPreview([]);
    status(`Đã lưu và thêm ${qs.length} câu vào đề.`, 'ok');
  });
  $('btn-imp-clear').onclick = () => showPreview([]);

  // Ngân hàng
  ['f-topic', 'f-cat', 'f-type', 'f-level'].forEach((id) =>
    $(id).addEventListener('change', () => {
      if (id === 'f-topic') fillSelect($('f-cat'), categories($('f-topic').value));
      state.page = 0;
      renderBank();
    })
  );
  let tmr;
  $('f-text').oninput = () => {
    clearTimeout(tmr);
    tmr = setTimeout(() => ((state.page = 0), renderBank()), 250);
  };
  $('pg-prev').onclick = () => ((state.page = Math.max(0, state.page - 1)), renderBank());
  $('pg-next').onclick = () => (state.page++, renderBank());
  $('bank-list').addEventListener('change', (e) => {
    if (!e.target.classList.contains('sel')) return;
    const id = e.target.closest('.q').dataset.id;
    e.target.checked ? state.selected.add(id) : state.selected.delete(id);
    $('bank-count').textContent = `${filtered().length} câu · đã chọn ${state.selected.size}`;
  });
  $('bank-selall').onchange = (e) => {
    $('bank-list').querySelectorAll('.q').forEach((d) => {
      d.querySelector('.sel').checked = e.target.checked;
      e.target.checked ? state.selected.add(d.dataset.id) : state.selected.delete(d.dataset.id);
    });
    renderBank();
  };
  const selectedQs = () => [...state.selected].map((id) => state.byId.get(id)).filter(Boolean);
  $('btn-bank-basket').onclick = () => {
    const qs = selectedQs();
    if (!qs.length) return status('Chưa chọn câu nào', 'err');
    setBasket([...state.basket, ...qs.map((q) => q.id)]);
    state.selected.clear();
    renderBank();
    status(`Đã thêm ${qs.length} câu vào đề (đề có ${state.basket.length} câu).`, 'ok');
  };
  $('btn-bank-insert').onclick = () => busy('Đang chèn', async () => {
    const qs = selectedQs();
    if (!qs.length) throw new Error('Chưa chọn câu nào');
    const { ooxml } = questionsFlatOpc(qs, getSettings(), { showKey: true, showSolution: true });
    await insertOoxml(ooxml, 'Replace');
    status(`Đã chèn ${qs.length} câu tại vị trí con trỏ.`, 'ok');
  });
  $('btn-bank-del').onclick = () => busy('Đang xóa', async () => {
    const ids = [...state.selected];
    if (!ids.length) throw new Error('Chưa chọn câu nào');
    if (!confirm(`Xóa ${ids.length} câu khỏi ngân hàng? Không thể khôi phục.`)) return;
    await store.remove(ids);
    state.selected.clear();
    await loadBank();
    status(`Đã xóa ${ids.length} câu.`, 'ok');
  });
  $('btn-bank-edit').onclick = () => {
    if (!state.selected.size) return status('Chưa chọn câu nào', 'err');
    $('edit-n').textContent = state.selected.size;
    ['e-topic', 'e-cat'].forEach((id) => ($(id).value = ''));
    $('e-level').value = '';
    $('e-layout').value = '';
    $('e-lock').checked = false;
    $('dlg-edit').showModal();
  };
  $('dlg-edit').addEventListener('close', () => {
    if ($('dlg-edit').returnValue !== 'ok') return;
    busy('Đang lưu', async () => {
      const qs = selectedQs().map((q) => ({
        ...q,
        ...($('e-topic').value.trim() ? { topic: $('e-topic').value.trim() } : {}),
        ...($('e-cat').value.trim() ? { category: $('e-cat').value.trim() } : {}),
        ...($('e-level').value ? { level: +$('e-level').value } : {}),
        ...($('e-layout').value !== '' ? { layout: +$('e-layout').value } : {}),
        ...($('e-lock').checked ? { noShuffle: true } : {}),
      }));
      await store.putMany(qs);
      await loadBank();
      status(`Đã cập nhật ${qs.length} câu.`, 'ok');
    });
  });
  $('btn-bank-export').onclick = () => busy('Đang xuất', async () => {
    download(`nganhang-${new Date().toISOString().slice(0, 10)}.json`, await store.exportJson(), 'application/json');
    status('Đã tạo file JSON.', 'ok');
  });
  $('file-json').onchange = (e) => busy('Đang nhập JSON', async () => {
    const f = e.target.files[0];
    if (!f) return;
    const n = await store.importJson(await f.text());
    e.target.value = '';
    await loadBank();
    status(`Đã nhập ${n} câu.`, 'ok');
  });
  $('btn-bank-dups').onclick = () => {
    const d = findDuplicates(filtered());
    state.selected = new Set(d.map(([, b]) => b.id));
    renderBank();
    status(d.length ? `Có ${d.length} câu trùng câu dẫn — đã chọn các bản trùng để bạn xem/xóa.` : 'Không có câu trùng.', d.length ? '' : 'ok');
  };

  // Ma trận
  $('mx-rows').addEventListener('change', (e) => {
    const row = e.target.closest('.mx');
    if (!row) return;
    const r = state.matrix[+row.dataset.i];
    const k = e.target.dataset.k;
    r[k] = k === 'count' ? +e.target.value : e.target.value;
    if (k === 'topic') r.category = '';
    saveMatrix();
    renderMatrix();
  });
  $('mx-rows').addEventListener('click', (e) => {
    if (e.target.dataset.act !== 'del') return;
    state.matrix.splice(+e.target.closest('.mx').dataset.i, 1);
    saveMatrix();
    renderMatrix();
  });
  $('btn-mx-add').onclick = () => {
    state.matrix.push({ topic: '', category: '', type: '', level: '', count: 1 });
    saveMatrix();
    renderMatrix();
  };
  $('btn-mx-2025').onclick = () => {
    state.matrix = [
      { type: 'mcq', level: 1, count: 6 }, { type: 'mcq', level: 2, count: 4 }, { type: 'mcq', level: 3, count: 2 },
      { type: 'tf', level: 2, count: 2 }, { type: 'tf', level: 3, count: 2 },
      { type: 'short', level: 3, count: 4 }, { type: 'short', level: 4, count: 2 },
    ].map((r) => ({ topic: '', category: '', ...r }));
    saveMatrix();
    renderMatrix();
  };
  $('btn-mx-clear').onclick = () => {
    state.matrix = [];
    saveMatrix();
    renderMatrix();
  };
  $('btn-mx-build').onclick = () => {
    const keep = $('mx-append').checked;
    const exclude = new Set(keep ? state.basket : []);
    const { picked, shortages } = selectByMatrix(state.bank, state.matrix, rng(Date.now() & 0x7fffffff), exclude);
    setBasket([...(keep ? state.basket : []), ...picked.map((q) => q.id)]);
    status(
      `Đã lấy ${picked.length} câu vào đề.` + (shortages.length ? ` Thiếu: ${shortages.map((s) => `${s.row.topic || 'tất cả'}/${TYPE_SHORT[s.row.type] || '*'}/mức ${s.row.level || '*'} (${s.got}/${s.need})`).join('; ')}` : ''),
      shortages.length ? 'err' : 'ok'
    );
  };

  // Đề
  $('basket-list').addEventListener('click', (e) => {
    const id = e.target.dataset.rm;
    if (id) setBasket(state.basket.filter((x) => x !== id));
  });
  $('btn-basket-clear').onclick = () => confirm('Bỏ hết câu khỏi đề?') && setBasket([]);
  $('btn-x-new').onclick = () => busy('Đang tạo đề', async () => {
    const { versions, cfg } = buildVersions();
    const r = await examDocx(versions, cfg, getSettings(), { includeKey: $('x-key').checked });
    if (!(await openNewDocument(r.base64))) {
      download('de-thi.docx', b64ToBlob(r.base64, DOCX_MIME));
      status('Word này chưa hỗ trợ mở tài liệu mới, đã tải file .docx xuống.', 'ok');
    }
    if ($('x-sol').checked) {
      const s = await examDocx(versions, cfg, getSettings(), { showKey: true, showSolution: true, includeKey: false });
      if (!(await openNewDocument(s.base64))) download('de-thi-loi-giai.docx', b64ToBlob(s.base64, DOCX_MIME));
    }
    reportResult(versions, r.mathErrors);
  });
  $('btn-x-insert').onclick = () => busy('Đang chèn đề', async () => {
    const { versions, cfg } = buildVersions();
    const r = examFlatOpc(versions, cfg, getSettings(), { includeKey: $('x-key').checked });
    await wordRun(async (ctx) => {
      ctx.document.body.insertOoxml(r.ooxml, 'End');
      await ctx.sync();
    });
    reportResult(versions, r.mathErrors);
  });
  $('btn-x-download').onclick = () => busy('Đang tạo file', async () => {
    const { versions, cfg } = buildVersions();
    const r = await examDocx(versions, cfg, getSettings(), { includeKey: $('x-key').checked });
    download('de-thi.docx', b64ToBlob(r.base64, DOCX_MIME));
    if ($('x-sol').checked) {
      const s = await examDocx(versions, cfg, getSettings(), { showKey: true, showSolution: true, includeKey: false });
      download('de-thi-loi-giai.docx', b64ToBlob(s.base64, DOCX_MIME));
    }
    reportResult(versions, r.mathErrors);
  });
  $('btn-x-csv').onclick = () => {
    try {
      const v = lastVersions || buildVersions();
      download('dap-an.csv', answerKeyCsv(v.versions), 'text/csv');
      status(lastVersions ? 'Đáp án của lần tạo đề gần nhất.' : 'Đã tạo đáp án (chưa tạo đề, hãy tạo đề với cùng lần trộn này).', 'ok');
    } catch (e) {
      status(e.message, 'err');
    }
  };
  [...HEADER_IDS, ...CHECK_IDS].forEach((id) => $(id).addEventListener('change', () => ((lastVersions = null), saveExamForm())));

  // Cài đặt
  $('btn-s-save').onclick = () => {
    settings.set('font', $('s-font').value || 'Times New Roman');
    settings.set('size', +$('s-size').value || 12);
    status('Đã lưu cài đặt.', 'ok');
  };
  $('btn-s-sample').onclick = () => busy('Đang nạp ngân hàng TNPro (khoảng 11 MB)', async () => {
    const res = await fetch('data/nganhang-toan12.json').catch(() => null);
    if (!res || !res.ok) {
      status('Chọn file nganhang-toan12.json (có trong thư mục cài đặt TNPro Web).', '');
      $('file-json').click();
      return;
    }
    const n = await store.importJson(await res.text());
    await loadBank();
    status(`Đã nạp ${n} câu từ ngân hàng TNPro.`, 'ok');
  });
  $('btn-s-clear').onclick = () => busy('Đang xóa', async () => {
    if (!confirm('Xóa TOÀN BỘ ngân hàng câu hỏi trên máy này? Nên Xuất JSON để sao lưu trước.')) return;
    await store.clear();
    setBasket([]);
    await loadBank();
    status('Đã xóa ngân hàng.', 'ok');
  });
}

function reportResult(versions, mathErrors) {
  const codes = versions.map((v) => v.code).join(', ');
  $('x-result').textContent = `Đã tạo ${versions.length} mã đề: ${codes}.` + (mathErrors ? ` Có ${mathErrors} công thức LaTeX không chuyển được (in màu đỏ).` : '');
  status(`Xong: ${versions.length} mã đề (${codes}).`, 'ok');
}

async function start() {
  $('s-font').value = settings.get('font', 'Times New Roman');
  $('s-size').value = settings.get('size', 12);
  loadExamForm();
  bind();
  await loadBank();
}

if (window.Office && Office.onReady) {
  Office.onReady((info) => {
    state.hasWord = info.host === Office.HostType.Word;
    start();
  });
} else start();
