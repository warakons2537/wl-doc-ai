// WL เอกสาร AI — ร่างบันทึกข้อความและคำสั่ง โรงเรียนบ้านวังลึก(ยุวนาฏชนูทิศ)
import * as db from './db.js?v=2';
import { buildDocx, PAGE_BREAK, isTable, MARGIN_DEFAULT, MARGIN_LR_MAX, marginsOf } from './docx.js?v=4';
import { cleanText, memoDate, todayISO } from './thai.js';
import { blankDoc, forms, docFromForm, formText, ROLES, TYPE_NAME, AUTHORITY, isCommittee } from './templates.js?v=2';
import { checkDoc, replaceFirst } from './check.js';
import { findHoles, fillHoles } from './holes.js';
import { blankClaim, buildClaimDocx, checkClaim, pageOrder } from './claim.js?v=2';
import { drawClaimEditor, claimTitle } from './claim-ui.js?v=2';

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const app = $('#app');
const MAX_FILE = 5 * 1024 * 1024;

const S = {
  me: null, staff: [], people: [], ctx: null,
  view: 'home', type: 'memo', brief: '', web: false, selForm: null, attach: null,
  doc: null, docId: null, undo: [], saveState: '', tab: 'edit',
  history: null, summary: null,
};

// ------------------------------------------------------------------ เครื่องมือเล็ก
function toast(msg, ms = 3500) {
  const t = document.createElement('div'); t.className = 'toast'; t.textContent = msg;
  document.body.appendChild(t); setTimeout(() => t.remove(), ms);
}
const guard = (fn) => async (...a) => { try { await fn(...a); } catch (e) { console.error(e); toast(e.message || String(e), 5000); } };
// กันสั่ง AI ซ้อนกัน (ผลที่มาทีหลังจะเขียนทับผลแรก)
let aiBusy = false;
async function aiOnce(fn) {
  if (aiBusy) throw new Error('รอให้ AI ทำงานเสร็จก่อน');
  aiBusy = true;
  try { return await fn(); } finally { aiBusy = false; }
}
async function busy(btn, label, fn) {
  const old = btn.innerHTML; btn.disabled = true; btn.innerHTML = `<span class="spin"></span>${esc(label)}`;
  try { return await fn(); } finally { btn.disabled = false; btn.innerHTML = old; }
}
const PREFIX = /^(นางสาว|นาง|นาย|ว่าที่\s*ร้อยตรี(หญิง)?|ว่าที่\s*ร\.\s*ต\.\s*(หญิง)?|ดร\.)\s*/;
const norm = (s) => cleanText(s).replace(PREFIX, '').replace(/\s+/g, '');
const findPerson = (name) => { const n = norm(name); return n ? S.people.find((p) => norm(p.name) === n) : null; };
const lines = (v) => String(v ?? '').split('\n').map((x) => x.trim()).filter(Boolean);
const strs = (a) => (Array.isArray(a) ? a : [a]).map((x) => cleanText(x)).filter(Boolean);
function readFile(file, as) {
  return new Promise((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result); r.onerror = () => rej(new Error('อ่านไฟล์ไม่สำเร็จ'));
    as === 'buffer' ? r.readAsArrayBuffer(file) : r.readAsDataURL(file);
  });
}
// แปลงไฟล์ที่แนบ: docx → ข้อความ (mammoth), PDF/รูป → base64 ส่งให้ AI อ่านเอง
// ย่อรูปถ่ายจากมือถือ (มักใหญ่เกิน 5 MB) ให้เหลือด้านยาวไม่เกิน 2000 px
async function shrinkImage(file) {
  if (!/^image\/(jpeg|png|webp|heic|heif)$/.test(file.type) || !window.createImageBitmap) return file;
  try {
    const bmp = await createImageBitmap(file);
    const k = Math.min(1, 2000 / Math.max(bmp.width, bmp.height));
    if (k === 1 && file.size <= MAX_FILE && !/heic|heif/.test(file.type)) return file;
    const c = document.createElement('canvas');
    c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
    g.drawImage(bmp, 0, 0, c.width, c.height);
    const blob = await new Promise((res) => c.toBlob(res, 'image/jpeg', 0.85));
    return blob ? new File([blob], 'รูปถ่าย.jpg', { type: 'image/jpeg' }) : file;
  } catch { return file; }
}
async function prepareFile(file) {
  file = await shrinkImage(file);
  if (file.size > MAX_FILE) throw new Error('ไฟล์ใหญ่เกิน 5 MB');
  const name = file.name || 'ไฟล์';
  if (/\.docx$/i.test(name)) {
    if (!window.mammoth) throw new Error('โหลดตัวอ่านไฟล์ Word ไม่สำเร็จ');
    const { value } = await window.mammoth.extractRawText({ arrayBuffer: await readFile(file, 'buffer') });
    const text = cleanText(value).slice(0, 12000);
    if (text.length < 10) throw new Error('ไฟล์ Word นี้ไม่มีข้อความให้อ่าน');
    return { name, text };
  }
  const EXT = { pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', webp: 'image/webp', heic: 'image/heic', heif: 'image/heif' };
  const mime = file.type || EXT[(name.split('.').pop() || '').toLowerCase()] || '';
  if (!/^(application\/pdf|image\/(png|jpeg|webp|heic|heif))$/.test(mime)) throw new Error('รองรับไฟล์ Word (.docx), PDF หรือรูปภาพ');
  const data = String(await readFile(file)).split(',')[1];
  return { name, file: { mime, data } };
}

// ------------------------------------------------------------------ เริ่มระบบ
async function boot() {
  if (!db.client) { app.innerHTML = '<div class="card center"><h2>เปิดระบบไม่สำเร็จ</h2><p>โหลดไลบรารีไม่ครบ ลองเปิดหน้านี้ใหม่</p></div>'; return; }
  const ses = await db.session();
  if (!ses) return showLogin();
  const prof = await db.myProfile(ses.user.id).catch(() => null);
  S.me = prof || { id: ses.user.id, full_name: ses.user.email, role: 'pending' };
  if (S.me.role !== 'teacher' && S.me.role !== 'admin') {
    app.innerHTML = `<div class="card center"><h2>รออนุมัติ</h2><p>บัญชีนี้ยังไม่ได้รับอนุมัติในระบบ WL Admin เมื่ออนุมัติแล้วให้เปิดหน้านี้ใหม่</p><button class="btn" id="out">ออกจากระบบ</button></div>`;
    $('#out').onclick = logout; return;
  }
  await loadPeople();
  goHome();
}

async function loadPeople() {
  let school = {};
  try { const r = await db.ai('staff'); S.staff = r.staff || []; school = r.school || {}; } catch (e) { console.warn(e); toast('โหลดรายชื่อบุคลากรไม่สำเร็จ ยังพิมพ์ชื่อเองได้'); }
  const sname = cleanText(school.school_name) || 'บ้านวังลึก(ยุวนาฏชนูทิศ)';
  const schoolName = `โรงเรียน${sname}`;
  const where = [school.district && `อำเภอ${cleanText(school.district)}`, school.province && `จังหวัด${cleanText(school.province)}`].filter(Boolean).join(' ') || 'อำเภอศรีสำโรง จังหวัดสุโขทัย';
  const dirName = cleanText(school.director_name);
  const dirPos = `${cleanText(school.director_title) || 'ผู้อำนวยการโรงเรียน'}${sname}`;
  S.people = [
    ...(dirName ? [{ name: dirName, signPosition: dirPos, tablePosition: 'ผู้อำนวยการโรงเรียน' }] : []),
    ...S.staff.filter((p) => norm(p.name) !== norm(dirName)),
  ];
  const mine = findPerson(S.me.full_name);
  S.ctx = {
    school: schoolName,
    schoolFull: `${schoolName} ${where}`,
    director: { name: dirName, position: [dirPos] },
    me: mine ? { name: mine.name, position: [mine.signPosition] } : { name: cleanText(S.me.full_name), position: [] },
  };
}

function showLogin() {
  app.innerHTML = `
  <form class="card login" id="lf">
    <a class="back-link" href="../">← กลับหน้าทางเข้า</a>
    <img class="logo-big" src="img/logo-192.png" alt="">
    <h1>WL เอกสาร AI</h1>
    <p class="muted">ร่างบันทึกข้อความและคำสั่งตามระเบียบงานสารบรรณ<br>เข้าสู่ระบบด้วยบัญชีเดียวกับ WL Admin</p>
    <label class="field"><span>อีเมล</span><input name="email" type="email" required autocomplete="username"></label>
    <label class="field"><span>รหัสผ่าน</span><input name="password" type="password" required autocomplete="current-password"></label>
    <button class="btn primary wide">เข้าสู่ระบบ</button>
  </form>`;
  $('#lf').onsubmit = guard(async (e) => {
    e.preventDefault();
    const f = new FormData(e.target);
    await busy($('#lf button'), 'กำลังเข้าสู่ระบบ', () => db.signIn(f.get('email'), f.get('password')));
    boot();
  });
}
async function logout() { await db.signOut(); location.reload(); }

// แถบบนของหน้าแก้เอกสาร
function topbar(inner = '') {
  return `<header class="top">
    <button class="brand" data-go="home"><img src="img/logo-32.png" alt=""><span>WL เอกสาร AI</span></button>
    <div class="top-right">${inner}
      <button class="btn ghost small" data-go="history">เอกสารของฉัน</button>
      <button class="btn ghost small" id="logout" title="ออกจากระบบ">ออก</button>
    </div>
  </header>`;
}
function bindTop() {
  $$('[data-go="home"]').forEach((b) => { b.onclick = () => leaveEditor(goHome); });
  $$('[data-go="history"]').forEach((b) => { b.onclick = () => leaveEditor(goHistory); });
  $$('[data-go="forms"]').forEach((b) => { b.onclick = () => leaveEditor(goForms); });
  $$('[data-go="summary"]').forEach((b) => { b.onclick = () => leaveEditor(goSumInput); });
  const lo = $('#logout'); if (lo) lo.onclick = () => leaveEditor(logout);
}

// ------------------------------------------------------------------ โครงหน้า: แถบซ้าย | เนื้อหา | ผู้ช่วย AI
const NAV = [['home', 'หน้าแรก', '⌂'], ['history', 'เอกสารของฉัน', '☰'], ['forms', 'แม่แบบ', '▦'], ['summary', 'สรุปหนังสือรับ', '✉']];
function shell(view, main, assist = '') {
  return `<div class="shell${assist ? ' has-assist' : ''}">
    <aside class="side">
      <button class="brand" data-go="home"><img src="img/logo-32.png" alt=""><span>WL เอกสาร AI</span></button>
      <nav class="nav">${NAV.map(([k, t, ic]) => `<button data-go="${k}" class="${view === k ? 'on' : ''}" ${view === k ? 'aria-current="page"' : ''}><i aria-hidden="true">${ic}</i>${t}</button>`).join('')}</nav>
      <div class="me"><span class="avatar" aria-hidden="true">${esc((S.ctx?.me?.name || S.me?.full_name || '?').replace(PREFIX, '').slice(0, 1))}</span>
        <span class="me-name">${esc(S.ctx?.me?.name || S.me?.full_name || '')}</span>
        <button class="btn ghost small" id="logout" title="ออกจากระบบ">ออก</button></div>
    </aside>
    <main class="main">${main}</main>
    ${assist ? `<aside class="assist" aria-label="ผู้ช่วย AI">${assist}</aside>` : ''}
  </div>`;
}

// ------------------------------------------------------------------ หน้าแรก
const CREATE = [
  { k: 'memo', name: 'บันทึกข้อความ', sub: 'แบบเปล่า ตามระเบียบ' },
  { k: 'order', name: 'คำสั่ง', sub: 'แบบเปล่า พร้อมข้อความอำนาจ' },
  { k: 'claim', name: 'ขออนุมัติใช้เงิน+เบิก', sub: 'ชุดเอกสารครบในไฟล์เดียว' },
  { k: 'forms', name: 'แม่แบบอื่น', sub: 'เลือกจากคลังแบบฟอร์ม' },
];
const QUICK = [
  { t: 'memo', label: 'ขออนุญาตไปราชการ', text: 'ร่างบันทึกขออนุญาตไปราชการ เพื่อ... ที่... วันที่...' },
  { t: 'memo', label: 'ขออนุมัติโครงการ', text: 'ร่างบันทึกขออนุมัติดำเนินโครงการ... วันที่... งบประมาณ... บาท' },
  { t: 'order', label: 'แต่งตั้งคณะกรรมการ', text: 'ร่างคำสั่งแต่งตั้งคณะกรรมการจัดงาน... วันที่... มีฝ่าย...' },
];

function assistPanel() {
  if (S.type !== 'memo' && S.type !== 'order') S.type = 'memo';
  const ph = S.selForm?.hint || (S.type === 'order'
    ? 'เช่น แต่งตั้งคณะกรรมการจัดงานวันเด็ก วันที่ 9 มกราคม 2570 มีฝ่ายสถานที่ ฝ่ายรางวัล ฝ่ายประเมินผล'
    : 'เช่น ขออนุญาตไปอบรมการจัดการเรียนรู้เชิงรุก ที่ สพป.สุโขทัย เขต 2 วันที่ 20 ธันวาคม 2569');
  return `<div class="as-head"><b>ผู้ช่วย AI</b></div>
    <div class="as-body">
      <div class="as-hello"><span class="as-ic" aria-hidden="true">✦</span><p>บอกสิ่งที่ต้องการ แล้วให้ AI ร่างเอกสารให้</p></div>
      <div class="chips">${QUICK.map((q, i) => `<button class="chip-btn" data-quick="${i}">${esc(q.label)}</button>`).join('')}
        <button class="chip-btn" data-go="summary">สรุปหนังสือที่ได้รับ</button></div>
    </div>
    <div class="as-input">
      <div class="seg small" role="tablist" aria-label="ประเภทเอกสาร">
        ${['memo', 'order'].map((t) => `<button role="tab" aria-selected="${S.type === t}" class="${S.type === t ? 'on' : ''}" data-type="${t}">${TYPE_NAME[t]}</button>`).join('')}
      </div>
      <div class="chips">
        ${S.selForm ? `<span class="chip">แบบฟอร์ม: ${esc(S.selForm.name)} <button data-x="form" aria-label="เอาแบบฟอร์มออก">×</button></span>` : ''}
        ${S.attach ? `<span class="chip">ต้นฉบับ: ${esc(S.attach.name)} <button data-x="attach" aria-label="เอาไฟล์ออก">×</button></span>` : ''}
      </div>
      <textarea id="brief" rows="4" aria-label="สิ่งที่ต้องการให้ AI ร่าง" placeholder="${esc(ph)}">${esc(S.brief)}</textarea>
      <div class="as-tools">
        <label class="icon-btn" title="แนบแบบฟอร์มต้นฉบับ (Word, PDF, รูป)"><input type="file" id="attach" accept=".docx,.pdf,image/*" hidden><span aria-hidden="true">📎</span><span class="sr">แนบแบบฟอร์มต้นฉบับ</span></label>
        <label class="check small"><input type="checkbox" id="web" ${S.web ? 'checked' : ''}> ค้นตัวอย่างจากเว็บ</label>
        <button class="btn primary" id="draft">ให้ AI ร่าง</button>
      </div>
      <p class="as-note">ร่างจาก AI · ตรวจก่อนใช้งานจริงเสมอ · ไม่ควรใส่ข้อมูลส่วนตัวของนักเรียน</p>
    </div>`;
}

function goHome() {
  S.view = 'home';
  const main = `<div class="page">
    <h1 class="hello">วันนี้จะทำงานอะไร</h1>
    <p class="muted">สร้างเอกสารใหม่ หรือเปิดเอกสารเดิม</p>
    <h2 class="sec">สร้างใหม่</h2>
    <div class="create">${CREATE.map((c) => `<button class="create-card" data-new="${c.k}">
      <span class="paper ${c.k}" aria-hidden="true">${c.k === 'forms' ? '<b>+</b>' : '<i></i><i></i><i></i><i></i>'}</span>
      <b>${esc(c.name)}</b><small>${esc(c.sub)}</small></button>`).join('')}</div>
    <h2 class="sec">ล่าสุด</h2>
    <div class="row wrap recent-bar">
      <div class="seg small" role="tablist" aria-label="กรองชนิด">${[['all', 'ทั้งหมด'], ['memo', 'บันทึก'], ['order', 'คำสั่ง'], ['claim', 'ชุดเบิก']].map(([k, t]) => `<button role="tab" data-rf="${k}" class="${(S.rf || 'all') === k ? 'on' : ''}" aria-selected="${(S.rf || 'all') === k}">${t}</button>`).join('')}</div>
      <input id="rq" type="search" class="grow" placeholder="ค้นจากชื่อเรื่อง" aria-label="ค้นเอกสาร" value="${esc(S.rq || '')}">
    </div>
    <div id="recent"><p class="muted small">กำลังโหลด…</p></div>
  </div>`;
  app.innerHTML = shell('home', main, assistPanel());
  bindTop();
  $$('[data-new]').forEach((b) => {
    b.onclick = () => {
      const k = b.dataset.new;
      if (k === 'forms') return goForms();
      if (k === 'claim') return openDoc(blankClaim(S.ctx, S.people), null);
      openDoc(blankDoc(k, S.ctx), null);
    };
  });
  bindAssist();
  $$('[data-rf]').forEach((b) => { b.onclick = () => { S.rf = b.dataset.rf; $$('[data-rf]').forEach((x) => { x.classList.toggle('on', x === b); x.setAttribute('aria-selected', x === b); }); drawRecent(); }; });
  $('#rq').oninput = (e) => { S.rq = e.target.value; drawRecent(); };
  loadRecent();
}

function bindAssist() {
  $$('[data-type]').forEach((b) => { b.onclick = () => { S.brief = $('#brief').value; S.type = b.dataset.type; if (S.selForm && S.selForm.type !== S.type) S.selForm = null; redrawAssist(); }; });
  $$('[data-quick]').forEach((b) => {
    b.onclick = () => { const q = QUICK[+b.dataset.quick]; S.type = q.t; S.selForm = null; S.brief = q.text; redrawAssist(); const t = $('#brief'); t.focus(); t.setSelectionRange(t.value.indexOf('...'), t.value.indexOf('...') + 3); };
  });
  $('#brief').oninput = (e) => { S.brief = e.target.value; };
  $('#brief').onkeydown = (e) => { if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) { e.preventDefault(); $('#draft').click(); } };
  $('#web').onchange = (e) => { S.web = e.target.checked; };
  $$('[data-x]').forEach((b) => { b.onclick = () => { S.brief = $('#brief').value; S[b.dataset.x === 'form' ? 'selForm' : 'attach'] = null; redrawAssist(); }; });
  $('#attach').onchange = guard(async (e) => {
    const f = e.target.files[0]; if (!f) return;
    try { S.attach = await prepareFile(f); } finally { e.target.value = ''; }
    if (S.view !== 'home' || !$('#brief')) return;
    S.brief = $('#brief').value; redrawAssist();
  });
  $('#draft').onclick = guard(async (e) => {
    const brief = $('#brief').value.trim();
    if (brief.length < 5 && !S.selForm && !S.attach) throw new Error('พิมพ์สิ่งที่ต้องการก่อน เช่น ขออนุญาตไปอบรม... วันที่...');
    const payload = {
      type: S.type, brief, web: S.web, school: S.ctx.school,
      to: S.type === 'memo' ? `ผู้อำนวยการ${S.ctx.school}` : '',
      authority: S.type === 'order' && !S.selForm?.authorityNote ? AUTHORITY : '',
      formText: [S.selForm ? formText(S.selForm) : '', S.attach?.text || ''].filter(Boolean).join('\n\n'),
      file: S.attach?.file || null,
    };
    const form = S.selForm; const type = S.type;
    const r = await aiOnce(() => busy(e.currentTarget, S.web ? 'กำลังค้นและร่าง' : 'AI กำลังร่าง', () => db.ai('draft', payload)));
    const doc = form ? docFromForm(form, S.ctx) : blankDoc(type, S.ctx);
    mergeAi(doc, r.doc);
    if (cleanText(S.brief) === cleanText(brief)) S.brief = '';
    if (S.selForm === form) S.selForm = null;
    S.attach = null;
    if (S.view !== 'home') { await db.saveDoc(null, doc); toast('ร่างเสร็จแล้ว เปิดดูได้ในเอกสารของฉัน'); return; }
    S.justDrafted = true;
    openDoc(doc, null);
  });
}
function redrawAssist() {
  const box = $('.assist'); if (!box) return;
  box.innerHTML = assistPanel(); bindAssist(); bindTop();
}

async function loadRecent() {
  try { S.history = await db.listDocs(S.me.id); } catch (e) { const b = $('#recent'); if (b) b.innerHTML = `<p class="muted small">${esc(e.message)}</p>`; return; }
  drawRecent();
}
const kindOf = (r) => (r.kind === 'claim' ? 'claim' : r.doc_type === 'order' ? 'order' : 'memo');
function drawRecent() {
  const box = $('#recent'); if (!box || !S.history) return;
  const q = (S.rq || '').trim(); const f = S.rf || 'all';
  const rows = S.history.filter((r) => (f === 'all' || kindOf(r) === f) && (!q || (r.subject || '').includes(q)));
  box.innerHTML = rows.length
    ? `<ul class="docs">${rows.slice(0, 8).map(docRow).join('')}</ul>${rows.length > 8 ? '<button class="btn ghost small" data-go="history">ดูทั้งหมด</button>' : ''}`
    : `<p class="muted small">${S.history.length ? 'ไม่พบเอกสารที่ค้น' : 'ยังไม่มีเอกสาร เริ่มจากการ์ดด้านบนหรือพิมพ์บอกผู้ช่วย AI'}</p>`;
  bindDocRows(box); bindTop();
}
const fmtTime = (iso) => new Date(iso).toLocaleString('th-TH', { dateStyle: 'medium', timeStyle: 'short' });
const docRow = (r) => `<li><button class="doc-open" data-id="${esc(r.id)}"><span class="tag ${kindOf(r)}">${TYPE_NAME[kindOf(r)] || ''}</span><b>${esc(r.subject || '(ยังไม่มีเรื่อง)')}</b><small>${fmtTime(r.updated_at)}</small></button></li>`;
function bindDocRows(root) {
  $$('[data-id]', root).forEach((b) => {
    b.onclick = guard(async () => { const row = await db.getDoc(b.dataset.id); if (!row) throw new Error('ไม่พบเอกสารนี้'); openDoc(row.data, row.id); });
  });
}

// ------------------------------------------------------------------ แม่แบบ (คลังแบบฟอร์ม)
function goForms() {
  S.view = 'forms';
  if (S.type !== 'memo' && S.type !== 'order') S.type = 'memo';
  const list = forms(S.ctx);
  const main = `<div class="page">
    <h1 class="hello">แม่แบบ</h1>
    <p class="muted">เปิดแบบฟอร์มแล้วแก้เอง หรือให้ AI กรอกจากใจความที่พิมพ์</p>
    <div class="row wrap">
      <div class="seg small" role="tablist" aria-label="ประเภทเอกสาร">${['memo', 'order'].map((t) => `<button role="tab" data-ft="${t}" class="${S.type === t ? 'on' : ''}" aria-selected="${S.type === t}">${TYPE_NAME[t]}</button>`).join('')}</div>
      <input id="fq" type="search" class="grow" placeholder="ค้นหาแบบฟอร์ม" aria-label="ค้นหาแบบฟอร์ม">
    </div>
    <ul class="forms" id="forms">
      ${list.filter((f) => f.type === S.type).map((f) => `
        <li data-name="${esc(f.name)}">
          <button class="form-open" data-open="${f.id}"><b>${esc(f.name)}</b><small>${esc(f.subject)}</small></button>
          <button class="btn small" data-ai="${f.id}">ให้ AI กรอก</button>
        </li>`).join('')}
    </ul>
  </div>`;
  app.innerHTML = shell('forms', main);
  bindTop();
  $$('[data-ft]').forEach((b) => { b.onclick = () => { S.type = b.dataset.ft; goForms(); }; });
  $('#fq').oninput = (e) => {
    const q = e.target.value.trim();
    $$('#forms li').forEach((li) => { li.hidden = q && !li.dataset.name.includes(q); });
  };
  $$('[data-open]').forEach((b) => { b.onclick = () => openDoc(docFromForm(list.find((f) => f.id === b.dataset.open), S.ctx), null); });
  $$('[data-ai]').forEach((b) => {
    b.onclick = () => { S.selForm = list.find((f) => f.id === b.dataset.ai); S.type = S.selForm.type; goHome(); $('#brief').focus(); };
  });
}

// ------------------------------------------------------------------ สรุปหนังสือรับ (หน้ากรอก)
function goSumInput() {
  S.view = 'suminput';
  const main = `<div class="page"><section class="card">
    <h1 class="hello">สรุปหนังสือที่ได้รับ</h1>
    <p class="muted small">แนบหนังสือ (PDF รูปถ่าย หรือไฟล์ Word) หรือวางข้อความ ระบบสรุปใจความ สิ่งที่ต้องทำ กำหนดส่ง และร่างบันทึกเสนอผู้อำนวยการให้</p>
    <div class="row wrap">
      <label class="btn small"><input type="file" id="sumfile" accept=".pdf,.docx,image/*" hidden>เลือกไฟล์หนังสือ</label>
      <span class="muted small" id="sumname">${esc(S.sumFile?.name || '')}</span>
    </div>
    <textarea id="sumtext" rows="5" placeholder="หรือวางข้อความหนังสือที่นี่" aria-label="ข้อความหนังสือ">${esc(S.sumText || '')}</textarea>
    <button class="btn primary" id="sum">สรุปหนังสือ</button>
  </section></div>`;
  app.innerHTML = shell('summary', main);
  bindTop();
  bindSummary();
}

function bindSummary() {
  $('#sumtext').oninput = (e) => { S.sumText = e.target.value; };
  $('#sumfile').onchange = guard(async (e) => {
    const f = e.target.files[0]; if (!f) return;
    try { S.sumFile = await prepareFile(f); } finally { e.target.value = ''; }
    const n = $('#sumname'); if (n) n.textContent = S.sumFile.name;
  });
  $('#sum').onclick = guard(async (e) => {
    const pasted = $('#sumtext').value.trim();
    const text = [pasted, S.sumFile?.text || ''].filter(Boolean).join('\n\n');
    if (!S.sumFile && text.length < 20) throw new Error('เลือกไฟล์หนังสือ หรือวางข้อความก่อน');
    const r = await aiOnce(() => busy(e.currentTarget, 'กำลังอ่านและสรุป', () => db.ai('summarize', { text, file: S.sumFile?.file || null, school: S.ctx.school })));
    S.summary = r; S.sumFile = null;
    if ((S.sumText || '').trim() === pasted) S.sumText = '';
    if (S.view === 'suminput') goSummary();
  });
}

// รวมผลจาก AI เข้ากับเอกสาร (คงส่วนหัว ผู้ลงนาม วันที่)
function mergeAi(doc, a) {
  if (!a || typeof a !== 'object') return doc;
  const subj = cleanText(a.subject).replace(/^เรื่อง\s*/, '');
  if (subj) doc.subject = subj;
  const p = strs(a.paras || []); if (p.length) doc.paras = p;
  const c = strs(a.closing || []); if (c.length) doc.closing = c;
  if (doc.type === 'memo' && cleanText(a.to) && !cleanText(doc.to)) doc.to = cleanText(a.to).replace(/^เรียน\s*/, '');
  if (doc.type === 'order' && Array.isArray(a.groups)) {
    doc.groups = a.groups.map((g) => ({
      title: cleanText(g.title).replace(/\s*ประกอบด้วย$/, ''),
      duties: strs(g.duties || []).map((x) => x.replace(/^มีหน้าที่\s*/, '')),
      members: (g.members || []).filter((m) => cleanText(m?.name)).map((m) => {
        const p0 = findPerson(m.name);
        return { name: p0 ? p0.name : cleanText(m.name), position: cleanText(m.position) || p0?.tablePosition || '', role: cleanText(m.role) || (isCommittee(g.title) ? 'กรรมการ' : '') };
      }),
    }));
  }
  return doc;
}

// ------------------------------------------------------------------ ประวัติ
async function goHistory() {
  S.view = 'history';
  app.innerHTML = shell('history', `<div class="page"><h1 class="hello">เอกสารของฉัน</h1><input id="hq" type="search" placeholder="ค้นหาจากเรื่อง" aria-label="ค้นหาจากเรื่อง"><div id="hl"><p class="muted small">กำลังโหลด…</p></div></div>`);
  bindTop();
  const rows = await db.listDocs(S.me.id).catch((e) => { toast(e.message); return []; });
  if (S.view !== 'history' || !$('#hl')) return;
  const draw = (q = '') => {
    const list = rows.filter((r) => !q || (r.subject || '').includes(q));
    $('#hl').innerHTML = list.length ? `<ul class="docs">${list.map((r) => docRow(r).replace('</li>', `<button class="btn ghost small danger" data-del="${esc(r.id)}" aria-label="ลบ">ลบ</button></li>`)).join('')}</ul>` : '<p class="muted small">ไม่พบเอกสาร</p>';
    bindDocRows($('#hl'));
    $$('[data-del]').forEach((b) => {
      b.onclick = guard(async () => {
        if (!confirm('ลบเอกสารนี้ออกจากประวัติ? ลบแล้วกู้คืนไม่ได้')) return;
        await db.deleteDoc(b.dataset.del); rows.splice(rows.findIndex((r) => r.id === b.dataset.del), 1); draw($('#hq').value.trim());
      });
    });
  };
  draw();
  $('#hq').oninput = (e) => draw(e.target.value.trim());
}

// ------------------------------------------------------------------ สรุปหนังสือรับ
function goSummary() {
  S.view = 'summary';
  const r = S.summary || {};
  const li = (a) => (a?.length ? `<ul>${a.map((x) => `<li>${esc(x)}</li>`).join('')}</ul>` : '<p class="muted small">-</p>');
  app.innerHTML = shell('summary', `<div class="page"><section class="card">
    <h1 class="hello">สรุปหนังสือที่ได้รับ</h1>
    <dl class="kv">
      <dt>จาก</dt><dd>${esc(r.from || '-')}</dd>
      <dt>ที่</dt><dd>${esc(r.doc_no || '-')}</dd>
      <dt>ลงวันที่</dt><dd>${esc(r.doc_date || '-')}</dd>
      <dt>เรื่อง</dt><dd>${esc(r.subject || '-')}</dd>
      ${r.deadline ? `<dt>กำหนด</dt><dd class="warn">${esc(r.deadline)}</dd>` : ''}
    </dl>
    <h3>ใจความสำคัญ</h3>${li(r.summary)}
    <h3>สิ่งที่โรงเรียนต้องทำ</h3>${r.actions?.length ? li(r.actions) : '<p class="muted small">แจ้งเพื่อทราบ</p>'}
    <p class="note">ตรวจเลขที่ วันที่ และกำหนดส่งกับหนังสือจริงอีกครั้ง</p>
    <div class="row"><button class="btn primary grow" id="tomemo">ร่างบันทึกเสนอผู้อำนวยการ</button><button class="btn" data-go="summary">สรุปฉบับอื่น</button></div>
  </section></div>`);
  bindTop();
  $('#tomemo').onclick = () => {
    const d = blankDoc('memo', S.ctx);
    d.subject = cleanText(r.memo_subject) || cleanText(r.subject);
    d.paras = strs(r.memo_paras || []); if (!d.paras.length) d.paras = [''];
    if (cleanText(r.memo_closing)) d.closing = [cleanText(r.memo_closing)];
    openDoc(d, null);
  };
}

// ------------------------------------------------------------------ ตัวแก้เอกสาร
function openDoc(doc, id) {
  S.doc = doc; S.docId = id; S.undo = []; S.saveState = id ? 'saved' : ''; S.tab = 'edit'; S.view = 'editor';
  S.drafted = !!S.justDrafted; S.justDrafted = false; S.sel = null; S.lastHole = null;
  if (!S.doc.signer) S.doc.signer = { name: '', position: [] };
  app.innerHTML = `${topbar(`<span class="save" id="save"></span>`)}
  <div class="tabs"><button data-tab="edit" class="on">แก้ไข</button><button data-tab="preview">ดูตัวอย่าง</button></div>
  <main class="editor" data-tab="edit">
    <section class="pane edit" id="edit"></section>
    <section class="pane preview">
      <div class="pv-head"><span class="muted small">ตัวอย่างจากไฟล์ Word จริง (การขึ้นหน้าใหม่ดูใน Word)</span></div>
      <div id="pv" class="pv"><p class="muted center">กำลังสร้างตัวอย่าง…</p></div>
    </section>
  </main>
  <footer class="actions-bar">
    <button class="status" id="status" type="button" hidden></button>
    <button class="btn" id="check">ตรวจเอกสาร</button>
    <button class="btn primary grow" id="dl">ดาวน์โหลด Word</button>
  </footer>
  <div id="sheet"></div>`;
  bindTop();
  const setTopH = () => document.documentElement.style.setProperty('--top-h', `${$('.top')?.offsetHeight || 52}px`);
  setTopH();
  $$('[data-tab]').forEach((b) => {
    b.onclick = () => {
      S.tab = b.dataset.tab; $('.editor').dataset.tab = S.tab;
      $$('[data-tab]').forEach((x) => x.classList.toggle('on', x === b));
      if (S.tab === 'preview') preview(true);
    };
  });
  $('#dl').onclick = guard(async (e) => busy(e.currentTarget, 'กำลังสร้างไฟล์', download));
  $('#check').onclick = () => openCheck();
  $('#status').onclick = () => jumpHole(1);
  window.onresize = () => { setTopH(); fitPreview(); };
  drawEditor(); showSave(); applyLayout(); preview(true);
  // ร่างจาก AI/แบบฟอร์ม/สรุปหนังสือ ที่ยังไม่เคยบันทึก: บันทึกทันที ไม่ต้องรอให้แก้ก่อน (กันงานหายเมื่อออกจากหน้า)
  if (!id && hasContent(doc)) { S.saveState = 'dirty'; showSave(); clearTimeout(saveTimer); saveTimer = setTimeout(saveNow, 800); }
}

const hasContent = (d) => !!d && (d.type === 'claim'
  ? !!((d.trips || []).length || (d.claims || []).length || cleanText(d.project) || cleanText(d.eventName))
  : (!!cleanText(d.subject) || (d.paras || []).some((p) => cleanText(p) && p !== PAGE_BREAK)));
const docSubject = (d) => (d.type === 'claim' ? claimTitle(d) : d.subject);
async function leaveEditor(next) {
  if (S.view === 'editor') {
    if (S.saveState === 'error') S.saveState = 'dirty';
    await saveNow();
    if (S.saveState !== 'saved' && S.saveState !== '' && hasContent(S.doc)
      && !confirm('ยังบันทึกเอกสารไม่สำเร็จ ถ้าออกตอนนี้ ข้อความที่แก้ล่าสุดอาจหายไป ออกจากหน้านี้หรือไม่?')) return;
  }
  next();
}

const ta = (path, val, rows = 3, ph = '') => `<textarea data-p="${path}" rows="${rows}" placeholder="${esc(ph)}">${esc(val)}</textarea>`;
const inp = (path, val, ph = '', extra = '') => `<input data-p="${path}" value="${esc(val)}" placeholder="${esc(ph)}" ${extra}>`;
const tools = (kind, i, n) => `<span class="tools">
  <button data-mv="${kind}:${i}:-1" ${i === 0 ? 'disabled' : ''} aria-label="ย้ายขึ้น">↑</button>
  <button data-mv="${kind}:${i}:1" ${i === n - 1 ? 'disabled' : ''} aria-label="ย้ายลง">↓</button>
  <button data-rm="${kind}:${i}" aria-label="ลบ">✕</button></span>`;

function paraList(kind, arr, ph) {
  return `${arr.map((p, i) => (p === PAGE_BREAK
    ? `<div class="para pb"><span class="pb-line">ขึ้นหน้าใหม่</span>${tools(kind, i, arr.length)}</div>`
    : `<div class="para${isTable(p) ? ' tbl' : ''}">${ta(`${kind}.${i}`, p, isTable(p) ? Math.max(3, p.split('\n').length + 1) : 3, ph)}${tools(kind, i, arr.length)}</div>`)).join('')}
    <button class="btn ghost small" data-add="${kind}">+ เพิ่มย่อหน้า</button>`;
}

// ตัวแก้ชุดขออนุมัติใช้เงิน + เบิกค่าเดินทาง (claim-ui.js) · ไม่มีกล่อง AI แก้/ตรวจภาษา
function drawEditor() {
  if (S.doc.type === 'claim') {
    drawClaimEditor($('#edit'), { doc: () => S.doc, people: S.people, norm, findPerson, changed, pushUndo, guard, confirm: (m) => confirm(m) });
    return;
  }
  const d = S.doc;
  const isOrder = d.type === 'order';
  const signers = S.people.map((p, i) => `<option value="${i}" ${norm(p.name) === norm(d.signer?.name) ? 'selected' : ''}>${esc(p.name)}</option>`).join('');
  const datalist = `<datalist id="people">${S.people.map((p) => `<option value="${esc(p.name)}">`).join('')}</datalist>`;
  const dateRow = `<div class="grid2">
      <label class="field"><span>${isOrder ? 'วันที่สั่ง' : 'วันที่'}</span><input type="date" data-p="date" value="${esc(d.date)}"></label>
      <label class="field"><span>รูปแบบวันที่</span><select data-p="dateMode">
        <option value="full" ${d.dateMode !== 'month' ? 'selected' : ''}>ระบุวันที่เต็ม</option>
        <option value="month" ${d.dateMode === 'month' ? 'selected' : ''}>เว้นช่องวันที่ไว้เขียนเอง</option></select></label></div>`;
  $('#edit').innerHTML = `
    ${ribbonHtml(d)}
    <div class="card ai-box">
      <div class="doc-card"><span class="dc-ic" aria-hidden="true">▤</span><span><small>กำลังเปิดอยู่ · ${esc(TYPE_NAME[d.type])}</small><b id="dctitle">${esc(cleanText(d.subject) || '(ยังไม่มีเรื่อง)')}</b></span></div>
      <p class="hole-line" id="holeline"></p>
      <div class="row wrap hole-acts"><button class="btn primary" id="fill">เติมช่องที่ขาด</button><button class="btn" data-hole="1">ไปช่องถัดไป</button></div>
      <label class="field"><span>บอก AI ให้แก้</span>
        <div class="row"><input id="rev" placeholder="เช่น เปลี่ยนเป็นวันที่ 25 ธันวาคม เพิ่มเหตุผลเรื่องงบประมาณ"><button class="btn primary" id="revgo">แก้</button></div></label>
      <div class="chips">
        <button class="chip-btn" data-q="ปรับภาษาให้เป็นทางการและสุภาพยิ่งขึ้นตามแบบหนังสือราชการ">ทางการขึ้น</button>
        <button class="chip-btn" data-q="ปรับให้กระชับขึ้น ตัดคำซ้ำ คงใจความสำคัญครบ">กระชับขึ้น</button>
        <button class="chip-btn" data-q="ขยายความเหตุผลและความจำเป็นให้ชัดเจนขึ้น โดยไม่เพิ่มข้อเท็จจริงใหม่">ขยายเหตุผล</button>
        ${S.undo.length ? '<button class="chip-btn undo" id="undo">↶ ย้อนกลับ</button>' : ''}
      </div>
    </div>

    <div class="card"><h3>ส่วนหัว</h3>
      ${isOrder
    ? `<label class="field"><span>คำสั่ง (ชื่อหน่วยงาน)</span>${inp('org', d.org)}</label>
         <label class="field"><span>ที่ (เว้นว่างได้ ระบบใส่ "   /ปี พ.ศ." ไว้ให้เติมเลข)</span>${inp('no', d.no, 'เช่น 123/2569')}</label>`
    : `<label class="field"><span>ส่วนราชการ</span>${inp('dept', d.dept)}</label>
         <label class="field"><span>ที่</span>${inp('no', d.no, 'เว้นว่างได้ (จะเป็นเส้นประให้เขียนเอง)')}</label>`}
      ${dateRow}
      <label class="field"><span>เรื่อง</span>${ta('subject', d.subject, 2, 'ไม่ต้องพิมพ์คำว่า เรื่อง')}</label>
      ${isOrder ? '' : `<label class="field"><span>เรียน</span>${inp('to', d.to)}</label>`}
    </div>

    <div class="card"><h3>เนื้อหา</h3>
      <p class="muted small">แต่ละกล่องคือ 1 ย่อหน้า ระบบเว้นย่อหน้า 2.5 ซม. และจัดกระจายแบบไทยให้เอง${isOrder ? ' · ย่อหน้า "อาศัยอำนาจตาม..." ตรวจให้ถูกต้องก่อนลงนามทุกครั้ง' : ''}</p>
      ${paraList('paras', d.paras || [], 'พิมพ์ย่อหน้า')}
    </div>

    ${isOrder ? `<div class="card"><h3>คณะกรรมการ / ผู้ได้รับมอบหมาย</h3>
      ${(d.groups || []).map((g, gi) => `<div class="group">
        <div class="row between"><b>${gi + 1}.</b>${inp(`groups.${gi}.title`, g.title, 'ชื่อคณะ เช่น คณะกรรมการอำนวยการ', 'class="grow"')}${tools('groups', gi, d.groups.length)}</div>
        <div class="members">
          ${(g.members || []).map((m, mi) => `<div class="member">
            <span class="num">${gi + 1}.${mi + 1}</span>
            ${inp(`groups.${gi}.members.${mi}.name`, m.name, 'ชื่อ-สกุล', `list="people" class="m-name" aria-label="ชื่อ-สกุล ลำดับ ${gi + 1}.${mi + 1}"`)}
            ${inp(`groups.${gi}.members.${mi}.position`, m.position, 'ตำแหน่ง', `class="m-pos" aria-label="ตำแหน่ง ลำดับ ${gi + 1}.${mi + 1}"`)}
            <select data-p="groups.${gi}.members.${mi}.role" class="m-role" aria-label="หน้าที่ ลำดับ ${gi + 1}.${mi + 1}"><option value="" ${m.role ? '' : 'selected'}>— ไม่ระบุ —</option>${[...new Set([...ROLES, m.role].filter(Boolean))].map((r) => `<option ${r === m.role ? 'selected' : ''}>${esc(r)}</option>`).join('')}</select>
            <span class="tools"><button data-mv="m:${gi}.${mi}:-1" ${mi === 0 ? 'disabled' : ''} aria-label="ย้ายขึ้น">↑</button><button data-mv="m:${gi}.${mi}:1" ${mi === g.members.length - 1 ? 'disabled' : ''} aria-label="ย้ายลง">↓</button><button data-rm="m:${gi}.${mi}" aria-label="ลบ">✕</button></span>
          </div>`).join('')}
          <button class="btn ghost small" data-addm="${gi}">+ เพิ่มรายชื่อ</button>
        </div>
        <label class="field"><span>หน้าที่ (ขึ้นบรรทัดใหม่ = ย่อหน้าใหม่ · ระบบเติม "มีหน้าที่" ให้)</span>${ta(`groups.${gi}.duties`, (g.duties || []).join('\n'), 2)}</label>
      </div>`).join('')}
      <button class="btn ghost small" data-addg="1">+ เพิ่มคณะ</button>
      ${datalist}
    </div>` : ''}

    <div class="card"><h3>ย่อหน้าท้าย</h3>${paraList('closing', d.closing || [], isOrder ? 'เช่น ทั้งนี้ ตั้งแต่บัดนี้เป็นต้นไป' : 'เช่น จึงเรียนมาเพื่อโปรดพิจารณา')}</div>

    <div class="card"><h3>ผู้ลงนาม</h3>
      <label class="field"><span>เลือกจากรายชื่อ</span><select id="signer"><option value="">— พิมพ์เอง —</option>${signers}</select></label>
      <label class="field"><span>ชื่อ (ไม่ต้องใส่วงเล็บ)</span>${inp('signer.name', d.signer?.name)}</label>
      <label class="field"><span>ตำแหน่ง (พิมพ์ได้หลายบรรทัด)</span>${ta('signer.position', (d.signer?.position || []).join('\n'), 2)}</label>
    </div>`;
  bindEditor();
  updateHoles();
}

function setPath(doc, path, v) {
  const k = path.split('.');
  if (path === 'signer.position') { doc.signer.position = lines(v); return; }
  if (/^groups\.\d+\.duties$/.test(path)) { doc.groups[+k[1]].duties = lines(v); return; }
  let o = doc;
  for (let i = 0; i < k.length - 1; i++) o = o[/^\d+$/.test(k[i]) ? +k[i] : k[i]];
  const last = k[k.length - 1];
  o[/^\d+$/.test(last) ? +last : last] = v;
}

function bindEditor() {
  const root = $('#edit');
  $$('[data-p]', root).forEach((el) => {
    const ev = el.tagName === 'SELECT' || el.type === 'checkbox' || el.type === 'date' ? 'change' : 'input';
    el.addEventListener(ev, () => {
      setPath(S.doc, el.dataset.p, el.type === 'checkbox' ? el.checked : el.value);
      changed();
    });
  });
  // เลือกชื่อจากรายชื่อ → เติมตำแหน่งให้
  $$('.m-name', root).forEach((el) => {
    el.addEventListener('change', () => {
      const p = findPerson(el.value); if (!p) return;
      const pos = el.parentElement.querySelector('.m-pos');
      if (!pos.value.trim()) { pos.value = p.tablePosition; setPath(S.doc, pos.dataset.p, p.tablePosition); }
      el.value = p.name; setPath(S.doc, el.dataset.p, p.name); changed();
    });
  });
  $('#signer').onchange = (e) => {
    if (e.target.value === '') return;
    const p = S.people[+e.target.value]; if (!p) return;
    S.doc.signer = { name: p.name, position: [p.signPosition] }; drawEditor(); changed();
  };
  $$('[data-add]', root).forEach((b) => { b.onclick = () => { S.doc[b.dataset.add].push(''); drawEditor(); focusLast(`[data-p^="${b.dataset.add}."]`); changed(); }; });
  $$('[data-addg]', root).forEach((b) => { b.onclick = () => { S.doc.groups.push({ title: '', members: [], duties: [] }); drawEditor(); changed(); }; });
  $$('[data-addm]', root).forEach((b) => {
    b.onclick = () => { const g = S.doc.groups[+b.dataset.addm]; g.members.push({ name: '', position: '', role: isCommittee(g.title) ? 'กรรมการ' : '' }); drawEditor(); focusLast(`[data-p^="groups.${b.dataset.addm}.members."][data-p$=".name"]`); changed(); };
  });
  $$('[data-mv]', root).forEach((b) => {
    b.onclick = () => {
      const [kind, at, dir] = b.dataset.mv.split(':');
      const { arr, i } = target(kind, at); const j = i + Number(dir);
      if (j < 0 || j >= arr.length) return;
      [arr[i], arr[j]] = [arr[j], arr[i]]; S.sel = null; drawEditor(); changed();
    };
  });
  $$('[data-rm]', root).forEach((b) => {
    b.onclick = () => {
      const [kind, at] = b.dataset.rm.split(':');
      const { arr, i } = target(kind, at);
      const val = arr[i];
      const empty = typeof val === 'string' ? !val.trim() : kind === 'm' ? !cleanText(val?.name) : false;
      if (!empty && !confirm(kind === 'groups' ? 'ลบคณะนี้ทั้งชุด?' : 'ลบรายการนี้?')) return;
      pushUndo(); arr.splice(i, 1); S.sel = null;
      if ((kind === 'paras') && !arr.length) arr.push('');
      drawEditor(); changed();
    };
  });
  $$('[data-hole]', root).forEach((b) => { b.onclick = () => jumpHole(+b.dataset.hole); });
  $('#fill').onclick = () => openFill();
  bindRibbon(root);
  $('#revgo').onclick = guard(async (e) => revise($('#rev').value.trim(), e.currentTarget));
  $('#rev').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); $('#revgo').click(); } };
  $$('[data-q]', root).forEach((b) => { b.onclick = guard(async () => revise(b.dataset.q, b)); });
  const u = $('#undo'); if (u) u.onclick = doUndo;
}
function target(kind, at) {
  if (kind === 'm') { const [g, m] = at.split('.').map(Number); return { arr: S.doc.groups[g].members, i: m }; }
  return { arr: S.doc[kind], i: Number(at) };
}
function focusLast(sel) { const els = $$(sel, $('#edit')); els[els.length - 1]?.focus(); }
// คืนค่าในออบเจกต์เดิม เพื่อให้การบันทึกที่กำลังทำอยู่ผูกกับเอกสารเดิม (กันเกิดเอกสารซ้ำ)
function doUndo() {
  const prev = S.undo.pop(); if (!prev) { toast('ยังไม่มีอะไรให้ย้อนกลับ'); return; }
  for (const k of Object.keys(S.doc)) Reflect.deleteProperty(S.doc, k);
  Object.assign(S.doc, prev); S.sel = null; drawEditor(); changed(); toast('ย้อนกลับแล้ว');
}
// แสดงปุ่มย้อนกลับในกล่อง AI โดยไม่ต้องวาดหน้าใหม่ (หลังแก้ผ่านริบบอน)
function showUndoChip() {
  const chips = $('.ai-box .chips'); if (!chips || $('#undo')) return;
  const b = document.createElement('button'); b.className = 'chip-btn undo'; b.id = 'undo'; b.type = 'button'; b.textContent = '↶ ย้อนกลับ';
  b.onclick = doUndo; chips.appendChild(b);
}
function pushUndo() { S.undo.push(JSON.parse(JSON.stringify(S.doc))); if (S.undo.length > 20) S.undo.shift(); }

// ------------------------------------------------------------------ ริบบอน 5 แท็บ (บันทึกข้อความ/คำสั่ง)
const RTABS = [['gov', 'หนังสือราชการ'], ['home', 'หน้าแรก'], ['insert', 'แทรก'], ['layout', 'เค้าโครง'], ['view', 'มุมมอง']];
const SYMBOLS = ['☐', '☑', '✓', '•', '๏', '–', '“', '”', '°', '×', '÷', '±', '฿', 'ฯ', 'ๆ', '※'];
const RICH_PATH = /^(paras|closing)\.\d+$/;
function ribbonHtml(d) {
  const t = S.rtab || 'gov';
  const m = marginsOf(d);
  const g = (label, inner) => `<span class="rb-group">${inner}<small>${label}</small></span>`;
  const b = (attrs, label, title = '') => `<button class="rb" type="button" ${attrs} ${title ? `title="${esc(title)}"` : ''}>${label}</button>`;
  const panel = (k, inner) => `<div class="rb-panel" data-panel="${k}" ${t === k ? '' : 'hidden'}>${inner}</div>`;
  const zoomLabel = S.zoom ? `${Math.round(S.zoom * 100)}%` : 'พอดี';
  return `<div class="ribbon" role="toolbar" aria-label="ริบบอนเครื่องมือ">
    <div class="rb-tabs" role="tablist">${RTABS.map(([k, n]) => `<button role="tab" type="button" data-rtab="${k}" aria-selected="${t === k}" class="${t === k ? 'on' : ''}">${n}</button>`).join('')}</div>
    ${panel('gov', g('ช่องรอกรอก', b('data-hole="-1"', '‹ ก่อนหน้า', 'ไปช่องรอกรอกก่อนหน้า') + b('data-hole="1"', 'ถัดไป ›', 'ไปช่องรอกรอกถัดไป'))
      + g('ตัวเลข', b(`id="thdig" aria-pressed="${d.thaiDigits !== false}"`, '๑๒๓ เลขไทย', 'ใช้เลขไทยทั้งฉบับ'))
      + g('ตรวจ', b('id="rbcheck"', 'ตรวจ', 'ตรวจรูปแบบตามระเบียบ') + b('id="fixall"', 'แก้ทั้งหมด', 'แก้จุดที่ระบบแก้ให้ได้ทั้งหมด')))}
    ${panel('home', g('รูปแบบตัวอักษร', b('data-fmt="**"', '<b>B</b> ตัวหนา', 'ตัวหนา: เลือกข้อความแล้วกด') + b('data-fmt="__"', '<u>U</u> ขีดเส้นใต้', 'ขีดเส้นใต้: เลือกข้อความแล้วกด') + b('id="clearfmt"', 'ล้างรูปแบบ', 'เอาตัวหนา/ขีดเส้นใต้ออก'))
      + g('แก้ไข', b('id="rbundo"', '↶ ย้อนกลับ', 'ย้อนการแก้ล่าสุด'))
      + '<span class="rb-hint">ใช้ได้ในเนื้อหาและย่อหน้าท้าย · ในช่องจะเห็นเป็น **หนา** และ __ขีดเส้นใต้__</span>')}
    ${panel('insert', g('ย่อหน้า', b('id="instable"', '▦ ตาราง', 'แทรกตารางต่อจากย่อหน้าที่เลือก') + b('id="inspb"', '⤓ ขึ้นหน้าใหม่', 'บังคับขึ้นหน้าใหม่ต่อจากย่อหน้าที่เลือก'))
      + g('ข้อความ', `<select id="inssym" class="rb-sel" aria-label="แทรกสัญลักษณ์"><option value="">Ω สัญลักษณ์</option>${SYMBOLS.map((x) => `<option>${x}</option>`).join('')}</select>`
        + b('id="insdate"', 'วันที่วันนี้', 'แทรกวันที่วันนี้ตรงเคอร์เซอร์') + b('id="inshole"', '… ช่องกรอก', 'แทรกจุด ... ไว้เติมภายหลัง')))}
    ${panel('layout', g('ขอบกระดาษ (ซม.)', ['top', 'bottom', 'left', 'right'].map((k) => `<label class="rb-num"><span>${{ top: 'บน', bottom: 'ล่าง', left: 'ซ้าย', right: 'ขวา' }[k]}</span><input type="number" inputmode="decimal" step="0.5" min="0.5" max="6" data-mg="${k}" value="${m[k]}"></label>`).join('')
        + b('id="mgreset"', 'ตามระเบียบ', `คืนค่าขอบตามแม่แบบ: บน ${MARGIN_DEFAULT.top} ล่าง ${MARGIN_DEFAULT.bottom} ซ้าย ${MARGIN_DEFAULT.left} ขวา ${MARGIN_DEFAULT.right}`))
      + '<span class="rb-hint">กระดาษ A4 แนวตั้งตามระเบียบงานสารบรรณ</span>')}
    ${panel('view', g('หน้าจอ', [['both', 'แก้ + ตัวอย่าง'], ['edit', 'แก้อย่างเดียว'], ['read', 'อ่านอย่างเดียว']].map(([k, n]) => b(`data-lay="${k}" aria-pressed="${(S.layout || 'both') === k}"`, n)).join(''))
      + g('ซูมตัวอย่าง', b('data-zoom="-1"', '−', 'ย่อ') + `<span class="rb-zoom" id="zlabel">${zoomLabel}</span>` + b('data-zoom="1"', '+', 'ขยาย') + b('data-zoom="0"', 'พอดีจอ')))}
  </div>`;
}

// จำช่องและตำแหน่งเคอร์เซอร์ล่าสุด เพราะกดปุ่มริบบอนแล้วโฟกัสหลุดจากช่อง
function trackSel(root) {
  $$('[data-p]', root).forEach((el) => {
    if (!(el.tagName === 'TEXTAREA' || (el.tagName === 'INPUT' && !['date', 'checkbox', 'number'].includes(el.type)))) return;
    const save = () => { S.sel = { p: el.dataset.p, a: el.selectionStart ?? el.value.length, b: el.selectionEnd ?? el.value.length }; };
    ['focus', 'select', 'keyup', 'mouseup', 'input', 'touchend'].forEach((ev) => el.addEventListener(ev, save));
  });
}
// iPhone: ลากจุดจับเลือกข้อความไม่ส่ง select/keyup เสมอ จึงฟัง selectionchange ของทั้งหน้า
document.addEventListener('selectionchange', () => {
  const el = document.activeElement;
  if (S.view === 'editor' && el?.dataset?.p && el.closest?.('#edit') && typeof el.selectionStart === 'number') S.sel = { p: el.dataset.p, a: el.selectionStart, b: el.selectionEnd };
});
function selField() {
  const el = S.sel && $(`#edit [data-p="${S.sel.p}"]`);
  if (!el) { toast('แตะในช่องข้อความที่ต้องการก่อน'); return null; }
  return el;
}
// แก้ข้อความในช่องที่เลือก fn(value, a, b) → [ค่าใหม่, เลือกตั้งแต่, ถึง]
function editSel(fn) {
  const el = selField(); if (!el) return;
  const v = el.value; const a = Math.min(S.sel.a, v.length); const b = Math.min(S.sel.b, v.length);
  const [nv, na, nb] = fn(v, a, b);
  if (nv === v) return;
  pushUndo(); showUndoChip();
  el.value = nv; el.dispatchEvent(new Event('input', { bubbles: true }));
  el.focus(); try { el.setSelectionRange(na, nb); } catch { /* ช่องนี้เลือกข้อความไม่ได้ */ }
  S.sel = { p: el.dataset.p, a: na, b: nb };
}
const insertText = (txt) => editSel((v, a, b) => [v.slice(0, a) + txt + v.slice(b), a + txt.length, a + txt.length]);
function toggleFmt(mk) {
  if (S.sel && !RICH_PATH.test(S.sel.p)) { toast('ตัวหนา/ขีดเส้นใต้ ใช้ได้ในเนื้อหาและย่อหน้าท้ายเท่านั้น'); return; }
  const el = selField(); if (!el) return;
  const raw = el.value.slice(Math.min(S.sel.a, el.value.length), Math.min(S.sel.b, el.value.length));
  if (raw.includes('\n')) { toast('เลือกข้อความภายในบรรทัดเดียว'); return; }
  editSel((v, a, b) => {
    const L = mk.length;
    if (v.slice(a - L, a) === mk && v.slice(b, b + L) === mk) return [v.slice(0, a - L) + v.slice(a, b) + v.slice(b + L), a - L, b - L];   // เอาออก
    const inner = v.slice(a, b);
    if (inner.length > 2 * L && inner.startsWith(mk) && inner.endsWith(mk)) return [v.slice(0, a) + inner.slice(L, -L) + v.slice(b), a, b - 2 * L];   // เลือกรวมเครื่องหมาย: เอาออก
    if (!inner.trim()) b = a;             // เลือกแต่ช่องว่าง: ถือว่าวางเคอร์เซอร์
    if (a === b) { const w = 'ข้อความ'; return [v.slice(0, a) + mk + w + mk + v.slice(a), a + L, a + L + w.length]; }
    const sel = v.slice(a, b).replace(/^\s+|\s+$/g, ''); const pre = v.slice(a, b).match(/^\s*/)[0];
    const s0 = a + pre.length;
    return [v.slice(0, s0) + mk + sel + mk + v.slice(s0 + sel.length), s0 + L, s0 + L + sel.length];
  });
}
// เพิ่มย่อหน้าใหม่ต่อจากย่อหน้าที่เลือก (ถ้าไม่ได้เลือก ต่อท้ายเนื้อหา)
function insertPara(text, focus = true) {
  const m = /^(paras|closing)\.(\d+)$/.exec(S.sel?.p || '');
  const kind = m ? m[1] : 'paras'; const arr = S.doc[kind];
  const at = m ? +m[2] + 1 : arr.length;
  pushUndo(); arr.splice(at, 0, text); drawEditor(); changed();
  const el = $(`#edit [data-p="${kind}.${at}"]`);
  if (focus && el) { el.focus(); const i = el.value.indexOf('...'); if (i >= 0) el.setSelectionRange(i, i + 3); }
  else $(`#edit [data-p="${kind}.${Math.max(0, at - 1)}"]`)?.scrollIntoView({ block: 'center' });
}
function tableSheet() {
  $('#sheet').innerHTML = `<div class="sheet-bg" id="sbg"></div><div class="sheet" role="dialog" aria-modal="true" aria-label="แทรกตาราง" tabindex="-1">
    <div class="row between"><h3>แทรกตาราง</h3><button class="btn ghost small" id="sclose">ปิด</button></div>
    <div class="grid2"><label class="field"><span>จำนวนแถว (รวมหัวตาราง)</span><input type="number" id="trows" min="1" max="30" value="3" inputmode="numeric"></label>
      <label class="field"><span>จำนวนคอลัมน์</span><input type="number" id="tcols" min="1" max="8" value="3" inputmode="numeric"></label></div>
    <p class="muted small">ในช่องเนื้อหา แต่ละบรรทัดคือ 1 แถว คั่นช่องด้วยเครื่องหมาย | · ใช้ **หัวตาราง** ให้เป็นตัวหนาได้</p>
    <div class="row"><button class="btn primary grow" id="tgo">แทรกตาราง</button></div></div>`;
  const close = () => { $('#sheet').innerHTML = ''; };
  $('#sclose').onclick = close; $('#sbg').onclick = close;
  $('#tgo').onclick = () => {
    const r = Math.min(30, Math.max(1, Math.round(+$('#trows').value || 3))); const c = Math.min(8, Math.max(1, Math.round(+$('#tcols').value || 3)));
    const head = `| ${[...Array(c)].map((_, k) => `**หัวข้อ ${k + 1}**`).join(' | ')} |`;
    const body = [...Array(r - 1)].map(() => `| ${[...Array(c)].map(() => '...').join(' | ')} |`);
    close(); insertPara([head, ...body].join('\n'));
  };
}
function applyLayout() {
  const ed = $('.editor'); if (ed) ed.dataset.layout = S.doc?.type === 'claim' ? 'both' : (S.layout || 'both');
  fitPreview();
}
function bindRibbon(root) {
  $$('.ribbon button, .ribbon select', root).forEach((el) => { if (el.tagName === 'BUTTON') el.addEventListener('mousedown', (e) => e.preventDefault()); });
  $$('[data-rtab]', root).forEach((b) => {
    b.onclick = () => {
      S.rtab = b.dataset.rtab;
      $$('[data-rtab]', root).forEach((x) => { x.classList.toggle('on', x === b); x.setAttribute('aria-selected', x === b); });
      $$('[data-panel]', root).forEach((p) => { p.hidden = p.dataset.panel !== S.rtab; });
    };
  });
  $('#thdig').onclick = (e) => { S.doc.thaiDigits = S.doc.thaiDigits === false; e.currentTarget.setAttribute('aria-pressed', S.doc.thaiDigits); changed(); toast(S.doc.thaiDigits ? 'ใช้เลขไทยทั้งฉบับ' : 'ใช้เลขอารบิก'); };
  $('#rbcheck').onclick = () => openCheck();
  $('#fixall').onclick = () => fixAll();
  $$('[data-fmt]', root).forEach((b) => { b.onclick = () => toggleFmt(b.dataset.fmt); });
  $('#clearfmt').onclick = () => editSel((v, a, b) => {
    const strip = (x) => x.replace(/(?<!\*)\*\*(?!\*)([^*\n]+?)\*\*(?!\*)/g, '$1').replace(/(?<!_)__(?!_)([^_\n]+?)__(?!_)/g, '$1');
    if (a === b) { const nv = strip(v); return [nv, nv.length, nv.length]; }
    // เลือกข้อความ: เอาเครื่องหมายของช่วงที่ทับกับส่วนที่เลือกออก (รวมกรณีเลือกเฉพาะคำข้างในเครื่องหมาย)
    const RX = /(?<!\*)\*\*(?!\*)([^*\n]+?)\*\*(?!\*)|(?<!_)__(?!_)([^_\n]+?)__(?!_)/g;
    const cuts = [];
    for (const m of v.matchAll(RX)) { const s = m.index; const e = s + m[0].length; if (s < b && e > a) cuts.push([s, e]); }
    if (!cuts.length) return [v, a, b];
    const at = (p) => cuts.reduce((n, [s, e]) => n - (p <= s ? 0 : p <= s + 2 ? p - s : p <= e - 2 ? 2 : p <= e ? 2 + p - (e - 2) : 4), p);
    let nv = ''; let last = 0;
    for (const [s, e] of cuts) { nv += v.slice(last, s) + v.slice(s + 2, e - 2); last = e; }
    nv += v.slice(last);
    return [nv, at(a), at(b)];
  });
  $('#rbundo').onclick = doUndo;
  $('#instable').onclick = () => tableSheet();
  $('#inspb').onclick = () => insertPara(PAGE_BREAK, false);
  $('#inssym').onchange = (e) => { const v = e.target.value; e.target.value = ''; if (v) insertText(v); };
  $('#insdate').onclick = () => insertText(memoDate(todayISO(), 'full'));
  $('#inshole').onclick = () => insertText('...');
  $$('[data-mg]', root).forEach((el) => {
    el.onchange = () => {
      const v = Number(el.value);
      if (!Number.isFinite(v) || v < 0.5 || v > 6) { toast('ระยะขอบต้องอยู่ระหว่าง 0.5–6 ซม.'); el.value = marginsOf(S.doc)[el.dataset.mg]; return; }
      const m = { ...marginsOf(S.doc), [el.dataset.mg]: v };
      if (m.left + m.right > MARGIN_LR_MAX) { toast(`ขอบซ้าย+ขวา รวมกันได้ไม่เกิน ${MARGIN_LR_MAX} ซม.`); el.value = marginsOf(S.doc)[el.dataset.mg]; return; }
      if (Object.keys(MARGIN_DEFAULT).every((k) => m[k] === MARGIN_DEFAULT[k])) delete S.doc.margins; else S.doc.margins = m;
      changed();
    };
  });
  $('#mgreset').onclick = () => {
    delete S.doc.margins;
    $$('[data-mg]', root).forEach((el) => { el.value = MARGIN_DEFAULT[el.dataset.mg]; });
    changed(); toast('ใช้ขอบกระดาษตามระเบียบแล้ว');
  };
  $$('[data-lay]', root).forEach((b) => {
    b.onclick = () => { S.layout = b.dataset.lay; $$('[data-lay]', root).forEach((x) => x.setAttribute('aria-pressed', x === b)); applyLayout(); if (S.layout !== 'edit') preview(true); };
  });
  $$('[data-zoom]', root).forEach((b) => {
    b.onclick = () => {
      const k = +b.dataset.zoom;
      if (!k) S.zoom = null;
      else { const cur = S.zoom || Number($('#pv .docx-wrapper')?.style.zoom) || 1; S.zoom = Math.min(2, Math.max(0.3, Math.round((cur + k * 0.1) * 10) / 10)); }
      const zl = $('#zlabel'); if (zl) zl.textContent = S.zoom ? `${Math.round(S.zoom * 100)}%` : 'พอดี';
      fitPreview();
    };
  });
  trackSel(root);
}

// โหมด "ให้ AI เติมช่องที่ขาด": คงรายชื่อเดิมในคณะไว้ (AI เติมเฉพาะชื่อที่ยังว่าง ชื่อคณะ และหน้าที่)
function fillFromAi(doc, keepGroups) {
  if (!keepGroups || doc.type !== 'order') return;
  doc.groups = keepGroups.map((g, i) => {
    const ng = doc.groups?.[i];
    if (!ng) return g;
    return { ...g, title: cleanText(ng.title) || g.title, duties: ng.duties?.length ? ng.duties : g.duties,
      members: g.members.map((m, j) => (cleanText(m.name) || !ng.members?.[j] ? m : { ...m, name: ng.members[j].name, position: m.position || ng.members[j].position })) };
  });
}

// ------------------------------------------------------------------ ช่องรอกรอก
function updateHoles() {
  const d = S.doc; if (!d || S.view !== 'editor') return;
  const st = $('#status');
  if (d.type === 'claim') { if (st) st.hidden = true; return; }
  const n = findHoles(d).length;
  if (st) { st.hidden = false; st.textContent = n ? `ตัวตรวจสารบรรณ · ${n} ช่องรอกรอก` : 'ตัวตรวจสารบรรณ · ครบทุกช่อง'; st.classList.toggle('done', !n); st.title = n ? 'แตะเพื่อไปช่องถัดไป' : ''; }
  const hl = $('#holeline');
  if (hl) { hl.textContent = n ? `${S.drafted ? 'ร่างเสร็จ · ' : ''}ยังขาด ${n} ช่อง` : `${S.drafted ? 'ร่างเสร็จ · ' : ''}กรอกครบทุกช่องแล้ว`; hl.classList.toggle('done', !n); }
  const fb = $('#fill'); if (fb) fb.disabled = !n;
  const t = $('#dctitle'); if (t) t.textContent = cleanText(d.subject) || '(ยังไม่มีเรื่อง)';
}

// ช่องในหน้าจอที่ต้องเติม: มี "..." หรือเป็นช่องจำเป็นที่ยังว่าง
const HOLE1 = /\.{3,}|…+/g;
const REQ_PATHS = new Set(['subject', 'dept', 'to', 'org', 'signer.name', 'signer.position']);
function jumpHole(dir = 1) {
  if (S.tab !== 'edit') $('[data-tab="edit"]')?.click();
  // ใช้ชุดช่องเดียวกับตัวนับ (findHoles): ไม่นับช่อง "ที่" และชื่อกรรมการ
  const els = $$('#edit [data-p]').filter((e) => (e.tagName === 'TEXTAREA' || (e.tagName === 'INPUT' && e.type !== 'date' && e.type !== 'checkbox'))
    && e.dataset.p !== 'no' && !/\.members\.\d+\.name$/.test(e.dataset.p));
  const noBody = !(S.doc.paras || []).some((p) => cleanText(p));
  const spots = [];
  for (const el of els) {
    const ms = [...el.value.matchAll(HOLE1)];
    ms.forEach((m) => spots.push({ el, a: m.index, b: m.index + m[0].length }));
    if (!ms.length && !el.value.trim() && (REQ_PATHS.has(el.dataset.p) || (noBody && el.dataset.p === 'paras.0'))) spots.push({ el, a: 0, b: 0 });
  }
  if (!spots.length) { toast('ไม่มีช่องรอกรอกแล้ว'); return; }
  // ปุ่มกดแล้วโฟกัสย้ายไปที่ปุ่ม จึงจำจุดล่าสุดที่กระโดดไปไว้
  let cur = document.activeElement; let caret = -1;
  if (els.includes(cur)) caret = cur.selectionStart ?? 0;
  else if (S.lastHole && els.includes(S.lastHole.el)) { cur = S.lastHole.el; caret = S.lastHole.a; }
  const ci = els.indexOf(cur);
  const idx = (x) => els.indexOf(x.el);
  let pick;
  if (dir > 0) pick = spots.find((x) => idx(x) > ci || (idx(x) === ci && x.a > caret)) || spots[0];
  else pick = [...spots].reverse().find((x) => idx(x) < ci || (idx(x) === ci && x.a < caret)) || spots[spots.length - 1];
  S.lastHole = { el: pick.el, a: pick.a };
  pick.el.scrollIntoView({ block: 'center', behavior: 'smooth' });
  pick.el.focus({ preventScroll: true });
  try { pick.el.setSelectionRange(pick.a, pick.b); } catch { /* บางช่องเลือกข้อความไม่ได้ */ }
}

// แผงเติมช่องที่ขาด: กรอกทีละช่อง หรือเล่าให้ AI เติม
function openFill() {
  const holes = findHoles(S.doc);
  if (!holes.length) { toast('กรอกครบทุกช่องแล้ว'); return; }
  const doc = S.doc;
  const ctxHtml = (h) => (h.kind === 'empty' ? '' : `<span class="ctx">${h.before ? '…' + esc(h.before) : ''}<mark>…</mark>${h.after ? esc(h.after) + '…' : ''}</span>`);
  $('#sheet').innerHTML = `<div class="sheet-bg" id="sbg"></div><div class="sheet fill" role="dialog" aria-modal="true" aria-label="เติมช่องที่ขาด" tabindex="-1">
    <div class="row between"><h3>เติมช่องที่ขาด (${holes.length} ช่อง)</h3><button class="btn ghost small" id="sclose">ปิด</button></div>
    <p class="muted small">พิมพ์เฉพาะช่องที่รู้ ช่องที่เว้นไว้จะคงเป็น "..." ให้เติมภายหลัง</p>
    <ol class="holes">${holes.map((h, i) => `<li><label><small>${esc(h.label)}${h.kind === 'empty' ? ' (ยังว่าง)' : ''}</small>${ctxHtml(h)}
      ${h.label === 'ตำแหน่งผู้ลงนาม' || /^ย่อหน้า|เนื้อหา|หน้าที่/.test(h.label) && h.kind === 'empty'
    ? `<textarea data-h="${i}" rows="2"></textarea>`
    : `<input data-h="${i}" ${h.label === 'ชื่อผู้ลงนาม' ? 'list="fillpeople"' : ''} autocomplete="off">`}</label></li>`).join('')}</ol>
    <datalist id="fillpeople">${S.people.map((p) => `<option value="${esc(p.name)}">`).join('')}</datalist>
    <div class="row"><button class="btn primary grow" id="fillgo">เติมลงเอกสาร</button></div>
    <details class="fill-ai"><summary>หรือเล่าข้อมูลให้ AI เติมจุด "..." ในเนื้อความ</summary>
      <p class="muted small">AI เติมได้เฉพาะจุด "..." ในเรื่อง เนื้อหา และคณะกรรมการ ส่วนราชการและผู้ลงนามให้พิมพ์ในช่องด้านบน</p>
      <textarea id="fillai" rows="3" placeholder="เช่น ไปอบรมที่ สพป.สุโขทัย เขต 2 วันที่ 25 ธันวาคม 2569 ใช้เงิน 1,200 บาท จากงบโครงการพัฒนาครู"></textarea>
      <button class="btn" id="fillaigo">ให้ AI เติม</button></details>
  </div>`;
  const close = () => { const sh = $('#sheet'); if (sh) sh.innerHTML = ''; document.removeEventListener('keydown', onKey); };
  const onKey = (e) => { if (e.key === 'Escape') close(); };
  document.removeEventListener('keydown', S.sheetKey || (() => {}));
  S.sheetKey = onKey; document.addEventListener('keydown', onKey);
  $('#sclose').onclick = close; $('#sbg').onclick = close;
  $('[data-h="0"]')?.focus();
  $('#fillgo').onclick = () => {
    if (S.doc !== doc) { close(); return; }
    const answers = holes.map((_, i) => $(`[data-h="${i}"]`)?.value || '');
    if (!answers.some((a) => cleanText(a))) { toast('ยังไม่ได้พิมพ์ช่องใด'); return; }
    pushUndo();
    const nameIdx = holes.findIndex((h) => h.label === 'ชื่อผู้ลงนาม');
    const n = fillHoles(holes, answers);
    const p = nameIdx >= 0 ? findPerson(answers[nameIdx]) : null;
    if (p) { doc.signer.name = p.name; if (!(doc.signer.position || []).length) doc.signer.position = [p.signPosition]; }
    close(); drawEditor(); changed();
    const left = findHoles(doc).length;
    toast(`เติมแล้ว ${n} ช่อง${left ? ` · เหลือ ${left} ช่อง` : ' · ครบทุกช่องแล้ว'}`);
  };
  $('#fillaigo').onclick = guard(async (e) => {
    const info = $('#fillai').value.trim();
    if (info.length < 5) throw new Error('เล่าข้อมูลที่ต้องการเติมก่อน');
    await revise(`เติมจุด "..." และช่องที่ยังว่างในเอกสารด้วยข้อมูลต่อไปนี้เท่านั้น ห้ามแต่งข้อเท็จจริงเพิ่ม จุดใดข้อมูลไม่พอให้คงไว้เป็น "..." เหมือนเดิม: ${info}`, e.currentTarget, true);
    if (S.doc === doc) close();
  });
}

// แก้ทุกจุดที่ตัวตรวจแก้ให้ได้ (ย้อนกลับได้ในครั้งเดียว)
function fixAll() {
  const before = JSON.stringify(S.doc);
  pushUndo();
  let n = 0;
  for (let k = 0; k < 30; k++) {
    const r = checkDoc(S.doc).find((x) => x.fix);
    if (!r) break;
    const snap = JSON.stringify(S.doc); r.fix(S.doc);
    if (JSON.stringify(S.doc) === snap) break;   // แก้แล้วไม่เปลี่ยน: หยุด กันวนไม่จบ
    n++;
  }
  if (!n || JSON.stringify(S.doc) === before) { S.undo.pop(); toast('ไม่มีจุดที่ระบบแก้ให้ได้ ลองกด "ตรวจ" ดูรายละเอียด'); return; }
  drawEditor(); changed(); toast(`แก้ให้แล้ว ${n} จุด · กด "ย้อนกลับ" ได้ถ้าไม่ต้องการ`);
}

async function revise(instruction, btn, fill = false) {
  if (!instruction) throw new Error('พิมพ์สิ่งที่ต้องการให้แก้ก่อน');
  const doc = S.doc;
  const before = JSON.stringify(doc);
  $$('.ai-box button').forEach((b) => { if (b !== btn) b.disabled = true; });
  let r;
  // ตาราง/ขึ้นหน้าใหม่ ไม่ส่งให้ AI (กันถูกรวมเป็นความเรียง) แล้วใส่คืนตำแหน่งเดิมหลังได้ผล
  const keep = []; const send = JSON.parse(before);
  for (const k of ['paras', 'closing']) {
    (send[k] || []).forEach((p, i) => { if (p === PAGE_BREAK || isTable(p)) keep.push({ k, i, p }); });
    send[k] = (send[k] || []).filter((p) => !(p === PAGE_BREAK || isTable(p)));
  }
  const hadFmt = /\*\*|__/.test(before);
  try { r = await aiOnce(() => busy(btn, 'AI กำลังแก้', () => db.ai('revise', { doc: send, instruction: keep.length || hadFmt ? `${instruction} (คงเครื่องหมาย ** และ __ ที่ครอบข้อความไว้ตามเดิม)` : instruction }))); }
  finally { $$('.ai-box button').forEach((b) => { b.disabled = false; }); updateHoles(); }
  if (S.doc !== doc || S.view !== 'editor') return;
  if (JSON.stringify(S.doc) !== before && !confirm('ระหว่างที่ AI แก้ มีการพิมพ์เพิ่มในเอกสาร ใช้ผลจาก AI แทนหรือไม่? (กด "ย้อนกลับ" ได้ภายหลัง)')) return;
  pushUndo();
  const keepTo = S.doc.to;
  const keepGroups = fill ? JSON.parse(JSON.stringify(S.doc.groups || [])) : null;
  mergeAi(S.doc, r.doc);
  if (fill) fillFromAi(S.doc, keepGroups);
  for (const x of keep) { const arr = S.doc[x.k] || (S.doc[x.k] = []); arr.splice(Math.min(x.i, arr.length), 0, x.p); }
  if (hadFmt && !/\*\*|__/.test(JSON.stringify([S.doc.paras, S.doc.closing]))) toast('AI ตัดตัวหนา/ขีดเส้นใต้ออก กด "ย้อนกลับ" ได้ถ้าต้องการของเดิม', 6000);
  if (S.doc.type === 'memo') S.doc.to = cleanText(r.doc?.to).replace(/^เรียน\s*/, '') || keepTo;
  drawEditor(); changed(); toast('แก้แล้ว หากไม่ต้องการ กด "ย้อนกลับ"');
}

// ------------------------------------------------------------------ บันทึกอัตโนมัติ + ตัวอย่าง
let saveTimer = null; let pvTimer = null; let pvSeq = 0;
function changed() {
  S.saveState = 'dirty'; showSave(); updateHoles();
  clearTimeout(saveTimer); saveTimer = setTimeout(saveNow, 1500);
  clearTimeout(pvTimer); pvTimer = setTimeout(() => preview(false), 700);
}
function showSave() {
  const el = $('#save'); if (!el) return;
  el.textContent = { dirty: 'ยังไม่บันทึก', saving: 'กำลังบันทึก…', saved: 'บันทึกแล้ว', error: 'บันทึกไม่สำเร็จ' }[S.saveState] || '';
  el.className = `save ${S.saveState}`;
}
// บันทึกทีละครั้ง (กันแถวซ้ำ) และผูกผลกับเอกสารที่ส่งไปบันทึกเท่านั้น (กันเขียนทับเอกสารอื่น)
let saving = null;
async function saveNow() {
  clearTimeout(saveTimer);
  while (saving) await saving;
  const d = S.doc;
  if (!d || S.view !== 'editor' || S.saveState !== 'dirty' || !hasContent(d)) return;
  S.saveState = 'saving'; showSave();
  saving = (async () => {
    try {
      const id = await db.saveDoc(S.docId, d, docSubject(d));
      if (S.doc === d) { S.docId = id; if (S.saveState === 'saving') S.saveState = 'saved'; }
    } catch (e) {
      if (S.doc === d) S.saveState = 'error';
      toast(e.message);
    }
    showSave();
  })();
  try { await saving; } finally { saving = null; }
}
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden' && S.view === 'editor') saveNow(); });

const tplCache = {};
async function template(type) {
  if (!tplCache[type]) {
    const r = await fetch(`templates/${type}.docx?v=1`);
    if (!r.ok) throw new Error('โหลดแม่แบบเอกสารไม่สำเร็จ');
    tplCache[type] = await r.arrayBuffer();
  }
  return tplCache[type];
}
const makeBlob = async () => (S.doc.type === 'claim'
  ? buildClaimDocx(S.doc, { JSZip: window.JSZip, template: await template('memo'), output: 'blob' })
  : buildDocx(S.doc, { JSZip: window.JSZip, template: await template(S.doc.type), output: 'blob' }));
const rulesOf = (d) => (d.type === 'claim' ? checkClaim(d) : checkDoc(d));
// ช่องเลือกในแบบฟอร์มใช้สัญลักษณ์ Wingdings ของ Word: ในตัวอย่างบนเว็บ (เช่น iPhone ที่ไม่มีฟอนต์นี้) แสดงเป็นอักขระทั่วไปแทน
const SYM = { '\uF0FE': '\u2611\uFE0E', '\uF0A8': '\u2610\uFE0E', '\uF0A1': '\u25CB\uFE0E' };
function fixSymbols(root) {
  root.querySelectorAll('span').forEach((el) => {
    if (el.childElementCount || !SYM[el.textContent]) return;
    el.textContent = SYM[el.textContent]; el.style.fontFamily = '"DejaVu Sans", "Segoe UI Symbol", "Apple Symbols", sans-serif';
  });
}

async function preview(force) {
  const box = $('#pv'); if (!box) return;
  const visible = getComputedStyle(box.closest('.pane')).display !== 'none';
  if (!visible && !force) return;
  const seq = ++pvSeq;
  try {
    const blob = await makeBlob();
    if (seq !== pvSeq || !window.docx) return;
    const tmp = document.createElement('div');
    await window.docx.renderAsync(blob, tmp, null, { inWrapper: true, breakPages: true, ignoreLastRenderedPageBreak: true, renderHeaders: true, renderFooters: true, useBase64URL: true, experimental: true });
    if (seq !== pvSeq) return;
    tmp.querySelectorAll('wbr').forEach((w) => w.replaceWith(String.fromCharCode(0x2011)));
    fixSymbols(tmp);
    box.replaceChildren(...tmp.childNodes);
    fitPreview();
  } catch (e) { console.error(e); box.innerHTML = `<p class="muted center">${esc(e.message)}</p>`; }
}
function fitPreview() {
  const box = $('#pv'); const w = box?.querySelector('.docx-wrapper'); if (!w || !box.clientWidth) return;
  const page = w.querySelector('section.docx'); if (!page) return;
  if (S.zoom) { w.style.zoom = String(S.zoom); return; }   // ผู้ใช้ตั้งซูมเอง (ริบบอน มุมมอง)
  w.style.zoom = '1';
  const avail = box.clientWidth - 16; const pw = page.offsetWidth + 32;
  w.style.zoom = avail < pw ? String(Math.max(0.3, avail / pw)) : '1';
}

async function download() {
  await saveNow();
  let issues = [];
  try { issues = rulesOf(S.doc).filter((x) => x.level === 'error'); } catch (e) { console.error(e); }
  if (issues.length && !confirm(`ยังมีจุดที่ต้องแก้:\n- ${issues.map((x) => x.msg).join('\n- ')}\n\nดาวน์โหลดไปก่อนหรือไม่?`)) return;
  const blob = await makeBlob();
  const name = (S.doc.type === 'claim' ? claimTitle(S.doc) : `${TYPE_NAME[S.doc.type]} ${cleanText(S.doc.subject) || 'ไม่มีเรื่อง'}`).replace(/[\\/:*?"<>|]+/g, ' ').slice(0, 80).trim();
  // iPhone/iPad (โดยเฉพาะเมื่อเปิดจากไอคอนหน้าจอโฮม): ใช้เมนูแชร์เพื่อบันทึกลงแอปไฟล์หรือส่งต่อ
  const iOS = /iP(hone|ad|od)/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  if (iOS && navigator.canShare) {
    const f = new File([blob], `${name}.docx`, { type: blob.type });
    if (navigator.canShare({ files: [f] })) {
      try { await navigator.share({ files: [f] }); return; } catch (e) {
        if (e?.name === 'AbortError') return;
        if (e?.name === 'NotAllowedError') { shareSheet(f); return; }   // สร้างไฟล์นานจน iOS ไม่นับเป็นการแตะ: ให้แตะอีกครั้ง
      }
    }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = `${name}.docx`;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
}

function shareSheet(f) {
  const sh = $('#sheet'); if (!sh) return;
  sh.innerHTML = `<div class="sheet-bg" id="sbg"></div><div class="sheet" role="dialog" aria-modal="true" aria-label="บันทึกไฟล์" tabindex="-1">
    <h3>ไฟล์พร้อมแล้ว</h3><p class="muted">แตะปุ่มด้านล่างเพื่อบันทึกลงแอปไฟล์หรือส่งต่อ</p>
    <div class="row"><button class="btn primary" id="sgo">บันทึกไฟล์</button><button class="btn ghost" id="sclose">ปิด</button></div></div>`;
  const close = () => { sh.innerHTML = ''; };
  $('#sclose').onclick = close; $('#sbg').onclick = close;
  $('#sgo').onclick = () => { navigator.share({ files: [f] }).then(close, (e) => { if (e?.name !== 'AbortError') toast('บันทึกไฟล์ไม่สำเร็จ ลองใหม่อีกครั้ง'); }); };
}

// ------------------------------------------------------------------ แผงตรวจเอกสาร
function openCheck(aiIssues = null) {
  const isClaim = S.doc.type === 'claim';
  const rules = rulesOf(S.doc);
  const icon = { error: '●', warn: '▲', info: 'i' };
  const ruleHtml = rules.length ? rules.map((x, i) => `<li class="${x.level}"><span class="ic">${icon[x.level]}</span><span class="msg">${esc(x.msg)}</span>${x.fix ? `<button class="btn small" data-fix="${i}">แก้ให้</button>` : ''}</li>`).join('')
    : '<li class="ok"><span class="ic">✓</span><span class="msg">รูปแบบครบตามที่ตรวจได้</span></li>';
  const aiHtml = aiIssues === null ? '' : aiIssues.length
    ? aiIssues.map((x, i) => `<li class="warn"><span class="ic">✎</span><span class="msg"><b>${esc(x.find)}</b>${x.replace !== x.find ? ` → <b>${esc(x.replace)}</b>` : ''}<br><small>${esc(x.reason)}</small></span>${x.replace !== x.find ? `<button class="btn small" data-aifix="${i}">แก้ให้</button>` : ''}</li>`).join('')
    : '<li class="ok"><span class="ic">✓</span><span class="msg">AI ไม่พบคำผิดหรือภาษาที่ควรแก้</span></li>';
  $('#sheet').innerHTML = `<div class="sheet-bg" id="sbg"></div><div class="sheet" role="dialog" aria-modal="true" aria-label="ตรวจเอกสาร" tabindex="-1">
    <div class="row between"><h3>ตรวจเอกสาร</h3><button class="btn ghost small" id="sclose">ปิด</button></div>
    ${isClaim ? `<h4>ลำดับหน้าในไฟล์</h4><ol class="pages">${pageOrder(S.doc).map((x) => `<li>${esc(x)}</li>`).join('')}</ol>` : ''}
    <h4>${isClaim ? 'ความครบถ้วนและความสอดคล้องข้ามหน้า' : 'รูปแบบตามระเบียบ'}</h4><ul class="issues">${ruleHtml}</ul>
    ${isClaim ? '' : `<h4>คำผิดและภาษา (AI)</h4>
    ${aiIssues === null ? '<button class="btn primary" id="aiproof">ให้ AI ตรวจคำผิดและภาษา</button>' : `<ul class="issues">${aiHtml}</ul>`}`}
  </div>`;
  const close = () => { const sh = $('#sheet'); if (sh) sh.innerHTML = ''; document.removeEventListener('keydown', onKey); };
  const onKey = (e) => { if (e.key === 'Escape') close(); };
  document.removeEventListener('keydown', S.sheetKey || (() => {}));
  S.sheetKey = onKey; document.addEventListener('keydown', onKey);
  $('#sclose').onclick = close; $('#sbg').onclick = close;
  $('.sheet').focus();
  $$('[data-fix]').forEach((b) => { b.onclick = () => { pushUndo(); rules[+b.dataset.fix].fix(S.doc); drawEditor(); changed(); openCheck(aiIssues); }; });
  $$('[data-aifix]').forEach((b) => {
    b.onclick = () => {
      const x = aiIssues[+b.dataset.aifix]; pushUndo();
      if (!replaceFirst(S.doc, x.find, x.replace)) { S.undo.pop(); toast('ไม่พบข้อความนี้แล้ว อาจแก้ไปก่อนหน้า'); return; }
      aiIssues.splice(+b.dataset.aifix, 1); drawEditor(); changed(); openCheck(aiIssues);
    };
  });
  const ap = $('#aiproof');
  if (ap) ap.onclick = guard(async (e) => {
    const doc = S.doc;
    const r = await aiOnce(() => busy(e.currentTarget, 'AI กำลังตรวจ', () => db.ai('proofread', { doc })));
    if (S.doc !== doc || S.view !== 'editor' || !$('.sheet')) return;
    // ไม่เสนอให้ลบเครื่องหมายตัวหนา/ขีดเส้นใต้ หรือแก้ในตาราง/ขึ้นหน้าใหม่
    const bare = (x) => String(x ?? '').replace(/\*\*|__/g, '');
    openCheck((r.issues || []).filter((x) => x && x.find && bare(x.find) !== bare(x.replace) && x.find !== PAGE_BREAK));
  });
}

boot().catch((e) => { console.error(e); app.innerHTML = `<div class="card center"><h2>เปิดระบบไม่สำเร็จ</h2><p>${esc(e.message)}</p></div>`; });
