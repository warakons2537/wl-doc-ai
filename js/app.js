// WL เอกสาร AI — ร่างบันทึกข้อความและคำสั่ง โรงเรียนบ้านวังลึก(ยุวนาฏชนูทิศ)
import * as db from './db.js?v=2';
import { buildDocx, PAGE_BREAK, isTable, MARGIN_DEFAULT, MARGIN_LR_MAX, marginsOf, SALUTES } from './docx.js?v=10';
import { cleanText, memoDate, todayISO } from './thai.js';
import { blankDoc, forms, docFromForm, formText, ROLES, TYPE_NAME, AUTHORITY, isCommittee } from './templates.js?v=2';
import { checkDoc, replaceFirst } from './check.js';
import { findHoles, fillHoles } from './holes.js';
import { blankClaim, buildClaimDocx, checkClaim, pageOrder, estimateTotal, remainingAfter, claimCalc, fmtNum, shortDate, memoView, ensureVehicles, syncLinks, linkClaim, claimAdvice, runAdvice, prefillClaim } from './claim.js?v=14';
import { drawClaimEditor, claimTitle, mapFromFile } from './claim-ui.js?v=14';
import { openWizard, yearsOf } from './wizard.js?v=4';
import * as P from './paper.js?v=8';
import * as CP from './claim-paper.js?v=13';
import * as NB from './nobreak.js?v=5';
import { thaiJustify } from './thai-justify.js?v=1';
import { claudePrompt } from './claude-prompt.js?v=2';
import { SUPABASE_URL } from './config.js';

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

// เลขเวอร์ชันที่แสดงข้างชื่อโปรแกรม = เลข ?v= ของ app.js ที่เบราว์เซอร์โหลดอยู่จริง (index.html)
const VER = `<small class="ver">v${esc(new URL(import.meta.url).searchParams.get('v') || '-')}</small>`;

// แถบบนของหน้าแก้เอกสาร
function topbar(inner = '') {
  return `<header class="top">
    <span class="top-left"><button class="back-btn" type="button" data-back aria-label="ย้อนกลับ" title="ย้อนกลับไปหน้าที่แล้ว">‹</button>
    <button class="brand" data-go="home"><img src="img/logo-32.png" alt=""><span>WL เอกสาร AI</span>${VER}</button></span>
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
  $$('[data-back]').forEach((b) => { b.onclick = goBack; });
}

// ------------------------------------------------------------------ ย้อนกลับ (ปุ่ม ‹ ย้อนกลับ ปัดย้อนกลับบน iPhone ปุ่ม Back ของเบราว์เซอร์)
// ทุกหน้าที่เปิดบันทึกลงประวัติของเบราว์เซอร์ { wl, v: ชื่อหน้า, id: เอกสาร, depth: ลำดับในเว็บนี้ }
const navKey = (st) => `${st?.v}|${st?.id || ''}`;
function pushNav(v, id = null) {
  if (S.popping) return;
  const cur = history.state;
  const st = { wl: 1, v, id };
  try {
    if (!cur?.wl) history.replaceState({ ...st, depth: 0 }, '');
    else if (navKey(cur) === navKey(st)) history.replaceState({ ...st, depth: cur.depth || 0 }, '');
    else history.pushState({ ...st, depth: (cur.depth || 0) + 1 }, '');
  } catch { /* เบราว์เซอร์ไม่ให้บันทึกประวัติ */ }
  S.navHere = history.state;
}
function goBack() {
  const st = history.state;
  if (st?.wl && st.depth > 0) history.back();
  else leaveEditor(goHome);
}
async function routeTo(st) {
  if (st.v === 'history') return goHistory();
  if (st.v === 'forms') return goForms();
  if (st.v === 'suminput') return goSumInput();
  if (st.v === 'summary') return S.summary ? goSummary() : goSumInput();
  if (st.v === 'editor' && st.id) {
    const row = await db.getDoc(st.id).catch(() => null);
    if (row) return openDoc(row.data, row.id);
    toast('เปิดเอกสารนี้ไม่สำเร็จ');
  }
  return goHome();
}
window.addEventListener('popstate', (e) => {
  const st = e.state; if (!st?.wl || !S.me) return;
  const here = S.navHere;
  const go = async () => {
    S.popping = true;
    try { await routeTo(st); } catch (er) { toast(er.message); } finally { S.popping = false; }
    try { history.replaceState({ ...st, v: S.view === 'editor' ? 'editor' : st.v, id: S.view === 'editor' ? S.docId : st.id }, ''); } catch { /* ไม่ต้องทำอะไร */ }
    S.navHere = history.state;
  };
  if (S.view === 'editor') leaveEditor(go, () => { try { history.pushState(here, ''); } catch { /* ไม่ต้องทำอะไร */ } });
  else go();
});

// ------------------------------------------------------------------ โครงหน้า: แถบซ้าย | เนื้อหา | ผู้ช่วย AI
const NAV = [['home', 'หน้าแรก', '⌂'], ['history', 'เอกสารของฉัน', '☰'], ['forms', 'แม่แบบ', '▦'], ['summary', 'สรุปหนังสือรับ', '✉']];
function shell(view, main, assist = '') {
  return `<div class="shell${assist ? ' has-assist' : ''}">
    <aside class="side">
      <button class="brand" data-go="home"><img src="img/logo-32.png" alt=""><span>WL เอกสาร AI</span>${VER}</button>
      <nav class="nav">${NAV.map(([k, t, ic]) => `<button data-go="${k}" class="${view === k ? 'on' : ''}" ${view === k ? 'aria-current="page"' : ''}><i aria-hidden="true">${ic}</i>${t}</button>`).join('')}<a class="nav-out" href="../" title="กลับหน้าทางเข้า Wangluek (Y.N.) Connected"><i aria-hidden="true">↩</i>ทางเข้า WL</a></nav>
      <div class="me"><span class="avatar" aria-hidden="true">${esc((S.ctx?.me?.name || S.me?.full_name || '?').replace(PREFIX, '').slice(0, 1))}</span>
        <span class="me-name">${esc(S.ctx?.me?.name || S.me?.full_name || '')}</span>
        <button class="btn ghost small" id="logout" title="ออกจากระบบ">ออก</button></div>
    </aside>
    <main class="main">${view === 'home' ? '' : '<div class="backbar"><button class="back-btn2" type="button" data-back>‹ ย้อนกลับ</button></div>'}${main}</main>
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

// ---------- ตัวช่วยกรอก ----------
const WIZ_KEY = 'wl-wiz-off';
const wizOff = () => { try { return localStorage.getItem(WIZ_KEY) === '1'; } catch { return false; } };
const setWizOff = (on) => { try { if (on) localStorage.setItem(WIZ_KEY, '1'); else localStorage.removeItem(WIZ_KEY); } catch { /* เครื่องไม่ให้จำค่า */ } };
// ชุดเบิกใหม่: เติมค่าที่ใช้ซ้ำจากชุดเบิกล่าสุดของผู้ใช้ (โหลดไม่ได้ก็เปิดแบบเปล่า)
async function newClaim() {
  const doc = blankClaim(S.ctx, S.people); let prev = null;
  try {
    const row = (S.history || await db.listDocs(S.me.id)).find((r) => kindOf(r) === 'claim');
    if (row) prev = (await db.getDoc(row.id))?.data || null;
  } catch (e) { console.warn(e); }
  return { doc, hint: prefillClaim(doc, prev, S.ctx, yearsOf()) };
}
function startWizard() {
  if (!$('#sheet') || !S.doc) return;
  if (S.mode === 'read') { S.mode = 'type'; $('#ed2').dataset.mode = 'type'; }
  openWizard({
    doc: () => S.doc, ctx: S.ctx, people: S.people, norm, findPerson, guard, sheet: $('#sheet'), hint: S.wizHint, toast, openFill, prepareFile,
    readInvite: (btn, payload) => aiOnce(() => busy(btn, 'กำลังอ่าน', () => db.ai('invite', payload))),
    isOff: wizOff, setOff: setWizOff, changed, pushUndo: () => {}, confirm: (m) => confirm(m),
    goAi: (type) => leaveEditor(() => { S.type = type; goHome(); $('#brief')?.focus(); }),
    done: (snap) => { if (JSON.stringify(S.doc) !== snap) { S.undo.push(JSON.parse(snap)); if (S.undo.length > 30) S.undo.shift(); drawPaper(); changed(); } },
  });
}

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
      ${S.me.role === 'admin' ? '<button class="btn wide as-claude" id="toclaude">ร่างกับ Claude (งานยาก)</button>' : ''}
      <p class="as-note">ร่างจาก AI · ตรวจก่อนใช้งานจริงเสมอ · ไม่ควรใส่ข้อมูลส่วนตัวของนักเรียน</p>
    </div>`;
}

function goHome() {
  S.view = 'home'; pushNav('home');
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
  app.innerHTML = `${shell('home', main, assistPanel())}<div id="sheet"></div>`;
  bindTop();
  $$('[data-new]').forEach((b) => {
    b.onclick = guard(async () => {
      const k = b.dataset.new;
      if (k === 'forms') return goForms();
      if (k === 'claim') { const { doc, hint } = await newClaim(); if (S.view !== 'home') return; openDoc(doc, null); S.wizHint = hint; } else openDoc(blankDoc(k, S.ctx), null);
      if (!wizOff()) startWizard();
    });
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
  if ($('#toclaude')) $('#toclaude').onclick = openClaude;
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
// ร่างกับ Claude: คัดลอกคำสั่งที่เตรียมไว้ แล้วเปิดแชทให้วาง (ลิงก์ใส่ข้อความภาษาไทยยาวไม่ได้ จึงใช้การวาง)
function openClaude() {
  S.brief = $('#brief').value;
  const text = claudePrompt({
    type: S.type, brief: S.brief.trim(), formText: S.selForm ? formText(S.selForm) : '', authority: AUTHORITY,
    school: S.ctx.school, blank: blankDoc(S.type, S.ctx), people: S.people, uid: S.me.id,
    project: new URL(SUPABASE_URL).hostname.split('.')[0], hasFile: !!S.attach,
  });
  dialog('ร่างกับ Claude', `<ol class="cl-steps"><li>กด <b>เปิด Claude</b> แล้ววางข้อความในช่องแชท</li><li>${S.attach ? 'แนบไฟล์ต้นเรื่องในแชทอีกครั้ง แล้วส่ง' : 'แนบหนังสือต้นเรื่องได้ถ้ามี แล้วส่ง'}</li><li>ถ้า Claude ขออนุญาตใช้ Supabase ให้กด <b>อนุญาต</b></li><li>กลับมาที่แอป เอกสารจะอยู่ใน "ล่าสุด" ตรวจแล้วดาวน์โหลด</li></ol>
    <p class="small" id="clmsg" role="status">กำลังคัดลอก…</p>
    <textarea id="cltext" rows="5" readonly aria-label="ข้อความสำหรับวางใน Claude">${esc(text)}</textarea>
    <button type="button" class="btn small" id="clcopy">คัดลอกอีกครั้ง</button>`, () => {
    S.claudeOut = true; window.open('https://claude.ai/new', '_blank', 'noopener');
  }, 'เปิด Claude');
  const copy = async () => {
    let ok = true;
    try { await navigator.clipboard.writeText(text); } catch { ok = false; }
    const m = $('#clmsg'); if (m) m.textContent = ok ? '✓ คัดลอกข้อความแล้ว' : 'คัดลอกให้ไม่ได้ กดค้างที่ข้อความด้านล่าง เลือกทั้งหมด แล้วคัดลอก';
  };
  $('#clcopy').onclick = copy; copy();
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
  S.view = 'forms'; pushNav('forms');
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
  $$('[data-open]').forEach((b) => { b.onclick = () => { openDoc(docFromForm(list.find((f) => f.id === b.dataset.open), S.ctx), null); if (!wizOff()) startWizard(); }; });
  $$('[data-ai]').forEach((b) => {
    b.onclick = () => { S.selForm = list.find((f) => f.id === b.dataset.ai); S.type = S.selForm.type; goHome(); $('#brief').focus(); };
  });
}

// ------------------------------------------------------------------ สรุปหนังสือรับ (หน้ากรอก)
function goSumInput() {
  S.view = 'suminput'; pushNav('suminput');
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
  S.view = 'history'; pushNav('history');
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
  S.view = 'summary'; pushNav('summary');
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
  S.wizHint = null; S.drafted = !!S.justDrafted; S.justDrafted = false; S.range = null; S.rangeEl = null; S.curItem = null;
  if (!S.doc.signer) S.doc.signer = { name: '', position: [] };
  if (S.doc.type === 'claim') syncLinks(ensureVehicles(S.doc));      // เอกสารเก่า: ทะเบียนรถช่องเดียว · ชุดเบิกยังไม่เชื่อมกับการเดินทาง
  pushNav('editor', id);
  openPaper(id);
}

const hasContent = (d) => !!d && (d.type === 'claim'
  ? !!((d.trips || []).length || (d.claims || []).length || cleanText(d.project) || cleanText(d.eventName))
  : (!!cleanText(d.subject) || (d.paras || []).some((p) => cleanText(p) && p !== PAGE_BREAK)));
const docSubject = (d) => (d.type === 'claim' ? claimTitle(d) : d.subject);
async function leaveEditor(next, onCancel) {
  if (S.view === 'editor') {
    if (S.saveState === 'error') S.saveState = 'dirty';
    await saveNow();
    if (S.saveState !== 'saved' && S.saveState !== '' && hasContent(S.doc)
      && !confirm('ยังบันทึกเอกสารไม่สำเร็จ ถ้าออกตอนนี้ ข้อความที่แก้ล่าสุดอาจหายไป ออกจากหน้านี้หรือไม่?')) { onCancel?.(); return; }
  }
  next();
}

// ------------------------------------------------------------------ หน้าแก้เอกสารแบบกระดาษ A4 (บันทึกข้อความ/คำสั่ง)
// แถบบน | ริบบอน | กระดาษที่พิมพ์ได้ + ผู้ช่วย AI ด้านขวา | แถบสถานะด้านล่าง
function openPaper(id) {
  S.mode = S.mode || 'type';
  app.innerHTML = `${topbar('')}
  <main class="ed2" id="ed2" data-mode="${S.mode}"${S.ruler === false ? ' data-noruler' : ''}>
    <div class="ed2-rb" id="rbwrap"></div>
    <aside class="ed2-ai" id="edai" aria-label="ผู้ช่วย AI"></aside>
    <div class="desk" id="desk"><div class="zoomer" id="zoomer"></div></div>
  </main>
  <footer class="sbar" id="sbar">
    <span class="sb-i" id="sbpage">หน้า 1/1</span><span class="sb-i sb-w" id="sbwords"></span><span class="sb-i sb-lang">ภาษาไทย</span>
    <button class="status" id="status" type="button" hidden></button>
    <span class="save" id="save"></span>
    <span class="sb-modes" role="group" aria-label="โหมด">${MODES.map(([k, n]) => `<button type="button" data-mode="${k}" aria-pressed="${S.mode === k}">${n}</button>`).join('')}</span>
    <span class="sb-zoom"><button type="button" data-zoom="-1" aria-label="ย่อ">−</button><input type="range" id="zr" min="30" max="200" step="5" aria-label="ซูม"><button type="button" data-zoom="1" aria-label="ขยาย">+</button><button type="button" class="zl" data-zoom="0" id="zlabel" title="พอดีจอ">100%</button></span>
    <button class="btn small" id="check">ตรวจ</button>
    <button class="btn primary small" id="dl">ดาวน์โหลด Word</button>
  </footer>
  <div class="ftb" id="ftb" hidden role="toolbar" aria-label="รูปแบบข้อความ">
    <button type="button" data-ftb="bold" title="ตัวหนา"><b>B</b></button><button type="button" data-ftb="underline" title="ขีดเส้นใต้"><u>U</u></button><button type="button" data-ftb="removeFormat" title="ล้างรูปแบบ">ล้าง</button><button type="button" data-ftb="hole" title="แทรกช่องกรอก ...">…</button>
  </div>
  <div class="ptools" id="ptools" hidden><button type="button" data-pt="-1" title="ย้ายขึ้น">↑</button><button type="button" data-pt="1" title="ย้ายลง">↓</button><button type="button" data-pt="x" title="ลบย่อหน้านี้">✕</button></div>
  <div class="sugg" id="sugg" hidden role="listbox"></div>
  <div id="sheet"></div>`;
  bindTop();
  const setTopH = () => document.documentElement.style.setProperty('--top-h', `${$('.top')?.offsetHeight || 52}px`);
  setTopH();
  $('#dl').onclick = guard(async (e) => busy(e.currentTarget, 'กำลังสร้างไฟล์', download));
  $('#check').onclick = () => openCheck();
  $('#status').onclick = () => jumpHole(1);
  bindModes($('#sbar')); bindZoom($('#sbar'));
  $$('#ftb [data-ftb], #ptools [data-pt]').forEach((b) => b.addEventListener('pointerdown', (e) => { e.preventDefault(); }));
  $$('#ftb [data-ftb]').forEach((b) => { b.onclick = () => (b.dataset.ftb === 'hole' ? insertText('...') : fmt(b.dataset.ftb)); });
  $$('#ptools [data-pt]').forEach((b) => { b.onclick = () => paraTool(b.dataset.pt); });
  window.onresize = () => { setTopH(); fitPaper(); placeFtb(); };
  drawEditor(); showSave();
  // ร่างจาก AI/แบบฟอร์ม/สรุปหนังสือ ที่ยังไม่เคยบันทึก: บันทึกทันที ไม่ต้องรอให้แก้ก่อน (กันงานหายเมื่อออกจากหน้า)
  if (!id && hasContent(S.doc)) { S.saveState = 'dirty'; showSave(); clearTimeout(saveTimer); saveTimer = setTimeout(saveNow, 800); }
}
const MODES = [['read', 'อ่าน'], ['type', 'พิมพ์'], ['focus', 'โฟกัส']];

function drawEditor() { drawPaper(); }
function drawPaper() {
  const d = S.doc; if (!$('#zoomer')) return;
  const y = window.scrollY;
  hideFloat();
  prepNoBreak();
  if (d.type === 'claim') { drawClaimPaper(); window.scrollTo(0, y); return; }
  $('#rbwrap').innerHTML = ribbonHtml(d);
  $('#edai').innerHTML = aiPanelHtml(d);
  $('#zoomer').innerHTML = P.paperHtml(d, { roles: ROLES, people: S.people });
  if (S.mode === 'read') {
    $$('#paper [contenteditable]').forEach((el) => { el.contentEditable = 'false'; });
    $$('#paper select, #paper .p-add, #paper .rowtools button, #paper .gtools button').forEach((el) => { el.disabled = true; });
  }
  bindRibbon($('#rbwrap')); bindAi(); bindPaper($('#paper'));
  fitPaper(); justifyPaper(); updateHoles(); paperStats();
  window.scrollTo(0, y);
}

// ---------- ชุดขออนุมัติใช้เงิน+เบิก บนกระดาษ (ทุกหน้าของไฟล์ Word เรียงต่อกัน) ----------
function drawClaimPaper() {
  const d = S.doc;
  syncLinks(d);
  $('#rbwrap').innerHTML = claimRibbonHtml(d);
  $('#edai').innerHTML = claimSideHtml();
  $('#zoomer').innerHTML = CP.claimPagesHtml(d, { people: S.people });
  if (S.mode === 'read') {
    $$('#paper [contenteditable]').forEach((el) => { el.contentEditable = 'false'; });
    $$('#paper select, #paper .p-add, #paper .cp-tool').forEach((el) => { el.disabled = true; });
  }
  bindClaimRibbon($('#rbwrap')); bindClaimSide(); bindPaper($('#paper')); bindClaimPaper($('#paper'));
  fitPaper(); justifyPaper(); updateClaimSide(); claimStats();
}
// ผู้ใช้เริ่มแก้ช่องที่ระบบเขียนให้ (เรื่อง/เนื้อหาบันทึก หมายเหตุ ๘๗๐๘ หมายเหตุ บก ๑๑๑)
function claimTake(el) {
  if (S.doc.type !== 'claim') return;
  const k = CP.takeOverAuto(S.doc, el.dataset.p || `${el.dataset.list}.${el.dataset.i}`);
  if (!k) return;
  el.removeAttribute('data-c');
  toast(k === 'memo' ? 'เปลี่ยนเป็นพิมพ์บันทึกเอง ระบบจะไม่เขียนเรื่องและเนื้อหาให้อีก (กด "ให้ระบบเขียนให้อีกครั้ง" ได้)' : 'เปลี่ยนเป็นพิมพ์หมายเหตุเอง', 5000);
}
// อัปเดตตัวเลขที่คำนวณ (ยอดรวม คำอ่านเงิน ชั่วโมง) ระหว่างพิมพ์ โดยไม่วาดกระดาษใหม่
let syncTimer = null;
function scheduleSync() { clearTimeout(syncTimer); syncTimer = setTimeout(syncClaim, 180); }
function syncClaim() {
  const live = $('#paper'); if (!live || S.doc?.type !== 'claim' || S.view !== 'editor') return;
  const tmp = document.createElement('div'); tmp.innerHTML = CP.claimPagesHtml(S.doc, { people: S.people });
  const sel = '[data-c], [data-p], [data-page]';
  const a = $$(sel, live); const b = $$(sel, tmp.firstElementChild);
  const same = a.length === b.length && a.every((x, i) => x.dataset.p === b[i].dataset.p && x.hasAttribute('data-c') === b[i].hasAttribute('data-c') && x.dataset.page === b[i].dataset.page);
  if (!same) { redrawKeepFocus(); return; }
  const act = document.activeElement;
  a.forEach((x, i) => {
    if (x === act || x.contains(act) || x.hasAttribute('data-page')) return;
    const y = b[i];
    if (x.tagName === 'SELECT') { if (x.value !== y.value) x.value = y.value; return; }
    if (x.innerHTML !== y.innerHTML) x.innerHTML = y.innerHTML;
    if (x.hasAttribute('aria-pressed')) x.setAttribute('aria-pressed', y.getAttribute('aria-pressed'));
  });
  justifyPaper(); updateClaimSide(); claimStats();
}
function redrawKeepFocus() {
  const el = document.activeElement?.closest?.('#paper [data-p]');
  const path = el?.dataset.p; const off = el && el.isContentEditable ? P.caretOffset(el) : -1;
  drawPaper();
  if (!path) return;
  const n = $(`#paper [data-p="${CSS.escape(path)}"]`); if (!n) return;
  if (n.isContentEditable) P.setCaret(n, off < 0 ? n.textContent.length : Math.min(off, n.textContent.length)); else n.focus();
}
// แก้หรือคงไว้ ตามคำเตือนจุดที่ควรเปลี่ยน
function doAdvice(key, keep) {
  pushUndo();
  if (!runAdvice(S.doc, key, keep)) { S.undo.pop(); return; }
  syncLinks(S.doc); drawPaper(); changed(); toast(keep ? 'คงค่าเดิมไว้ จะไม่เตือนจุดนี้อีก' : 'แก้ให้แล้ว กด "ย้อนกลับ" ได้ถ้าไม่ต้องการ');
}
function claimStats() {
  const n = $$('#paper .a4').length;
  const sp = $('#sbpage'); if (sp) sp.textContent = `${n} หน้า`;
  const sw = $('#sbwords'); if (sw) sw.textContent = S.doc.parts !== 'b' ? `ประมาณการ ${fmtNum(estimateTotal(S.doc))} บาท` : '';
}
// ---------- แผงข้าง: สรุปยอด สารบัญหน้า ปุ่มข้อมูล ----------
const CDLG = [['project', '📋', 'โครงการ/งบ', 'ข้อมูลโครงการ งบประมาณ อัตราเบี้ยเลี้ยง และค่าน้ำมัน'], ['trips', '🚗', 'การเดินทาง', 'วันที่ สถานที่ ระยะทาง ครู นักเรียน ภาพแผนที่'],
  ['claims', '🧾', 'ชุดเบิก', 'สร้าง/แก้ชุดเบิกค่าเดินทาง รายชื่อ อัตรา'], ['signers', '✍', 'ผู้ลงนาม', 'ผู้ลงความเห็นและผู้อนุมัติ']];
function claimSideHtml() {
  const wide = window.matchMedia('(min-width: 901px)').matches;
  return `<div class="ai-box cside">
    <div class="ai-head"><b>ชุดเอกสาร</b></div>
    <p class="cs-sum" id="cssum"></p>
    <div class="row wrap cs-acts">${CDLG.map(([k, , n, t]) => `<button class="btn small" type="button" data-cdlg="${k}" title="${esc(t)}">${n}</button>`).join('')}</div>
    <details class="cs-toc"${wide ? ' open' : ''}><summary>หน้าในชุดเอกสาร <span id="cscount"></span></summary><ol id="cstoc"></ol></details>
    <p class="as-note">ยอดเงิน คำอ่าน และเวลาคำนวณให้อัตโนมัติ · ตรวจก่อนใช้งานจริงเสมอ</p>
  </div>`;
}
function bindClaimSide() {
  $$('#edai [data-cdlg]').forEach((b) => { b.onclick = () => claimDialog(b.dataset.cdlg); });
}
function updateClaimSide() {
  const d = S.doc; const box = $('#cssum'); if (!box) return;
  const parts = [];
  if (d.parts !== 'b') { const rem = remainingAfter(d); parts.push(`ประมาณการ <b>${esc(fmtNum(estimateTotal(d)))}</b> บาท · คงเหลือหลังใช้ <b class="${rem < 0 ? 'bad' : ''}">${esc(fmtNum(rem))}</b> บาท`); }
  if (d.parts !== 'a') (d.claims || []).forEach((c) => parts.push(`ชุดเบิก ${esc(shortDate(c.departDate) || '?')}: <b>${esc(fmtNum(claimCalc(d, c).total))}</b> บาท`));
  const adv = claimAdvice(d).length;
  box.innerHTML = (parts.join('<br>') || 'ยังไม่มีข้อมูล') + (adv ? `<button type="button" class="advsum" id="advsum">⚠ มี ${adv} จุดที่ควรเปลี่ยน แตะเพื่อดู</button>` : '');
  if (adv) $('#advsum').onclick = () => { const x = S.mode !== 'read' && $('#paper .adv'); if (x) x.scrollIntoView({ block: 'center', behavior: 'smooth' }); else openCheck(); };
  const pages = $$('#paper [data-page]');
  const toc = $('#cstoc');
  if (toc) {
    toc.innerHTML = pages.map((x, i) => `<li><button type="button" data-goto="${i}">${esc(x.dataset.page)}</button></li>`).join('');
    $$('[data-goto]', toc).forEach((b) => { b.onclick = () => pages[+b.dataset.goto]?.scrollIntoView({ block: 'start', behavior: 'smooth' }); });
  }
  const cc = $('#cscount'); if (cc) cc.textContent = `(${toThai(pages.length)})`;
}
// ---------- ริบบอนของชุดเบิก ----------
const CTABS = [['set', 'ชุดเอกสาร'], ['home', 'แก้ไข'], ['view', 'มุมมอง']];
function claimRibbonHtml(d) {
  const t = CTABS.some(([k]) => k === S.ctab) ? S.ctab : 'set';
  const g = (label, inner) => `<span class="rb-group">${inner}<small>${label}</small></span>`;
  const b = (attrs, ic, label, title = '') => `<button class="rb" type="button" ${attrs} ${title ? `title="${esc(title)}"` : ''}><i aria-hidden="true">${ic}</i><span>${label}</span></button>`;
  const panel = (k, inner) => `<div class="rb-panel" data-panel="${k}" ${t === k ? '' : 'hidden'}>${inner}</div>`;
  const parts = [['all', 'ทั้งชุด'], ['a', 'เฉพาะขออนุมัติใช้เงิน'], ['b', 'เฉพาะเบิกค่าเดินทาง']];
  return `<div class="ribbon" role="toolbar" aria-label="ริบบอนเครื่องมือ">
    <div class="rb-tabs" role="tablist">${CTABS.map(([k, n]) => `<button role="tab" type="button" data-ctab="${k}" aria-selected="${t === k}" class="${t === k ? 'on' : ''}">${n}</button>`).join('')}</div>
    ${panel('set', g('ช่วยกรอก', b('data-wiz="1"', '🪄', 'ตัวช่วยกรอก', 'ถามทีละเรื่องแล้วกรอกให้')) + g('ข้อมูล', CDLG.map(([k, ic, n, tt]) => b(`data-cdlg="${k}"`, ic, n, tt)).join(''))
      + g('ส่วนที่สร้าง', `<select id="cparts" class="rb-sel" aria-label="ส่วนที่สร้าง">${parts.map(([k, n]) => `<option value="${k}" ${(d.parts || 'all') === k ? 'selected' : ''}>${n}</option>`).join('')}</select>`)
      + (d.parts !== 'b' ? g('บันทึกข้อความ', b(`id="cmemoauto" aria-pressed="${!!d.memoAuto}"`, '✦', 'เขียนให้อัตโนมัติ', 'ให้ระบบเขียนเรื่องและเนื้อหาบันทึกจากข้อมูลโครงการและการเดินทาง')) : '')
      + g('ตรวจ', b('id="rbcheck"', '✓', 'ตรวจชุดเอกสาร', 'ตรวจความครบถ้วนและความสอดคล้องข้ามหน้า'))
      + NB_GROUP(g, b))}
    ${panel('home', g('แก้ไข', b('id="rbundo"', '↶', 'ย้อนกลับ', 'ย้อนการแก้ล่าสุด'))
      + (d.parts !== 'b' ? g('บันทึกข้อความ', b('id="rbsalute"', '✉', 'เรียน', 'คำขึ้นต้นและผู้รับ') + b('id="rbno"', '#', 'เลขที่หนังสือ', 'รหัสส่วนราชการและเลขที่หนังสือ')) : '')
      + g('ตัวเลข', b(`id="thdig" aria-pressed="${d.thaiDigits !== false}"`, '๑', 'เลขไทย', 'ใช้เลขไทยทั้งชุด'))
      + '<span class="rb-hint">แตะช่องบนกระดาษเพื่อพิมพ์ · แตะวันที่เพื่อเลือกวัน · แตะ ☐ เพื่อเลือก</span>')}
    ${panel('view', g('โหมด', MODES.map(([k, n]) => b(`data-mode="${k}" aria-pressed="${S.mode === k}"`, { read: '👁', type: '✎', focus: '◎' }[k], n)).join(''))
      + g('ซูม', b('data-zoom="-1"', '−', 'ย่อ') + `<span class="rb-zoom" id="rzlabel">${S.pz ? `${Math.round(S.pz * 100)}%` : 'พอดี'}</span>` + b('data-zoom="1"', '+', 'ขยาย') + b('data-zoom="0"', '⤢', 'พอดีจอ'))
      + g('ไฟล์', b('id="rbpreview"', '🗎', 'ตัวอย่างไฟล์ Word', 'ดูหน้าตาจากไฟล์ Word จริง รวมการขึ้นหน้าใหม่')))}
  </div>`;
}
function bindClaimRibbon(root) {
  $$('.ribbon button', root).forEach((el) => el.addEventListener('mousedown', (e) => e.preventDefault()));
  $$('[data-wiz]', root).forEach((el) => { el.onclick = startWizard; });
  $$('[data-ctab]', root).forEach((b) => {
    b.onclick = () => {
      S.ctab = b.dataset.ctab;
      $$('[data-ctab]', root).forEach((x) => { x.classList.toggle('on', x === b); x.setAttribute('aria-selected', x === b); });
      $$('[data-panel]', root).forEach((p) => { p.hidden = p.dataset.panel !== S.ctab; });
    };
  });
  $$('[data-cdlg]', root).forEach((b) => { b.onclick = () => claimDialog(b.dataset.cdlg); });
  $('#cparts').onchange = (e) => { pushUndo(); S.doc.parts = e.target.value; drawPaper(); changed(); };
  const ma = $('#cmemoauto'); if (ma) ma.onclick = () => setMemoAuto(!S.doc.memoAuto);
  $('#rbcheck').onclick = () => openCheck();
  bindNb();
  $('#rbundo').onclick = doUndo;
  const sal = $('#rbsalute'); if (sal) sal.onclick = () => saluteDialog();
  const no = $('#rbno'); if (no) no.onclick = () => noDialog();
  $('#thdig').onclick = () => { pushUndo(); S.doc.thaiDigits = S.doc.thaiDigits === false; drawPaper(); changed(); toast(S.doc.thaiDigits ? 'ใช้เลขไทยทั้งชุด' : 'ใช้เลขอารบิก'); };
  bindModes(root); bindZoom(root);
  $('#rbpreview').onclick = () => wordPreview();
}
function setMemoAuto(on) {
  if (on && !S.doc.memoAuto && !confirm('ให้ระบบเขียนเรื่องและเนื้อหาบันทึกให้อีกครั้ง? ข้อความที่พิมพ์เองในเรื่องและเนื้อหาจะถูกแทนที่ (กด "ย้อนกลับ" ได้)')) return;
  pushUndo();
  if (on) S.doc.memoAuto = true; else CP.takeOverAuto(S.doc, 'subject');
  drawPaper(); changed();
}
// ---------- คลิกบนกระดาษของชุดเบิก ----------
function bindClaimPaper(paper) {
  const fileIn = document.createElement('input'); fileIn.type = 'file'; fileIn.accept = 'image/*'; fileIn.hidden = true; paper.appendChild(fileIn);
  fileIn.onchange = guard(async () => {
    const f = fileIn.files[0]; const j = +fileIn.dataset.trip; if (!f) return;
    try { const m = await mapFromFile(f); pushUndo(); S.doc.trips[j].map = m; } finally { fileIn.value = ''; }
    drawPaper(); changed();
  });
  const act = (t) => {
    const ck = t.closest('[data-set]');
    if (ck) {
      const i = ck.dataset.set.indexOf('='); const path = ck.dataset.set.slice(0, i); const v = ck.dataset.set.slice(i + 1);
      pushUndo(); setPath(S.doc, path, v); if (path === 'fund') S.doc.prefillBudget = true;
      drawPaper(); changed(); return true;
    }
    const dt = t.closest('[data-dt]'); if (dt) { claimDateDialog(dt.dataset.dt); return true; }
    const c = t.closest('[data-cact]'); if (!c) return false;
    const [a, x] = c.dataset.cact.split(':'); const d = S.doc;
    if (a === 'dlg') claimDialog(x);
    else if (a === 'memoauto') setMemoAuto(true);
    else if (a === 'tg') { pushUndo(); d[x] = !d[x]; drawPaper(); changed(); }
    else if (a === 'addextra') { pushUndo(); (d.extras ||= []).push({ name: '', qty: '', unit: '', price: '', kind: 'use' }); drawPaper(); changed(); $(`#paper [data-p="extras.${d.extras.length - 1}.name"]`)?.focus(); }
    else if (a === 'rmextra') { const e = d.extras[+x]; if (cleanText(e?.name) && !confirm('ลบรายการนี้?')) return true; pushUndo(); d.extras.splice(+x, 1); drawPaper(); changed(); }
    else if (a === 'map') { fileIn.dataset.trip = x; fileIn.click(); }
    else if (a === 'unmap') { if (!confirm('เอาภาพแผนที่ออก?')) return true; pushUndo(); d.trips[+x].map = null; drawPaper(); changed(); }
    else if (a === 'adv' || a === 'advok') doAdvice(x, a === 'advok');
    else if (a === 'link') { pushUndo(); linkClaim(d, d.claims[+x]); drawPaper(); changed(); toast('อัปเดตใบเบิกจากการเดินทางแล้ว'); }
    else if (a === 'notesauto') { pushUndo(); d.claims[+x].notesAuto = true; drawPaper(); changed(); }
    else if (a === 'addnote') {
      const cl = d.claims[+x]; pushUndo(); CP.takeOverAuto(d, `claims.${x}.notes.0`);
      cl.notes = [...(cl.notes || []).filter((n, i, arr) => cleanText(n) || i < arr.length - 1), ''];
      while (cl.notes.length < 3) cl.notes.splice(cl.notes.length - 1, 0, '');
      drawPaper(); changed(); $(`#paper [data-p="claims.${x}.notes.${cl.notes.length - 1}"]`)?.focus();
    }
    return true;
  };
  paper.addEventListener('click', (e) => { if (S.mode === 'read') return; if (act(e.target)) e.preventDefault(); });
  paper.addEventListener('keydown', (e) => {
    if ((e.key === 'Enter' || e.key === ' ') && e.target.matches?.('[data-set], [data-dt], .cl-map')) { e.preventDefault(); if (S.mode !== 'read') act(e.target); }
  });
}
const getAt = (o, path) => path.split('.').reduce((x, k) => x?.[k], o);
function claimDateDialog(path) {
  const cur = getAt(S.doc, path) || '';
  dialog('เลือกวันที่', `<label class="field"><span>วันที่</span><input type="date" name="date" value="${esc(cur)}"></label>
    ${/^claims\.\d+\.departDate$/.test(path) ? '<label class="check"><input type="checkbox" name="same" checked> วันที่กลับเป็นวันเดียวกัน</label>' : ''}`, (f) => {
    pushUndo(); setPath(S.doc, path, f.date.value || '');
    if (f.same?.checked) setPath(S.doc, path.replace(/departDate$/, 'returnDate'), f.date.value || '');
    drawPaper(); changed();
  });
}
// หน้าต่างข้อมูลที่ไม่ได้อยู่บนกระดาษตรง ๆ (รายชื่อในการเดินทาง ทะเบียนรถ อัตรา ชุดเบิก) ใช้การ์ดเดิมของ claim-ui
function claimDialog(kind) {
  const title = { project: 'โครงการ งบประมาณ และอัตรา', trips: 'การเดินทาง', claims: 'ชุดเบิกค่าเดินทาง', signers: 'ผู้ลงความเห็นและผู้อนุมัติ' }[kind] || 'ข้อมูล';
  $('#sheet').innerHTML = `<div class="sheet-bg" id="sbg"></div><div class="sheet wide cdlg" role="dialog" aria-modal="true" aria-label="${esc(title)}" tabindex="-1">
    <div class="row between cdlg-h"><h3>${esc(title)}</h3><button class="btn primary small" type="button" id="sclose">เสร็จ</button></div><div id="cdlg" class="editor-cards"></div></div>`;
  const snap = JSON.stringify(S.doc); let dirty = false;
  const H = { doc: () => S.doc, people: S.people, norm, findPerson, changed: () => { dirty = true; changed(); }, pushUndo: () => {}, guard, confirm: (m) => confirm(m), go: (k) => { close(); claimDialog(k); } };
  drawClaimEditor($('#cdlg'), H, [kind]);
  const close = () => {
    $('#sheet').innerHTML = ''; document.removeEventListener('keydown', onKey);
    if (dirty || JSON.stringify(S.doc) !== snap) { S.undo.push(JSON.parse(snap)); if (S.undo.length > 30) S.undo.shift(); drawPaper(); changed(); }
  };
  const onKey = (e) => { if (e.key === 'Escape') close(); };
  document.addEventListener('keydown', onKey);
  $('#sclose').onclick = close; $('#sbg').onclick = close;
  $('.cdlg').focus();
}

// ---------- ผู้ช่วย AI (ขวา; มือถืออยู่ใต้ริบบอน) ----------
function aiPanelHtml(d) {
  const wide = window.matchMedia('(min-width: 901px)').matches;
  return `<div class="ai-box">
    <div class="ai-head"><b>ผู้ช่วย AI</b></div>
    <div class="doc-card"><span class="dc-ic" aria-hidden="true">▤</span><span><small>กำลังเปิดอยู่ · ${esc(TYPE_NAME[d.type])}</small><b id="dctitle">${esc(cleanText(d.subject) || '(ยังไม่มีเรื่อง)')}</b></span></div>
    <p class="hole-line" id="holeline"></p>
    <div class="row wrap hole-acts"><button class="btn primary small" id="fill">เติมช่องที่ขาด</button><button class="btn small" data-hole="1">ไปช่องถัดไป</button></div>
    <details class="ai-more"${wide ? ' open' : ''}><summary>บอก AI ให้แก้</summary>
      <div class="row"><input id="rev" placeholder="เช่น เปลี่ยนเป็นวันที่ 25 ธันวาคม เพิ่มเหตุผลเรื่องงบประมาณ" aria-label="บอก AI ให้แก้"><button class="btn primary" id="revgo">แก้</button></div>
      <div class="chips">
        <button class="chip-btn" data-q="ปรับภาษาให้เป็นทางการและสุภาพยิ่งขึ้นตามแบบหนังสือราชการ">ทางการขึ้น</button>
        <button class="chip-btn" data-q="ปรับให้กระชับขึ้น ตัดคำซ้ำ คงใจความสำคัญครบ">กระชับขึ้น</button>
        <button class="chip-btn" data-q="ขยายความเหตุผลและความจำเป็นให้ชัดเจนขึ้น โดยไม่เพิ่มข้อเท็จจริงใหม่">ขยายเหตุผล</button>
        ${S.undo.length ? '<button class="chip-btn undo" id="undo">↶ ย้อนกลับ</button>' : ''}
      </div></details>
    <p class="as-note">ร่างจาก AI · ตรวจก่อนใช้งานจริงเสมอ</p>
  </div>`;
}
function bindAi() {
  const root = $('#edai');
  $$('[data-hole]', root).forEach((b) => { b.onclick = () => jumpHole(+b.dataset.hole); });
  $('#fill').onclick = () => openFill();
  $('#revgo').onclick = guard(async (e) => revise($('#rev').value.trim(), e.currentTarget));
  $('#rev').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); $('#revgo').click(); } };
  $$('[data-q]', root).forEach((b) => { b.onclick = guard(async () => revise(b.dataset.q, b)); });
  const u = $('#undo'); if (u) u.onclick = doUndo;
}

function setPath(doc, path, v) {
  const k = path.split('.');
  if (path === 'signer.position') { doc.signer.position = lines(v); return; }
  if (/^groups\.\d+\.duties$/.test(path)) { doc.groups[+k[1]].duties = lines(v); return; }
  let o = doc;
  for (let i = 0; i < k.length - 1; i++) {
    const key = /^\d+$/.test(k[i]) ? +k[i] : k[i];
    if (o[key] === undefined) o[key] = [];
    o = o[key];
  }
  const last = k[k.length - 1];
  o[/^\d+$/.test(last) ? +last : last] = v;
}
// คืนค่าในออบเจกต์เดิม เพื่อให้การบันทึกที่กำลังทำอยู่ผูกกับเอกสารเดิม (กันเกิดเอกสารซ้ำ)
function doUndo() {
  const prev = S.undo.pop(); if (!prev) { toast('ยังไม่มีอะไรให้ย้อนกลับ'); return; }
  for (const k of Object.keys(S.doc)) Reflect.deleteProperty(S.doc, k);
  Object.assign(S.doc, prev); S.snapPushed = true; drawEditor(); changed(); toast('ย้อนกลับแล้ว');
}
// แสดงปุ่มย้อนกลับในกล่อง AI โดยไม่ต้องวาดหน้าใหม่
function showUndoChip() {
  const chips = $('.ai-box .chips'); if (!chips || $('#undo')) return;
  const b = document.createElement('button'); b.className = 'chip-btn undo'; b.id = 'undo'; b.type = 'button'; b.textContent = '↶ ย้อนกลับ';
  b.onclick = doUndo; chips.appendChild(b);
}
function pushUndo() { S.undo.push(JSON.parse(JSON.stringify(S.doc))); if (S.undo.length > 30) S.undo.shift(); showUndoChip(); }

// ---------- รายการย่อหน้า (เนื้อหา ย่อหน้าท้าย หน้าที่ของคณะ) ----------
function listArr(list) {
  const k = list.split('.');
  if (k.length === 1) return S.doc[list] || (S.doc[list] = []);
  const g = S.doc.groups[+k[1]]; return g.duties || (g.duties = []);
}
const isRichList = (list) => P.RICH_LIST.test(list);
function focusItem(list, i, a = 0, b = a) {
  const el = $(`#paper [data-p="${list}.${i}"]`) || $(`#paper [data-list="${list}"][data-i="${i}"]`);
  if (!el) return;
  if (el.isContentEditable) P.setCaret(el, a, b); else el.focus();
  el.scrollIntoView({ block: 'nearest' });
}
function splitItem(el) {
  const { list } = el.dataset; const i = +el.dataset.i; const arr = listArr(list);
  const [a, b] = P.splitAtCaret(el, isRichList(list));
  pushUndo(); arr[i] = a; arr.splice(i + 1, 0, b);
  drawPaper(); changed(); focusItem(list, i + 1, 0);
}
function mergeItem(el, dir) {
  const { list } = el.dataset; const i = +el.dataset.i; const arr = listArr(list); const rich = isRichList(list);
  const j = dir < 0 ? i - 1 : i + 1;
  if (j < 0 || j >= arr.length) {
    // ย่อหน้าว่างตัวเดียวของย่อหน้าท้าย/หน้าที่: ลบออกได้ (เนื้อหาต้องมีอย่างน้อย 1 ย่อหน้า)
    if (dir < 0 && !el.textContent.trim() && list !== 'paras' && arr.length) { pushUndo(); arr.splice(i, 1); drawPaper(); changed(); }
    return;
  }
  const other = arr[j];
  if (other === PAGE_BREAK) { pushUndo(); arr.splice(j, 1); drawPaper(); changed(); focusItem(list, dir < 0 ? i - 1 : i, dir < 0 ? 0 : P.plainOf(arr[i] ?? '').length); return; }
  if (isTable(other)) { focusItem(list, j); return; }
  const [first, second] = dir < 0 ? [other, arr[i] ?? ''] : [arr[i] ?? '', other];
  const off = (rich ? P.plainOf(first) : first).length;
  const lo = Math.min(i, j);
  pushUndo(); arr[lo] = rich ? P.joinMd(first, second) : first + second; arr.splice(lo + 1, 1);
  drawPaper(); changed(); focusItem(list, lo, off);
}
// เครื่องมือข้างย่อหน้า: ย้ายขึ้น/ลง/ลบ
function paraTool(act) {
  const c = S.curItem; if (!c) return;
  const arr = listArr(c.list); const i = c.i;
  if (act === 'x') {
    const v = arr[i];
    if (typeof v === 'string' && cleanText(v) && v !== PAGE_BREAK && !confirm('ลบย่อหน้านี้?')) return;
    pushUndo(); arr.splice(i, 1); if (c.list === 'paras' && !arr.length) arr.push('');
    S.curItem = null; drawPaper(); changed(); return;
  }
  const j = i + Number(act); if (j < 0 || j >= arr.length) return;
  pushUndo(); [arr[i], arr[j]] = [arr[j], arr[i]]; drawPaper(); changed(); focusItem(c.list, j);
}

// ---------- พฤติกรรมของกระดาษ ----------
function editableOf(n) { const el = n?.nodeType === 1 ? n : n?.parentElement; return el?.closest?.('#paper [data-p][contenteditable="true"], #paper [data-p][contenteditable="plaintext-only"]') || null; }
function bindPaper(paper) {
  paper.addEventListener('focusin', (e) => {
    const el = e.target.closest('[data-p][contenteditable], .p-block');
    if (!el) return;
    if (el.isContentEditable) { S.typingSnap = JSON.stringify(S.doc); S.snapPushed = false; }
    S.curItem = el.dataset.list ? { list: el.dataset.list, i: +el.dataset.i } : null;
    placeTools(el);
  });
  paper.addEventListener('focusout', () => { setTimeout(() => { if (!editableOf(document.activeElement) && !document.activeElement?.closest?.('.p-block')) { $('#ptools').hidden = true; $('#indtag') && ($('#indtag').hidden = true); } }, 150); });
  paper.addEventListener('input', (e) => {
    const el = e.target.closest('[data-p]'); if (!el || el.tagName === 'SELECT') return;
    if (!S.snapPushed && S.typingSnap) { S.undo.push(JSON.parse(S.typingSnap)); if (S.undo.length > 30) S.undo.shift(); S.snapPushed = true; showUndoChip(); }
    claimTake(el);
    P.unmarkStale(el);
    if (!el.textContent && el.innerHTML) el.innerHTML = '';
    setPath(S.doc, el.dataset.p, P.fieldValue(el));
    if (el.classList.contains('mname') || el.classList.contains('sname') || el.classList.contains('cname')) showSugg(el);
    changed();
    if (S.doc.type === 'claim') scheduleSync();
  });
  paper.addEventListener('keydown', (e) => {
    const el = editableOf(e.target); if (!el) return;
    if ((e.metaKey || e.ctrlKey) && /^[iI]$/.test(e.key)) { e.preventDefault(); return; }   // ไม่มีตัวเอียงในหนังสือราชการ
    if (!$('#sugg').hidden && /^(ArrowDown|ArrowUp|Enter|Escape)$/.test(e.key)) { suggKey(e); return; }
    const item = el.dataset.list !== undefined;
    if (item && /^(Enter|Backspace|Delete)$/.test(e.key)) claimTake(el);
    if (e.key === 'Enter' && !e.isComposing) {
      if (el.classList.contains('multi')) return;                    // ตำแหน่งผู้ลงนาม: ขึ้นบรรทัดใหม่ได้
      e.preventDefault();
      if (item) { splitItem(el); return; }
      const all = $$('#paper [data-p][contenteditable="true"], #paper [data-p][contenteditable="plaintext-only"]');
      all[all.indexOf(el) + 1]?.focus();
      return;
    }
    if (item && e.key === 'Backspace' && getSelection().isCollapsed && P.caretOffset(el) === 0) { e.preventDefault(); mergeItem(el, -1); return; }
    if (item && e.key === 'Delete' && P.atEnd(el)) { e.preventDefault(); mergeItem(el, 1); }
  });
  paper.addEventListener('paste', (e) => {
    const el = editableOf(e.target); if (!el) return;
    e.preventDefault();
    const text = cleanText((e.clipboardData || window.clipboardData)?.getData('text/plain') || '');
    if (!text) return;
    claimTake(el);
    const parts = text.split(/\n+/);
    if (el.dataset.list !== undefined && parts.length > 1) {          // วางหลายย่อหน้า: แยกเป็นย่อหน้าตามต้นฉบับ
      const { list } = el.dataset; const i = +el.dataset.i; const arr = listArr(list); const rich = isRichList(list);
      const [a, b] = P.splitAtCaret(el, rich);
      pushUndo(); arr.splice(i, 1, a + parts[0], ...parts.slice(1, -1), parts[parts.length - 1] + b);
      drawPaper(); changed(); focusItem(list, i + parts.length - 1, parts[parts.length - 1].length);
      return;
    }
    document.execCommand('insertText', false, el.classList.contains('multi') ? text : parts.join(' '));
  });
  paper.addEventListener('drop', (e) => { e.preventDefault(); });
  paper.addEventListener('focusout', justifySoon);
  paper.addEventListener('change', (e) => {
    const s = e.target.closest('select[data-p]'); if (!s) return;
    pushUndo(); setPath(S.doc, s.dataset.p, s.value); changed();
    if (S.doc.type === 'claim') scheduleSync();
  });
  paper.addEventListener('focusout', (e) => {
    const el = e.target;
    if (el.classList?.contains('mname')) {        // ชื่อตรงกับรายชื่อบุคลากร: ใช้ชื่อเต็มและเติมตำแหน่งที่ยังว่าง
      const p = findPerson(el.textContent); if (!p) return;
      const [, gi, , mi] = el.dataset.p.split('.'); const m = S.doc.groups[+gi].members[+mi];
      m.name = p.name; if (!cleanText(m.position)) m.position = p.tablePosition;
      el.textContent = p.name; const pos = el.closest('tr').querySelector('[data-p$=".position"]'); if (pos) pos.textContent = m.position;
      changed();
    }
  });
  paper.addEventListener('click', (e) => {
    const t = e.target;
    if (S.mode === 'read') return;
    if (t.closest('[data-date]')) return dateDialog();
    if (t.closest('[data-salute]')) return saluteDialog();
    if (t.closest('[data-mg-open]')) return marginDialog();
    const tb = t.closest('.p-tbl'); if (tb) return tableDialog(tb.dataset.list, +tb.dataset.i);
    const al = t.closest('[data-addlist]'); if (al) { pushUndo(); listArr(al.dataset.addlist).push(''); drawPaper(); changed(); focusItem(al.dataset.addlist, listArr(al.dataset.addlist).length - 1); return; }
    const ma = t.closest('[data-madd]'); if (ma) { const gi = +ma.dataset.madd; const g = S.doc.groups[gi]; pushUndo(); g.members.push({ name: '', position: '', role: isCommittee(g.title) ? 'กรรมการ' : '' }); drawPaper(); changed(); $(`#paper [data-p="groups.${gi}.members.${g.members.length - 1}.name"]`)?.focus(); return; }
    const mr = t.closest('[data-mrm]'); if (mr) { const [gi, mi] = mr.dataset.mrm.split('.').map(Number); const m = S.doc.groups[gi].members[mi]; if (cleanText(m?.name) && !confirm('ลบรายชื่อนี้?')) return; pushUndo(); S.doc.groups[gi].members.splice(mi, 1); drawPaper(); changed(); return; }
    if (t.closest('[data-gadd]')) { pushUndo(); S.doc.groups = S.doc.groups || []; S.doc.groups.push({ title: '', members: [], duties: [] }); drawPaper(); changed(); $(`#paper [data-p="groups.${S.doc.groups.length - 1}.title"]`)?.focus(); return; }
    const gm = t.closest('[data-gmv]'); if (gm) { const [gi, dir] = gm.dataset.gmv.split(':').map(Number); const a = S.doc.groups; const j = gi + dir; if (j < 0 || j >= a.length) return; pushUndo(); [a[gi], a[j]] = [a[j], a[gi]]; drawPaper(); changed(); return; }
    const gr = t.closest('[data-grm]'); if (gr) { if (!confirm('ลบคณะนี้ทั้งชุด?')) return; pushUndo(); S.doc.groups.splice(+gr.dataset.grm, 1); drawPaper(); changed(); return; }
    // แตะช่องรอกรอก "..." = เลือกทั้งช่องไว้พิมพ์ทับ
    const mk = t.closest('mark.hole');
    if (mk && getSelection().isCollapsed) { const r = document.createRange(); r.selectNodeContents(mk); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }
  });
  paper.addEventListener('keydown', (e) => {   // ตาราง/ขึ้นหน้าใหม่ที่เลือกอยู่
    const b = e.target.closest?.('.p-block'); if (!b || S.mode === 'read') return;
    if (e.key === 'Enter' && b.classList.contains('p-tbl')) { e.preventDefault(); tableDialog(b.dataset.list, +b.dataset.i); }
    if (e.key === 'Backspace' || e.key === 'Delete') { e.preventDefault(); S.curItem = { list: b.dataset.list, i: +b.dataset.i }; paraTool('x'); }
  });
}
// วางเครื่องมือย่อหน้าไว้ที่ขอบซ้ายของย่อหน้าที่เลือก + ป้ายระยะเยื้อง
function placeTools(el) {
  const pt = $('#ptools'); const paper = $('#paper'); if (!paper || S.mode === 'read') return;
  if (!el.dataset.list) { pt.hidden = true; $('#indtag').hidden = true; return; }
  const z = zoomOf(); const pr = paper.getBoundingClientRect(); const r = el.getBoundingClientRect();
  pt.hidden = false;
  pt.style.top = `${r.top + window.scrollY}px`;
  pt.style.left = `${Math.max(4, pr.left + window.scrollX + 4 * z)}px`;
  const ind = $('#indtag');
  if (el.classList.contains('p-para') || el.classList.contains('p-duty')) { ind.hidden = false; ind.style.top = `${(r.top - pr.top) / z - 18}px`; } else ind.hidden = true;
}
function hideFloat() { ['ftb', 'ptools', 'sugg'].forEach((k) => { const el = $(`#${k}`); if (el) el.hidden = true; }); }

// ---------- รายชื่อแนะนำ (ชื่อผู้ลงนาม ชื่อในคณะ) ----------
function showSugg(el) {
  const box = $('#sugg'); const q = norm(el.textContent);
  const list = q ? S.people.filter((p) => norm(p.name).includes(q) && norm(p.name) !== q).slice(0, 6) : [];
  if (!list.length) { box.hidden = true; return; }
  const r = el.getBoundingClientRect();
  box.innerHTML = list.map((p, i) => `<button type="button" role="option" data-si="${S.people.indexOf(p)}" class="${i === 0 ? 'on' : ''}">${esc(p.name)}<small>${esc(el.classList.contains('sname') ? p.signPosition : p.tablePosition)}</small></button>`).join('');
  box.style.top = `${r.bottom + window.scrollY + 4}px`; box.style.left = `${Math.max(6, r.left + window.scrollX)}px`;
  box.hidden = false; S.suggFor = el;
  $$('button', box).forEach((b) => {
    b.addEventListener('pointerdown', (e) => e.preventDefault());
    b.onclick = () => pickSugg(S.people[+b.dataset.si]);
  });
}
function pickSugg(p) {
  const el = S.suggFor; $('#sugg').hidden = true; if (!el || !p) return;
  pushUndo();
  if (el.classList.contains('sname')) { S.doc.signer = { name: p.name, position: [p.signPosition] }; }
  else if (el.classList.contains('cname')) {
    setPath(S.doc, el.dataset.p, p.name);
    const pp = el.dataset.pos; const cur = pp && pp.split('.').reduce((o, k) => o?.[k], S.doc);
    if (pp && !cleanText(cur)) setPath(S.doc, pp, /^signers\./.test(pp) ? p.signPosition : p.tablePosition);
  }
  else { const [, gi, , mi] = el.dataset.p.split('.'); const m = S.doc.groups[+gi].members[+mi]; m.name = p.name; if (!cleanText(m.position)) m.position = p.tablePosition; }
  drawPaper(); changed();
}
function suggKey(e) {
  const bs = $$('#sugg button'); let i = bs.findIndex((b) => b.classList.contains('on'));
  if (e.key === 'Escape') { $('#sugg').hidden = true; e.preventDefault(); return; }
  if (e.key === 'Enter') { e.preventDefault(); pickSugg(S.people[+bs[Math.max(0, i)].dataset.si]); return; }
  e.preventDefault(); i = (i + (e.key === 'ArrowDown' ? 1 : -1) + bs.length) % bs.length;
  bs.forEach((b, k) => b.classList.toggle('on', k === i));
}

// ---------- จำส่วนที่เลือกไว้ (กดปุ่มแล้วโฟกัสหลุด โดยเฉพาะ iPhone) + แถบรูปแบบลอย ----------
document.addEventListener('selectionchange', () => {
  if (S.view !== 'editor' || !$('#paper')) return;
  const sel = getSelection(); if (!sel.rangeCount) return;
  const r = sel.getRangeAt(0); const el = editableOf(r.startContainer);
  if (el && el.contains(r.endContainer)) { S.range = r.cloneRange(); S.rangeEl = el; }
  placeFtb();
});
function placeFtb() {
  const ftb = $('#ftb'); if (!ftb) return;
  const sel = getSelection(); const r = sel.rangeCount ? sel.getRangeAt(0) : null;
  const el = r && editableOf(r.startContainer);
  if (!r || r.collapsed || !el || !el.matches('.p-para') || S.mode === 'read') { ftb.hidden = true; return; }
  const rc = r.getBoundingClientRect(); if (!rc.width && !rc.height) { ftb.hidden = true; return; }
  ftb.hidden = false;
  const touch = window.matchMedia('(pointer: coarse)').matches;   // iPhone: เมนูของระบบอยู่ด้านบน จึงวางแถบไว้ใต้ข้อความ
  const h = ftb.offsetHeight; const w = ftb.offsetWidth;
  let top = touch ? rc.bottom + 10 : rc.top - h - 8; if (top < 60) top = rc.bottom + 10;
  ftb.style.top = `${top + window.scrollY}px`;
  ftb.style.left = `${Math.min(window.innerWidth - w - 6, Math.max(6, rc.left + rc.width / 2 - w / 2)) + window.scrollX}px`;
}
// คืนส่วนที่เลือกไว้ล่าสุดให้ช่องเดิม แล้วคืนช่องนั้น
function restoreSel() {
  const el = S.rangeEl;
  if (!el || !el.isConnected || !S.range || !el.contains(S.range.startContainer)) return null;
  const sel = getSelection();
  if (!(sel.rangeCount && el.contains(sel.getRangeAt(0).startContainer))) { el.focus({ preventScroll: true }); sel.removeAllRanges(); sel.addRange(S.range); }
  return el;
}
function fmt(cmd) {
  const el = restoreSel();
  if (!el) { toast('เลือกข้อความในเนื้อหาก่อน'); return; }
  if (!el.matches('.p-para')) { toast('ตัวหนา/ขีดเส้นใต้ ใช้ได้ในเนื้อหาและย่อหน้าท้ายเท่านั้น'); return; }
  const sel = getSelection();
  if (cmd === 'removeFormat' && sel.isCollapsed) { const r = document.createRange(); r.selectNodeContents(el); sel.removeAllRanges(); sel.addRange(r); }
  try { document.execCommand('styleWithCSS', false, false); } catch { /* เบราว์เซอร์ไม่รองรับ */ }
  document.execCommand(cmd, false, null);
  placeFtb();
}
function insertText(txt) {
  const el = restoreSel();
  if (!el) { toast('แตะในช่องข้อความที่ต้องการก่อน'); return; }
  document.execCommand('insertText', false, el.classList.contains('multi') ? txt : txt.replace(/\n/g, ' '));
}
// เพิ่มย่อหน้าพิเศษ (ตาราง/ขึ้นหน้าใหม่) ต่อจากย่อหน้าที่เลือก (ถ้าไม่ได้เลือก ต่อท้ายเนื้อหา)
function insertPara(text) {
  const c = S.curItem && isRichList(S.curItem.list) ? S.curItem : null;
  const list = c ? c.list : 'paras'; const arr = listArr(list);
  const at = c ? c.i + 1 : arr.length;
  pushUndo(); arr.splice(at, 0, text); drawPaper(); changed();
  focusItem(list, at);
}

// ---------- ซูม โหมด ไม้บรรทัด สถิติ ----------
const CM = 37.795;
function zoomOf() { return Number($('#zoomer')?.style.zoom) || 1; }
// กระจายแบบไทยในหน้าแก้ไข: เว้นย่อหน้าที่กำลังพิมพ์ (จัดใหม่เมื่อออกจากช่อง) และทำเฉพาะย่อหน้าที่เปลี่ยน
let justTimer;
const justifySoon = () => { clearTimeout(justTimer); justTimer = setTimeout(justifyPaper, 400); };
function justifyPaper() {
  const act = document.activeElement;
  $$('#paper .p-para, #paper .p-duty, #paper .just').forEach((el) => {
    if (el === act || el.contains(act)) return;
    const key = `${el.offsetWidth}|${el.innerHTML}`; if (el.justKey === key) return;
    const keep = S.range && el.contains(S.range.startContainer) && el.contains(S.range.endContainer);
    const at = (n, o) => { const r = document.createRange(); r.selectNodeContents(el); r.setEnd(n, o); return r.toString().length; };
    const pos = keep ? [at(S.range.startContainer, S.range.startOffset), at(S.range.endContainer, S.range.endOffset)] : null;
    thaiJustify(el);
    if (pos) S.range = P.textRange(el, ...pos);                 // ตำแหน่งที่เลือกไว้ก่อนกดปุ่มบนริบบอนยังใช้ได้
    el.justKey = `${el.offsetWidth}|${el.innerHTML}`;
  });
}
document.fonts?.ready.then(() => { $$('#paper .p-para, #paper .p-duty, #paper .just').forEach((el) => { el.justKey = ''; }); justifyPaper(); });
function fitPaper() {
  const z = $('#zoomer'); const desk = $('#desk'); if (!z || !desk) return;
  let k = S.pz;
  if (!k) { const need = (21 + (S.ruler === false ? 0 : 0.7)) * CM + 24; k = Math.min(1, Math.max(0.3, (desk.clientWidth - 8) / need)); }
  z.style.zoom = String(k);
  const pct = Math.round(k * 100);
  const zl = $('#zlabel'); if (zl) zl.textContent = `${pct}%`;
  const zr = $('#zr'); if (zr) zr.value = String(pct);
  const rz = $('#rzlabel'); if (rz) rz.textContent = S.pz ? `${pct}%` : 'พอดี';
}
function bindZoom(root) {
  $$('[data-zoom]', root).forEach((b) => {
    b.onclick = () => {
      const k = +b.dataset.zoom;
      S.pz = k ? Math.min(2, Math.max(0.3, Math.round((zoomOf() + k * 0.1) * 10) / 10)) : null;
      fitPaper();
    };
  });
  const zr = $('#zr', root); if (zr) zr.oninput = () => { S.pz = Number(zr.value) / 100; fitPaper(); };
}
function bindModes(root) {
  $$('[data-mode]', root).forEach((b) => {
    b.onclick = () => {
      S.mode = b.dataset.mode; $('#ed2').dataset.mode = S.mode;
      $$('[data-mode]').forEach((x) => x.setAttribute('aria-pressed', x.dataset.mode === S.mode));
      drawPaper();
    };
  });
}
// จำนวนหน้า (ประมาณจากความสูงของเนื้อหา + ขึ้นหน้าใหม่) และจำนวนคำ
let statTimer = null;
function paperStats() {
  const body = $('#pgbody'); const paper = $('#paper'); if (!body || !paper) return;
  const m = marginsOf(S.doc); const printable = (29.7 - m.top - m.bottom) * CM;
  const blocks = [];
  const walk = (n) => { for (const c of n.children) { if (c.classList.contains('p-list') || c.classList.contains('p-group')) walk(c); else if (c.offsetParent !== null || c.tagName === 'IMG') blocks.push(c); } };
  walk(body);
  const top0 = body.getBoundingClientRect().top; const z = zoomOf();
  let start = 0; let pages = 1; const breaks = [];
  for (const b of blocks) {
    const r = b.getBoundingClientRect(); const y = (r.top - top0) / z; const h = r.height / z;
    if (b.classList.contains('p-pb')) { pages++; start = y + h; breaks.push(y + h); continue; }
    if (y + h - start > printable && y > start) { pages++; start = y; breaks.push(y); }
  }
  paper.style.setProperty('--pages', pages);
  $('#pgbreaks').innerHTML = breaks.map((y, i) => `<div class="pgbreak" style="top:calc(var(--cm)*var(--mt) + ${y}px)"><span>ประมาณขึ้นหน้า ${toThai(i + 2)}</span></div>`).join('');
  const d = S.doc;
  const words = P.countWords([d.dept, d.no, d.subject, d.to, d.org, ...(d.paras || []).filter((p) => p !== PAGE_BREAK), ...(d.closing || []),
    ...(d.groups || []).flatMap((g) => [g.title, ...(g.members || []).flatMap((x) => [x.name, x.position, x.role]), ...(g.duties || [])]),
    d.signer?.name, ...(d.signer?.position || [])].filter(Boolean).join(' '));
  const sp = $('#sbpage'); if (sp) sp.textContent = pages > 1 ? `ประมาณ ${pages} หน้า` : '1 หน้า';
  const sw = $('#sbwords'); if (sw) sw.textContent = `${words.toLocaleString('th-TH')} คำ`;
}
const toThai = (n) => String(n).replace(/[0-9]/g, (c) => '๐๑๒๓๔๕๖๗๘๙'[c]);

// ------------------------------------------------------------------ ริบบอน 5 แท็บ (บันทึกข้อความ/คำสั่ง)
const NB_GROUP = (g, b) => g('ตัดบรรทัด', b('id="rbnb"', '⇥', 'ตรวจคำขาด', 'หากลุ่มคำที่อาจถูกตัดคนละบรรทัดใน Word') + b('id="rbnbsel"', '⊂⊃', 'ห้ามตัดที่เลือก', 'ลากเลือกคำบนกระดาษ แล้วกดเพื่อไม่ให้แยกบรรทัด'));
const bindNb = () => { $('#rbnb').onclick = () => nbDialog(); $('#rbnbsel').onclick = () => nbSelected(); };
const RTABS = [['gov', 'หนังสือราชการ'], ['home', 'หน้าแรก'], ['insert', 'แทรก'], ['layout', 'เค้าโครง'], ['view', 'มุมมอง']];
const SYMBOLS = ['☐', '☑', '✓', '•', '๏', '–', '“', '”', '°', '×', '÷', '±', '฿', 'ฯ', 'ๆ', '※'];
function ribbonHtml(d) {
  const t = S.rtab || 'gov';
  const m = marginsOf(d);
  const isMemo = d.type === 'memo';
  const g = (label, inner) => `<span class="rb-group">${inner}<small>${label}</small></span>`;
  const b = (attrs, ic, label, title = '') => `<button class="rb" type="button" ${attrs} ${title ? `title="${esc(title)}"` : ''}><i aria-hidden="true">${ic}</i><span>${label}</span></button>`;
  const panel = (k, inner) => `<div class="rb-panel" data-panel="${k}" ${t === k ? '' : 'hidden'}>${inner}</div>`;
  return `<div class="ribbon" role="toolbar" aria-label="ริบบอนเครื่องมือ">
    <div class="rb-tabs" role="tablist">${RTABS.map(([k, n]) => `<button role="tab" type="button" data-rtab="${k}" aria-selected="${t === k}" class="${t === k ? 'on' : ''}">${n}</button>`).join('')}</div>
    ${panel('gov', g('ช่วยกรอก', b('data-wiz="1"', '🪄', 'ตัวช่วยกรอก', 'ถามทีละเรื่องแล้วกรอกให้')) + g('หัวหนังสือ', b('id="rbgaruda"', '🦅', 'ครุฑ', 'แสดง/ไม่แสดงตราครุฑ') + (isMemo ? b('id="rbsalute"', '✉', 'เรียน', 'คำขึ้นต้นและผู้รับ') : '') + b('id="rbno"', '#', 'เลขที่หนังสือ', 'รหัสส่วนราชการและเลขที่หนังสือ'))
      + g('ช่องรอกรอก', b('data-hole="-1"', '‹', 'ก่อนหน้า', 'ไปช่องรอกรอกก่อนหน้า') + b('data-hole="1"', '›', 'ถัดไป', 'ไปช่องรอกรอกถัดไป'))
      + g('ตัวเลข', b(`id="thdig" aria-pressed="${d.thaiDigits !== false}"`, '๑', 'เลขไทย', 'ใช้เลขไทยทั้งฉบับ'))
      + g('ตรวจ', b('id="rbcheck"', '✓', 'ตรวจ', 'ตรวจรูปแบบตามระเบียบ') + b('id="fixall"', '✦', 'แก้ทั้งหมด', 'แก้จุดที่ระบบแก้ให้ได้ทั้งหมด'))
      + NB_GROUP(g, b))}
    ${panel('home', g('รูปแบบตัวอักษร', b('data-fmt="bold"', '<b>B</b>', 'ตัวหนา', 'ตัวหนา: เลือกข้อความแล้วกด') + b('data-fmt="underline"', '<u>U</u>', 'ขีดเส้นใต้', 'ขีดเส้นใต้: เลือกข้อความแล้วกด') + b('data-fmt="removeFormat"', '⌫', 'ล้างรูปแบบ', 'เอาตัวหนา/ขีดเส้นใต้ออก (ไม่เลือก = ทั้งย่อหน้า)'))
      + g('แก้ไข', b('id="rbundo"', '↶', 'ย้อนกลับ', 'ย้อนการแก้ล่าสุด'))
      + '<span class="rb-hint">เลือกข้อความในเนื้อหา จะมีแถบตัวหนา/ขีดเส้นใต้ขึ้นมาให้</span>')}
    ${panel('insert', g('ย่อหน้า', b('id="instable"', '▦', 'ตาราง', 'แทรกตารางต่อจากย่อหน้าที่เลือก') + b('id="inspb"', '⤓', 'ขึ้นหน้าใหม่', 'บังคับขึ้นหน้าใหม่ต่อจากย่อหน้าที่เลือก'))
      + g('ข้อความ', `<select id="inssym" class="rb-sel" aria-label="แทรกสัญลักษณ์"><option value="">Ω สัญลักษณ์</option>${SYMBOLS.map((x) => `<option>${x}</option>`).join('')}</select>`
        + b('id="insdate"', '📅', 'วันที่วันนี้', 'แทรกวันที่วันนี้ตรงเคอร์เซอร์') + b('id="inshole"', '…', 'ช่องกรอก', 'แทรกจุด ... ไว้เติมภายหลัง'))
      + g('หัว/ท้ายกระดาษ', b(`id="inshead" aria-pressed="${!!cleanText(d.header?.text)}"`, '▔', 'หัวกระดาษ', 'ข้อความบนหัวกระดาษทุกหน้า') + b(`id="insfoot" aria-pressed="${!!cleanText(d.footer?.text)}"`, '▁', 'ท้ายกระดาษ', 'ข้อความท้ายกระดาษทุกหน้า')))}
    ${panel('layout', g('ขอบกระดาษ (ซม.)', ['top', 'bottom', 'left', 'right'].map((k) => `<label class="rb-num"><span>${{ top: 'บน', bottom: 'ล่าง', left: 'ซ้าย', right: 'ขวา' }[k]}</span><input type="number" inputmode="decimal" step="0.5" min="0.5" max="6" data-mg="${k}" value="${m[k]}"></label>`).join('')
        + b('id="mgreset"', '↺', 'ตามระเบียบ', `คืนค่าขอบตามแม่แบบ: บน ${MARGIN_DEFAULT.top} ล่าง ${MARGIN_DEFAULT.bottom} ซ้าย ${MARGIN_DEFAULT.left} ขวา ${MARGIN_DEFAULT.right}`))
      + g('พื้นหลังหน้า', b(`id="rbwm" aria-pressed="${!!cleanText(d.watermark)}"`, '◌', 'ลายน้ำ', 'ข้อความจาง ๆ กลางหน้า เช่น ร่าง สำเนา'))
      + '<span class="rb-hint">กระดาษ A4 แนวตั้งตามระเบียบงานสารบรรณ</span>')}
    ${panel('view', g('โหมด', MODES.map(([k, n]) => b(`data-mode="${k}" aria-pressed="${S.mode === k}"`, { read: '👁', type: '✎', focus: '◎' }[k], n)).join(''))
      + g('แสดง', b(`id="rbruler" aria-pressed="${S.ruler !== false}"`, '📏', 'ไม้บรรทัด', 'แสดง/ซ่อนไม้บรรทัดและป้ายระยะ'))
      + g('ซูม', b('data-zoom="-1"', '−', 'ย่อ') + `<span class="rb-zoom" id="rzlabel">${S.pz ? `${Math.round(S.pz * 100)}%` : 'พอดี'}</span>` + b('data-zoom="1"', '+', 'ขยาย') + b('data-zoom="0"', '⤢', 'พอดีจอ'))
      + g('ไฟล์', b('id="rbpreview"', '🗎', 'ตัวอย่างไฟล์ Word', 'ดูหน้าตาจากไฟล์ Word จริง รวมการขึ้นหน้าใหม่')))}
  </div>`;
}
function bindRibbon(root) {
  $$('.ribbon button', root).forEach((el) => el.addEventListener('mousedown', (e) => e.preventDefault()));
  $$('[data-wiz]', root).forEach((el) => { el.onclick = startWizard; });
  $$('[data-rtab]', root).forEach((b) => {
    b.onclick = () => {
      S.rtab = b.dataset.rtab;
      $$('[data-rtab]', root).forEach((x) => { x.classList.toggle('on', x === b); x.setAttribute('aria-selected', x === b); });
      $$('[data-panel]', root).forEach((p) => { p.hidden = p.dataset.panel !== S.rtab; });
    };
  });
  $$('[data-hole]', root).forEach((b) => { b.onclick = () => jumpHole(+b.dataset.hole); });
  $('#rbgaruda').onclick = () => garudaDialog();
  const sal = $('#rbsalute'); if (sal) sal.onclick = () => saluteDialog();
  $('#rbno').onclick = () => noDialog();
  $('#thdig').onclick = () => { pushUndo(); S.doc.thaiDigits = S.doc.thaiDigits === false; drawPaper(); changed(); toast(S.doc.thaiDigits ? 'ใช้เลขไทยทั้งฉบับ' : 'ใช้เลขอารบิก'); };
  $('#rbcheck').onclick = () => openCheck();
  $('#fixall').onclick = () => fixAll();
  bindNb();
  $$('[data-fmt]', root).forEach((b) => { b.onclick = () => fmt(b.dataset.fmt); });
  $('#rbundo').onclick = doUndo;
  $('#instable').onclick = () => tableSheet();
  $('#inspb').onclick = () => insertPara(PAGE_BREAK);
  $('#inssym').onchange = (e) => { const v = e.target.value; e.target.value = ''; if (v) insertText(v); };
  $('#insdate').onclick = () => insertText(memoDate(todayISO(), 'full'));
  $('#inshole').onclick = () => insertText('...');
  $('#inshead').onclick = () => hfDialog('header');
  $('#insfoot').onclick = () => hfDialog('footer');
  $$('[data-mg]', root).forEach((el) => { el.onchange = () => { if (setMargin(el.dataset.mg, Number(el.value))) drawPaper(); else el.value = marginsOf(S.doc)[el.dataset.mg]; }; });
  $('#mgreset').onclick = () => { pushUndo(); delete S.doc.margins; drawPaper(); changed(); toast('ใช้ขอบกระดาษตามระเบียบแล้ว'); };
  $('#rbwm').onclick = () => watermarkDialog();
  bindModes(root); bindZoom(root);
  $('#rbruler').onclick = () => { S.ruler = S.ruler === false; $('#ed2').toggleAttribute('data-noruler', S.ruler === false); drawPaper(); };
  $('#rbpreview').onclick = () => wordPreview();
}
function setMargin(k, v) {
  if (!Number.isFinite(v) || v < 0.5 || v > 6) { toast('ระยะขอบต้องอยู่ระหว่าง 0.5–6 ซม.'); return false; }
  const m = { ...marginsOf(S.doc), [k]: v };
  if (m.left + m.right > MARGIN_LR_MAX) { toast(`ขอบซ้าย+ขวา รวมกันได้ไม่เกิน ${MARGIN_LR_MAX} ซม.`); return false; }
  pushUndo();
  if (Object.keys(MARGIN_DEFAULT).every((x) => m[x] === MARGIN_DEFAULT[x])) delete S.doc.margins; else S.doc.margins = m;
  changed(); return true;
}

// ---------- หน้าต่างย่อย ----------
function dialog(title, body, onOk, okLabel = 'ตกลง') {
  $('#sheet').innerHTML = `<div class="sheet-bg" id="sbg"></div><form class="sheet dlg" role="dialog" aria-modal="true" aria-label="${esc(title)}" tabindex="-1" id="dlg">
    <h3>${esc(title)}</h3>${body}
    <div class="row dlg-acts"><button type="button" class="btn ghost" id="sclose">ยกเลิก</button><button class="btn primary" id="dok">${esc(okLabel)}</button></div></form>`;
  const close = () => { $('#sheet').innerHTML = ''; document.removeEventListener('keydown', onKey); };
  const onKey = (e) => { if (e.key === 'Escape') close(); };
  document.addEventListener('keydown', onKey);
  $('#sclose').onclick = close; $('#sbg').onclick = close;
  $('#dlg').onsubmit = (e) => { e.preventDefault(); if (onOk($('#dlg')) !== false) close(); };
  ($('#dlg input:not([type=radio]):not([type=checkbox]), #dlg select, #dlg textarea') || $('#dlg')).focus();
}
function dateDialog() {
  const d = S.doc;
  dialog(d.type === 'order' ? 'วันที่สั่ง' : 'วันที่', `<label class="field"><span>วันที่</span><input type="date" name="date" value="${esc(d.date)}"></label>
    <label class="field"><span>รูปแบบ</span><select name="mode"><option value="full" ${d.dateMode !== 'month' ? 'selected' : ''}>ระบุวันที่เต็ม</option><option value="month" ${d.dateMode === 'month' ? 'selected' : ''}>เว้นช่องวันที่ไว้เขียนเอง</option></select></label>`, (f) => {
    pushUndo(); d.date = f.date.value || todayISO(); d.dateMode = f.mode.value; drawPaper(); changed();
  });
}
function saluteDialog() {
  const d = S.doc; if (d.type === 'order') return;
  dialog('คำขึ้นต้น / ผู้รับ', `<label class="field"><span>คำขึ้นต้น</span><select name="sal">${SALUTES.map((x) => `<option ${x === (d.salute || 'เรียน') ? 'selected' : ''}>${x}</option>`).join('')}</select></label>
    <label class="field"><span>ผู้รับ (เช่น ผู้อำนวยการโรงเรียน...)</span><input name="to" value="${esc(d.to)}" list="dlgppl"></label>
    <datalist id="dlgppl"><option value="ผู้อำนวยการ${esc(S.ctx.school)}"></datalist>
    <p class="muted small">ระเบียบงานสารบรรณ: เรียน = ทั่วไป · เสนอ = ผู้บังคับบัญชาภายในหน่วยงาน (บางแห่ง) · กราบเรียน = บุคคลสำคัญตามระเบียบ</p>`, (f) => {
    pushUndo(); d.salute = f.sal.value === 'เรียน' ? undefined : f.sal.value; d.to = cleanText(f.to.value).replace(/^(กราบเรียน|เรียน|เสนอ)\s*/, ''); drawPaper(); changed();
  });
}
function garudaDialog() {
  const d = S.doc; const cm = P.GARUDA_CM[d.type];
  dialog('ตราครุฑ', `<label class="check"><input type="radio" name="g" value="1" ${d.garuda !== false ? 'checked' : ''}> แสดงตราครุฑ (${esc(TYPE_NAME[d.type])} สูง ${toThai(cm.toFixed(1))} ซม.)</label><br>
    <label class="check"><input type="radio" name="g" value="0" ${d.garuda === false ? 'checked' : ''}> ไม่แสดง (เช่น พิมพ์ลงกระดาษที่มีตราครุฑอยู่แล้ว)</label>
    <p class="muted small">ขนาดและตำแหน่งตามแบบหนังสือในระเบียบงานสารบรรณ</p>`, (f) => {
    pushUndo(); if (f.g.value === '0') d.garuda = false; else delete d.garuda; drawPaper(); changed();
  });
}
function noDialog() {
  const d = S.doc;
  if (d.type === 'order') {
    const [num0, y0] = String(d.no || '').split('/');
    dialog('เลขที่คำสั่ง', `<div class="grid2"><label class="field"><span>เลขที่ (เว้นว่างได้)</span><input name="num" inputmode="numeric" value="${esc(cleanText(num0))}"></label>
      <label class="field"><span>ปี พ.ศ.</span><input name="y" inputmode="numeric" value="${esc(cleanText(y0) || beYear(d.date))}"></label></div>
      <p class="muted small">เว้นเลขที่ว่างไว้ ระบบจะเว้นช่องให้เขียนเลขภายหลัง</p>`, (f) => {
      pushUndo(); const n = cleanText(f.num.value); d.no = n ? `${n}/${cleanText(f.y.value) || beYear(d.date)}` : ''; drawPaper(); changed();
    });
    return;
  }
  const cur = String(d.no || ''); const k = cur.indexOf('/');
  let code = k >= 0 ? cur.slice(0, k) : cur; let rest = k >= 0 ? cur.slice(k + 1) : '';
  if (!cleanText(code)) { try { code = localStorage.getItem('wl-doc-code') || ''; } catch { /* ไม่มีที่เก็บ */ } }
  const circ = /^ว\s*/.test(rest); rest = rest.replace(/^ว\s*/, '');
  dialog('เลขที่หนังสือ', `<label class="field"><span>รหัสส่วนราชการ (เช่น ศธ 04159.0526)</span><input name="code" value="${esc(code)}"></label>
    <label class="field"><span>เลขที่หนังสือ (เว้นว่างได้ ไว้เขียนเลขภายหลัง)</span><input name="num" inputmode="numeric" value="${esc(rest)}"></label>
    <label class="check"><input type="checkbox" name="circ" ${circ ? 'checked' : ''}> หนังสือเวียน (ใส่ ว หน้าเลขที่)</label>`, (f) => {
    const c = cleanText(f.code.value); const n = cleanText(f.num.value);
    try { if (c) localStorage.setItem('wl-doc-code', c); } catch { /* ไม่มีที่เก็บ */ }
    pushUndo(); d.no = c ? `${c}/${f.circ.checked ? `ว ${n}` : n}`.replace(/\/ว $/, '/ว ') : n; drawPaper(); changed();
  });
}
function hfDialog(kind) {
  const d = S.doc; const o = d[kind] || {}; const name = kind === 'header' ? 'หัวกระดาษ' : 'ท้ายกระดาษ';
  dialog(name, `<label class="field"><span>ข้อความ${name} (เว้นว่าง = ไม่มี)</span><input name="t" value="${esc(o.text || '')}" placeholder="${kind === 'header' ? 'เช่น ด่วนที่สุด' : 'เช่น งานสารบรรณ โทร. ...'}"></label>
    <label class="field"><span>จัดตำแหน่ง</span><select name="a">${[['left', 'ชิดซ้าย'], ['center', 'กึ่งกลาง'], ['right', 'ชิดขวา']].map(([k, n]) => `<option value="${k}" ${(o.align || (kind === 'header' ? 'right' : 'center')) === k ? 'selected' : ''}>${n}</option>`).join('')}</select></label>
    <p class="muted small">แสดงทุกหน้าในไฟล์ Word${kind === 'header' ? ' (หน้า ๒ เป็นต้นไปอยู่ใต้เลขหน้า)' : ''}</p>`, (f) => {
    pushUndo(); const t = cleanText(f.t.value); if (t) d[kind] = { text: t, align: f.a.value }; else delete d[kind]; drawPaper(); changed();
  });
}
function watermarkDialog() {
  const d = S.doc; const PRE = ['ร่าง', 'สำเนา', 'ลับ', 'ด่วนที่สุด'];
  const cur = cleanText(d.watermark);
  dialog('ลายน้ำ', `<label class="field"><span>ลายน้ำ</span><select name="p"><option value="">ไม่มี</option>${PRE.map((x) => `<option ${x === cur ? 'selected' : ''}>${x}</option>`).join('')}<option value="*" ${cur && !PRE.includes(cur) ? 'selected' : ''}>พิมพ์เอง</option></select></label>
    <label class="field"><span>ข้อความ (เมื่อเลือกพิมพ์เอง)</span><input name="t" maxlength="30" value="${esc(cur && !PRE.includes(cur) ? cur : '')}"></label>
    <p class="muted small">ข้อความสีเทาจาง เอียงกลางหน้า อยู่หลังเนื้อหา · หนังสือฉบับจริงที่ส่งออกไม่ควรมีลายน้ำ</p>`, (f) => {
    const v = f.p.value === '*' ? cleanText(f.t.value) : f.p.value;
    pushUndo(); if (v) d.watermark = v; else delete d.watermark; drawPaper(); changed();
  });
}
function marginDialog() {
  const m = marginsOf(S.doc);
  dialog('ขอบกระดาษ (ซม.)', `<div class="grid2">${['top', 'bottom', 'left', 'right'].map((k) => `<label class="field"><span>${{ top: 'ขอบบน', bottom: 'ขอบล่าง', left: 'ขอบซ้าย', right: 'ขอบขวา' }[k]}</span><input type="number" step="0.5" min="0.5" max="6" inputmode="decimal" name="${k}" value="${m[k]}"></label>`).join('')}</div>
    <label class="check"><input type="checkbox" name="std"> ใช้ขอบตามระเบียบ (บน ${MARGIN_DEFAULT.top} ล่าง ${MARGIN_DEFAULT.bottom} ซ้าย ${MARGIN_DEFAULT.left} ขวา ${MARGIN_DEFAULT.right})</label>`, (f) => {
    if (f.std.checked) { pushUndo(); delete S.doc.margins; drawPaper(); changed(); return true; }
    const v = Object.fromEntries(['top', 'bottom', 'left', 'right'].map((k) => [k, Number(f[k].value)]));
    if (Object.values(v).some((x) => !Number.isFinite(x) || x < 0.5 || x > 6)) { toast('ระยะขอบต้องอยู่ระหว่าง 0.5–6 ซม.'); return false; }
    if (v.left + v.right > MARGIN_LR_MAX) { toast(`ขอบซ้าย+ขวา รวมกันได้ไม่เกิน ${MARGIN_LR_MAX} ซม.`); return false; }
    pushUndo();
    if (Object.keys(MARGIN_DEFAULT).every((x) => v[x] === MARGIN_DEFAULT[x])) delete S.doc.margins; else S.doc.margins = v;
    drawPaper(); changed(); return true;
  });
}
function tableDialog(list, i) {
  const arr = listArr(list); const v = arr[i];
  dialog('แก้ตาราง', `<p class="muted small">แต่ละบรรทัดคือ 1 แถว คั่นช่องด้วยเครื่องหมาย | · ใช้ **ข้อความ** ให้เป็นตัวหนา</p>
    <textarea name="t" rows="${Math.max(4, v.split('\n').length + 1)}" class="tbl-src">${esc(v)}</textarea>
    <button type="button" class="btn ghost danger small" id="tdel">ลบตารางนี้</button>`, (f) => {
    const t = f.t.value.split('\n').map((l) => l.trim()).filter(Boolean).map((l) => (l.startsWith('|') ? l : `| ${l}`)).join('\n');
    pushUndo(); if (t) arr[i] = t; else arr.splice(i, 1); drawPaper(); changed();
  });
  $('#tdel').onclick = () => { pushUndo(); arr.splice(i, 1); $('#sheet').innerHTML = ''; drawPaper(); changed(); };
}
function tableSheet() {
  dialog('แทรกตาราง', `<div class="grid2"><label class="field"><span>จำนวนแถว (รวมหัวตาราง)</span><input type="number" name="r" min="1" max="30" value="3" inputmode="numeric"></label>
    <label class="field"><span>จำนวนคอลัมน์</span><input type="number" name="c" min="1" max="8" value="3" inputmode="numeric"></label></div>
    <p class="muted small">แทรกต่อจากย่อหน้าที่เลือก · แตะตารางบนกระดาษเพื่อแก้ข้อความ</p>`, (f) => {
    const r = Math.min(30, Math.max(1, Math.round(+f.r.value || 3))); const c = Math.min(8, Math.max(1, Math.round(+f.c.value || 3)));
    const head = `| ${[...Array(c)].map((_, k) => `**หัวข้อ ${k + 1}**`).join(' | ')} |`;
    const body = [...Array(r - 1)].map(() => `| ${[...Array(c)].map(() => '...').join(' | ')} |`);
    insertPara([head, ...body].join('\n'));
  }, 'แทรกตาราง');
}
function wordPreview() {
  $('#sheet').innerHTML = `<div class="sheet-bg" id="sbg"></div><div class="sheet wide" role="dialog" aria-modal="true" aria-label="ตัวอย่างไฟล์ Word" tabindex="-1">
    <div class="row between"><h3>ตัวอย่างจากไฟล์ Word จริง</h3><button class="btn ghost small" id="sclose">ปิด</button></div>
    <div id="pv" class="pv"><p class="muted center">กำลังสร้างตัวอย่าง…</p></div></div>`;
  const close = () => { $('#sheet').innerHTML = ''; };
  $('#sclose').onclick = close; $('#sbg').onclick = close;
  preview(true);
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

// ไปช่องรอกรอกถัดไป/ก่อนหน้าบนกระดาษ: จุด "..." หรือช่องจำเป็นที่ยังว่าง (ชุดเดียวกับตัวนับ findHoles)
function jumpHole(dir = 1) {
  const paper = $('#paper'); if (!paper) return;
  if (S.mode === 'read') { S.mode = 'type'; $('#ed2').dataset.mode = 'type'; drawPaper(); }
  const spots = P.holeSpots($('#paper'));
  if (!spots.length) { toast('ไม่มีช่องรอกรอกแล้ว'); return; }
  // ตำแหน่งปัจจุบัน: ส่วนที่เลือกอยู่ หรือช่องที่กระโดดไปล่าสุด
  const sel = getSelection(); let ref = null;
  if (sel.rangeCount && editableOf(sel.getRangeAt(0).startContainer)) ref = sel.getRangeAt(0);
  else if (S.range && S.range.startContainer.isConnected) ref = S.range;
  const cmp = (sp) => {
    if (!ref) return 1;
    const r = document.createRange();
    if (sp.node) r.setStart(sp.node, sp.a); else r.setStart(sp.el, 0);
    return r.compareBoundaryPoints(Range.START_TO_START, ref);
  };
  let pick;
  if (dir > 0) pick = spots.find((sp) => cmp(sp) > 0) || spots[0];
  else pick = [...spots].reverse().find((sp) => cmp(sp) < 0) || spots[spots.length - 1];
  pick.el.focus({ preventScroll: true });
  const r = document.createRange();
  if (pick.node) { r.setStart(pick.node, pick.a); r.setEnd(pick.node, pick.b); } else { r.selectNodeContents(pick.el); r.collapse(true); }
  const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  S.range = r.cloneRange(); S.rangeEl = pick.el;
  pick.el.scrollIntoView({ block: 'center', behavior: 'smooth' });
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
    const r = rulesOf(S.doc).find((x) => x.fix);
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
  if (S.doc?.type === 'claim') syncLinks(S.doc);          // ชุดเบิกตามการเดินทาง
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
      if (S.doc === d) {
        S.docId = id; if (S.saveState === 'saving') S.saveState = 'saved';
        if (S.view === 'editor' && history.state?.wl && history.state.v === 'editor' && !history.state.id) { try { history.replaceState({ ...history.state, id }, ''); S.navHere = history.state; } catch { /* ไม่ต้องทำอะไร */ } }
      }
    } catch (e) {
      if (S.doc === d) S.saveState = 'error';
      toast(e.message);
    }
    showSave();
  })();
  try { await saving; } finally { saving = null; }
}
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden' && S.view === 'editor') saveNow(); });
// กลับจาก Claude: โหลดรายการ "ล่าสุด" ใหม่ ให้เห็นเอกสารที่เพิ่งบันทึก
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && S.claudeOut && S.view === 'home') loadRecent(); });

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
const rulesOf = (d) => [...(d.type === 'claim' ? checkClaim(d) : checkDoc(d)), ...nbRule(d)];
// ---------- ห้ามตัดคำข้ามบรรทัด (nobreak.js) ----------
function riskyOf(d) {
  const extra = d.type === 'claim' && d.memoAuto ? (() => { const v = memoView(d); return [{ text: v.subject, where: 'เรื่อง' }, ...(v.paras || []).map((x) => ({ text: x, where: 'เนื้อหา' }))]; })() : [];
  return NB.findRisky(NB.docTexts(d, extra), { people: S.people || [], school: S.ctx?.school || '', protect: d.noBreak || [] });
}
const addNoBreak = (d, arr) => { d.noBreak = [...new Set([...(d.noBreak || []), ...arr.map(NB.norm)])].filter((x) => x.length >= 2); };
function nbRule(d) {
  const r = riskyOf(d); if (!r.length) return [];
  return [{ level: 'warn', msg: `มี ${r.length} กลุ่มคำที่อาจถูกตัดคนละบรรทัดในไฟล์ Word (ชื่อ-สกุล ชื่อสถานที่ คำย่อ ตัวเลขกับหน่วย) เช่น "${r[0].text}" · กด "ตรวจคำขาด" เพื่อเลือกทีละจุด`, fix: (x) => addNoBreak(x, riskyOf(x).map((y) => y.text)) }];
}
// ตั้งรายการห้ามตัดและช่วงเสี่ยงก่อนวาดกระดาษ (โหมดอ่านไม่ไฮไลต์)
function prepNoBreak() {
  NB.setAuto([S.ctx?.school, ...(S.people || []).map((x) => x.name)]);
  NB.setNoBreak(S.doc.noBreak || []);
  NB.setRisky(S.mode === 'read' ? [] : riskyOf(S.doc).map((x) => x.text));
}
function nbSelected() {
  const txt = NB.norm(S.range ? S.range.toString() : '');
  if (txt.length < 2) { toast('ลากเลือกคำบนกระดาษก่อน แล้วกด "ห้ามตัดที่เลือก"'); return; }
  if (txt.length > 60) { toast('ข้อความยาวเกินไป เลือกเฉพาะคำหรือชื่อที่ไม่ต้องการให้แยกบรรทัด'); return; }
  pushUndo(); addNoBreak(S.doc, [txt]); drawPaper(); changed(); toast(`ห้ามตัด "${txt}" แล้ว`);
}
function nbDialog() {
  const d = S.doc; const r = riskyOf(d); const prot = d.noBreak || [];
  const row = (x, i) => `<li class="warn"><span class="ic">▲</span><span class="msg"><b>${esc(x.text)}</b><br><small>${esc(x.label)}${x.where.length ? ` · ${esc(x.where.join(', '))}` : ''}</small></span><button class="btn small" type="button" data-nbadd="${i}">ห้ามตัด</button></li>`;
  const prow = (x, i) => `<li class="ok"><span class="ic">✓</span><span class="msg">${esc(x)}</span><button class="btn small ghost" type="button" data-nbdel="${i}">เลิก</button></li>`;
  $('#sheet').innerHTML = `<div class="sheet-bg" id="sbg"></div><div class="sheet" role="dialog" aria-modal="true" aria-label="ตรวจคำขาด" tabindex="-1">
    <div class="row between"><h3>ตรวจคำขาด (ตัดบรรทัด)</h3><button class="btn ghost small" type="button" id="sclose">ปิด</button></div>
    <p class="muted small">Word ตัดบรรทัดภาษาไทยตามพจนานุกรมของตัวเอง ชื่อคน ชื่อสถานที่ คำย่อ และตัวเลขกับหน่วย จึงอาจถูกแยกคนละบรรทัด กลุ่มที่ "ห้ามตัด" จะอยู่บรรทัดเดียวกันเสมอในไฟล์ Word (บนกระดาษ: ไฮไลต์ส้ม = เสี่ยง)</p>
    <h4>อาจถูกตัด (${toThai(r.length)})</h4>
    ${r.length ? `<button class="btn primary" type="button" id="nball">ห้ามตัดทั้งหมด</button><ul class="issues">${r.map(row).join('')}</ul>` : '<ul class="issues"><li class="ok"><span class="ic">✓</span><span class="msg">ไม่พบกลุ่มคำเสี่ยง</span></li></ul>'}
    <h4>เพิ่มเอง</h4>
    <div class="row"><input id="nbin" placeholder="พิมพ์คำหรือชื่อที่ไม่ให้แยกบรรทัด" aria-label="คำที่ห้ามตัด"><button class="btn" type="button" id="nbadd">เพิ่ม</button></div>
    <p class="muted small">หรือลากเลือกคำบนกระดาษ แล้วกด "ห้ามตัดที่เลือก" ในริบบอน</p>
    <h4>ห้ามตัดไว้แล้ว (${toThai(prot.length)})</h4>
    <ul class="issues">${prot.length ? prot.map(prow).join('') : '<li><span class="msg muted">ยังไม่มี</span></li>'}</ul>
  </div>`;
  const close = () => { const sh = $('#sheet'); if (sh) sh.innerHTML = ''; document.removeEventListener('keydown', onKey); };
  const onKey = (e) => { if (e.key === 'Escape') close(); };
  document.addEventListener('keydown', onKey);
  $('#sclose').onclick = close; $('#sbg').onclick = close; $('.sheet').focus();
  const apply = (fn) => { close(); pushUndo(); fn(); drawPaper(); changed(); nbDialog(); };
  $$('[data-nbadd]').forEach((b) => { b.onclick = () => apply(() => addNoBreak(S.doc, [r[+b.dataset.nbadd].text])); });
  $$('[data-nbdel]').forEach((b) => { b.onclick = () => apply(() => { S.doc.noBreak = prot.filter((_, i) => i !== +b.dataset.nbdel); }); });
  const all = $('#nball'); if (all) all.onclick = () => apply(() => addNoBreak(S.doc, r.map((x) => x.text)));
  const add = () => { const v = NB.norm($('#nbin').value); if (v.length < 2 || v.length > 60) { toast('พิมพ์ ๒–๖๐ ตัวอักษร'); return; } apply(() => addNoBreak(S.doc, [v])); };
  $('#nbadd').onclick = add; $('#nbin').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); add(); } };
}
// ช่องเลือกในแบบฟอร์มใช้สัญลักษณ์ Wingdings ของ Word: ในตัวอย่างบนเว็บ (เช่น iPhone ที่ไม่มีฟอนต์นี้) แสดงเป็นอักขระทั่วไปแทน
const SYM = { '\uF0FE': '\u2611\uFE0E', '\uF0A8': '\u2610\uFE0E', '\uF0A1': '\u25CB\uFE0E' };
function fixSymbols(root) {
  root.querySelectorAll('span').forEach((el) => {
    if (el.childElementCount || !SYM[el.textContent]) return;
    el.textContent = SYM[el.textContent]; el.style.fontFamily = '"DejaVu Sans", "Segoe UI Symbol", "Apple Symbols", sans-serif';
  });
}

// หัวบันทึกในตัวอย่าง: ตัวแสดงไฟล์ Word คำนวณแท็บของย่อหน้าที่มีเยื้องผิด จึงคำนวณเองตามจุดแท็บในแม่แบบ
// (เยื้องแขวน · กึ่งกลางสำหรับ "วันที่" · ขอบขวา) ส่งค่าผ่าน --tab เพราะตัวแสดงจะเขียน word-spacing ทับภายหลัง
function fixMemoTabs(root) {
  root.querySelectorAll('p.docx_memohead, p.docx_memoheadnodate, p.docx_memosubject').forEach((p) => {
    const tabs = [...p.querySelectorAll('.docx-tab-stop')]; if (!tabs.length) return;
    tabs.forEach((s) => { s.textContent = '\u00A0'; s.style.setProperty('--tab', '0px'); });
    const cs = getComputedStyle(p); const ind = parseFloat(cs.marginLeft) || 0;
    const box = p.getBoundingClientRect(); const z = box.width / p.offsetWidth; const full = p.offsetWidth + ind;
    const stops = [ind, p.classList.contains('docx_memoheadnodate') ? full / 2 : 0, full];
    tabs.forEach((s) => {
      const r = [...s.getClientRects()].pop(); if (!r) return;
      const x = (r.left - box.left) / z + ind;
      const stop = stops.find((v) => v > x + 1); if (!stop) return;
      s.style.setProperty('--tab', `${Math.max(0, stop - x - r.width / z - (stop === full ? 1 : 0))}px`);   // เผื่อ 1px กันตกบรรทัด
    });
  });
}

// ตัวแสดงไฟล์ Word ไม่รู้จัก thaiDistribute: เปลี่ยนเป็น both เฉพาะสำเนาที่ใช้แสดง แล้วค่อยกระจายแบบไทยเอง
async function forPreview(blob) {
  const zip = await window.JSZip.loadAsync(blob);
  for (const f of ['word/document.xml', 'word/styles.xml']) {
    const x = await zip.file(f).async('string'); zip.file(f, x.replaceAll('"thaiDistribute"', '"both"'));
  }
  return zip.generateAsync({ type: 'blob' });
}
async function preview(force) {
  const box = $('#pv'); if (!box) return;
  const pane = box.closest('.pane');             // ตัวอย่างในหน้าต่างย่อย (หน้าแก้แบบกระดาษ) ไม่มี .pane
  const visible = !pane || getComputedStyle(pane).display !== 'none';
  if (!visible && !force) return;
  const seq = ++pvSeq;
  try {
    const blob = await forPreview(await makeBlob());
    if (seq !== pvSeq || !window.docx) return;
    const tmp = document.createElement('div');
    await window.docx.renderAsync(blob, tmp, null, { inWrapper: true, breakPages: true, ignoreLastRenderedPageBreak: true, renderHeaders: true, renderFooters: true, useBase64URL: true, experimental: true });
    if (seq !== pvSeq) return;
    tmp.querySelectorAll('wbr').forEach((w) => w.replaceWith(String.fromCharCode(0x2011)));
    fixSymbols(tmp);
    box.replaceChildren(...tmp.childNodes);
    fitPreview();
    await document.fonts.ready; if (seq !== pvSeq) return;   // วัดตำแหน่งหลังฟอนต์พร้อม
    fixMemoTabs(box);
    box.querySelectorAll('p').forEach((p) => { if (getComputedStyle(p).textAlign === 'justify') thaiJustify(p); });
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
  try { issues = rulesOf(S.doc).filter((x) => x.level === 'error' || x.advice); } catch (e) { console.error(e); }
  if (issues.length && !confirm(`ยังมีจุดที่ต้องแก้หรือควรตรวจ:\n- ${issues.map((x) => x.msg).join('\n- ')}\n\nดาวน์โหลดไปก่อนหรือไม่?`)) return;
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
  const ruleHtml = rules.length ? rules.map((x, i) => `<li class="${x.level}"><span class="ic">${icon[x.level]}</span><span class="msg">${esc(x.msg)}</span>${x.fix ? `<button class="btn small" data-fix="${i}">แก้ให้</button>` : ''}${x.act ? `<button class="btn small" data-adv="${esc(x.advice)}">แก้ให้</button>` : ''}${x.advice ? `<button class="btn small ghost" data-advok="${esc(x.advice)}">คงไว้</button>` : ''}</li>`).join('')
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
  $$('.issues [data-adv], .issues [data-advok]').forEach((b) => { b.onclick = () => { const keep = 'advok' in b.dataset; doAdvice(keep ? b.dataset.advok : b.dataset.adv, keep); openCheck(aiIssues); }; });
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
