// WL เอกสาร AI — ร่างบันทึกข้อความและคำสั่ง โรงเรียนบ้านวังลึก(ยุวนาฏชนูทิศ)
import * as db from './db.js?v=2';
import { buildDocx } from './docx.js?v=2';
import { cleanText } from './thai.js';
import { blankDoc, forms, docFromForm, formText, ROLES, TYPE_NAME, AUTHORITY, isCommittee } from './templates.js?v=2';
import { checkDoc, replaceFirst } from './check.js';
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

function topbar(inner = '') {
  return `<header class="top">
    <button class="brand" data-go="home"><img src="img/logo-32.png" alt=""><span>WL เอกสาร AI</span></button>
    <div class="top-right">${inner}
      <button class="btn ghost small" data-go="history">ประวัติ</button>
      <button class="btn ghost small" id="logout" title="ออกจากระบบ">ออก</button>
    </div>
  </header>`;
}
function bindTop() {
  $$('[data-go="home"]').forEach((b) => { b.onclick = () => leaveEditor(goHome); });
  $$('[data-go="history"]').forEach((b) => { b.onclick = () => leaveEditor(goHistory); });
  const lo = $('#logout'); if (lo) lo.onclick = () => leaveEditor(logout);
}

// ------------------------------------------------------------------ หน้าแรก
function goHome() {
  S.view = 'home';
  const list = forms(S.ctx);
  const ph = S.type === 'order'
    ? 'เช่น แต่งตั้งคณะกรรมการจัดงานวันเด็ก วันที่ 9 มกราคม 2570 มีฝ่ายสถานที่ ฝ่ายรางวัล ฝ่ายประเมินผล'
    : 'เช่น ขออนุญาตไปอบรมการจัดการเรียนรู้เชิงรุก ที่ สพป.สุโขทัย เขต 2 วันที่ 20 ธันวาคม 2569';
  app.innerHTML = `${topbar()}
  <main class="home">
    <section class="card">
      <h2>ร่างเอกสารใหม่</h2>
      <div class="seg" role="tablist">
        ${['memo', 'order', 'claim'].map((t) => `<button role="tab" aria-selected="${S.type === t}" class="${S.type === t ? 'on' : ''}" data-type="${t}">${TYPE_NAME[t]}</button>`).join('')}
      </div>
      ${S.type === 'claim' ? `<p class="muted small">ชุดเอกสารพานักเรียนไปแข่งขันหรือไปราชการ: บันทึกขออนุมัติใช้เงิน หน้าความเห็น/อนุมัติ ประมาณการ แผนที่ระยะทาง และชุดเบิกค่าเดินทาง (แบบ ๘๗๐๘ บก ๑๑๑ หลักฐานการจ่ายเงิน) กรอกข้อมูลครั้งเดียว ระบบเรียงหน้าและคำนวณยอดให้</p>
      <button class="btn primary" id="newclaim">เริ่มกรอกชุดเอกสาร</button>
    </section>` : `
      <textarea id="brief" rows="4" placeholder="${esc(ph)}">${esc(S.brief)}</textarea>
      <div class="chips">
        ${S.selForm ? `<span class="chip">แบบฟอร์ม: ${esc(S.selForm.name)} <button data-x="form" aria-label="เอาออก">×</button></span>` : ''}
        ${S.attach ? `<span class="chip">แบบฟอร์มต้นฉบับ: ${esc(S.attach.name)} <button data-x="attach" aria-label="เอาออก">×</button></span>` : ''}
      </div>
      <div class="row wrap">
        <label class="btn small"><input type="file" id="attach" accept=".docx,.pdf,image/*" hidden>แนบแบบฟอร์มต้นฉบับ</label>
        <label class="check"><input type="checkbox" id="web" ${S.web ? 'checked' : ''}> ค้นตัวอย่างจากเว็บประกอบ</label>
      </div>
      <div class="row">
        <button class="btn primary grow" id="draft">ให้ AI ร่าง${TYPE_NAME[S.type]}</button>
        <button class="btn" id="blank">เริ่มจากแบบเปล่า</button>
      </div>
      <p class="note">AI รุ่นฟรีอาจนำข้อความไปพัฒนาระบบ ไม่ควรใส่ชื่อหรือข้อมูลส่วนตัวของนักเรียน</p>
    </section>

    <section class="card">
      <div class="row between"><h2>คลังแบบฟอร์ม${TYPE_NAME[S.type]}</h2></div>
      <input id="fq" type="search" placeholder="ค้นหาแบบฟอร์ม">
      <ul class="forms" id="forms">
        ${list.filter((f) => f.type === S.type).map((f) => `
          <li data-name="${esc(f.name)}">
            <button class="form-open" data-open="${f.id}"><b>${esc(f.name)}</b><small>${esc(f.subject)}</small></button>
            <button class="btn small" data-ai="${f.id}">ให้ AI กรอก</button>
          </li>`).join('')}
      </ul>
    </section>`}

    <section class="card">
      <h2>สรุปหนังสือที่ได้รับ</h2>
      <p class="muted small">แนบหนังสือ (PDF รูปถ่าย หรือไฟล์ Word) หรือวางข้อความ ระบบสรุปใจความ สิ่งที่ต้องทำ กำหนดส่ง และร่างบันทึกเสนอผู้อำนวยการให้</p>
      <div class="row wrap">
        <label class="btn small"><input type="file" id="sumfile" accept=".pdf,.docx,image/*" hidden>เลือกไฟล์หนังสือ</label>
        <span class="muted small" id="sumname">${esc(S.sumFile?.name || '')}</span>
      </div>
      <textarea id="sumtext" rows="3" placeholder="หรือวางข้อความหนังสือที่นี่">${esc(S.sumText || '')}</textarea>
      <button class="btn primary" id="sum">สรุปหนังสือ</button>
    </section>

    <section class="card" id="recent"><h2>เอกสารล่าสุด</h2><p class="muted small">กำลังโหลด…</p></section>
  </main>`;
  bindTop();
  $$('[data-type]').forEach((b) => { b.onclick = () => { if ($('#brief')) S.brief = $('#brief').value; S.type = b.dataset.type; S.selForm = null; goHome(); }; });
  if (S.type === 'claim') {
    $('#newclaim').onclick = () => openDoc(blankClaim(S.ctx, S.people), null);
    bindSummary(); loadRecent(); return;
  }
  $('#brief').oninput = (e) => { S.brief = e.target.value; };
  $('#web').onchange = (e) => { S.web = e.target.checked; };
  $$('[data-x]').forEach((b) => { b.onclick = () => { S[b.dataset.x === 'form' ? 'selForm' : 'attach'] = null; goHome(); }; });
  $('#attach').onchange = guard(async (e) => {
    const f = e.target.files[0]; if (!f) return;
    try { S.attach = await prepareFile(f); } finally { e.target.value = ''; }
    if (S.view !== 'home' || !$('#brief')) return;
    S.brief = $('#brief').value; goHome();
  });
  $('#fq').oninput = (e) => {
    const q = e.target.value.trim();
    $$('#forms li').forEach((li) => { li.hidden = q && !li.dataset.name.includes(q); });
  };
  $$('[data-open]').forEach((b) => { b.onclick = () => openDoc(docFromForm(list.find((f) => f.id === b.dataset.open), S.ctx), null); });
  $$('[data-ai]').forEach((b) => {
    b.onclick = () => { S.selForm = list.find((f) => f.id === b.dataset.ai); S.brief = $('#brief').value; goHome(); $('#brief').focus(); $('#brief').placeholder = S.selForm.hint; };
  });
  $('#blank').onclick = () => openDoc(blankDoc(S.type, S.ctx), null);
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
    const r = await aiOnce(() => busy(e.currentTarget, S.web ? 'กำลังค้นตัวอย่างและร่าง' : 'AI กำลังร่าง', () => db.ai('draft', payload)));
    const doc = form ? docFromForm(form, S.ctx) : blankDoc(type, S.ctx);
    mergeAi(doc, r.doc);
    if (cleanText(S.brief) === cleanText(brief)) S.brief = '';
    if (S.selForm === form) S.selForm = null;
    S.attach = null;
    if (S.view !== 'home') { await db.saveDoc(null, doc); toast('ร่างเสร็จแล้ว เปิดดูได้ในประวัติ'); return; }
    openDoc(doc, null);
    toast('ร่างเสร็จแล้ว ตรวจและแก้ได้ทุกช่อง');
  });
  bindSummary();
  loadRecent();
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
    if (S.view === 'home') goSummary();
  });
}

async function loadRecent() {
  const box = $('#recent'); if (!box) return;
  try {
    const rows = await db.listDocs(S.me.id); S.history = rows;
    if (!$('#recent')) return;
    box.innerHTML = `<div class="row between"><h2>เอกสารล่าสุด</h2>${rows.length > 5 ? '<button class="btn ghost small" data-go="history">ดูทั้งหมด</button>' : ''}</div>`
      + (rows.length ? `<ul class="docs">${rows.slice(0, 5).map(docRow).join('')}</ul>` : '<p class="muted small">ยังไม่มีเอกสาร</p>');
    bindDocRows(box); bindTop();
  } catch (e) { box.innerHTML = `<h2>เอกสารล่าสุด</h2><p class="muted small">${esc(e.message)}</p>`; }
}
const fmtTime = (iso) => new Date(iso).toLocaleString('th-TH', { dateStyle: 'medium', timeStyle: 'short' });
const docRow = (r) => `<li><button class="doc-open" data-id="${esc(r.id)}"><span class="tag ${r.doc_type === 'order' ? 'order' : r.kind === 'claim' ? 'claim' : 'memo'}">${TYPE_NAME[r.kind === 'claim' ? 'claim' : r.doc_type] || ''}</span><b>${esc(r.subject || '(ยังไม่มีเรื่อง)')}</b><small>${fmtTime(r.updated_at)}</small></button></li>`;
function bindDocRows(root) {
  $$('[data-id]', root).forEach((b) => {
    b.onclick = guard(async () => { const row = await db.getDoc(b.dataset.id); if (!row) throw new Error('ไม่พบเอกสารนี้'); openDoc(row.data, row.id); });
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
  app.innerHTML = `${topbar()}<main class="home"><section class="card"><h2>ประวัติเอกสาร</h2><input id="hq" type="search" placeholder="ค้นหาจากเรื่อง"><div id="hl"><p class="muted small">กำลังโหลด…</p></div></section></main>`;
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
  app.innerHTML = `${topbar()}<main class="home"><section class="card">
    <h2>สรุปหนังสือที่ได้รับ</h2>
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
    <div class="row"><button class="btn primary grow" id="tomemo">ร่างบันทึกเสนอผู้อำนวยการ</button><button class="btn" data-go="home">กลับ</button></div>
  </section></main>`;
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
  window.onresize = () => { setTopH(); fitPreview(); };
  drawEditor(); showSave(); preview(true);
}

const hasContent = (d) => !!d && (d.type === 'claim'
  ? !!((d.trips || []).length || (d.claims || []).length || cleanText(d.project) || cleanText(d.eventName))
  : (!!cleanText(d.subject) || (d.paras || []).some((p) => cleanText(p))));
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
  return `${arr.map((p, i) => `<div class="para">${ta(`${kind}.${i}`, p, 3, ph)}${tools(kind, i, arr.length)}</div>`).join('')}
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
    <div class="card ai-box">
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
      [arr[i], arr[j]] = [arr[j], arr[i]]; drawEditor(); changed();
    };
  });
  $$('[data-rm]', root).forEach((b) => {
    b.onclick = () => {
      const [kind, at] = b.dataset.rm.split(':');
      const { arr, i } = target(kind, at);
      const val = arr[i];
      const empty = typeof val === 'string' ? !val.trim() : kind === 'm' ? !cleanText(val?.name) : false;
      if (!empty && !confirm(kind === 'groups' ? 'ลบคณะนี้ทั้งชุด?' : 'ลบรายการนี้?')) return;
      pushUndo(); arr.splice(i, 1);
      if ((kind === 'paras') && !arr.length) arr.push('');
      drawEditor(); changed();
    };
  });
  $('#revgo').onclick = guard(async (e) => revise($('#rev').value.trim(), e.currentTarget));
  $('#rev').onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); $('#revgo').click(); } };
  $$('[data-q]', root).forEach((b) => { b.onclick = guard(async () => revise(b.dataset.q, b)); });
  const u = $('#undo'); if (u) u.onclick = () => {
    // คืนค่าในออบเจกต์เดิม เพื่อให้การบันทึกที่กำลังทำอยู่ผูกกับเอกสารเดิม (กันเกิดเอกสารซ้ำ)
    const prev = S.undo.pop(); if (!prev) return;
    for (const k of Object.keys(S.doc)) Reflect.deleteProperty(S.doc, k);
    Object.assign(S.doc, prev); drawEditor(); changed(); toast('ย้อนกลับแล้ว');
  };
}
function target(kind, at) {
  if (kind === 'm') { const [g, m] = at.split('.').map(Number); return { arr: S.doc.groups[g].members, i: m }; }
  return { arr: S.doc[kind], i: Number(at) };
}
function focusLast(sel) { const els = $$(sel, $('#edit')); els[els.length - 1]?.focus(); }
function pushUndo() { S.undo.push(JSON.parse(JSON.stringify(S.doc))); if (S.undo.length > 20) S.undo.shift(); }

async function revise(instruction, btn) {
  if (!instruction) throw new Error('พิมพ์สิ่งที่ต้องการให้แก้ก่อน');
  const doc = S.doc;
  const before = JSON.stringify(doc);
  $$('.ai-box button').forEach((b) => { if (b !== btn) b.disabled = true; });
  let r;
  try { r = await aiOnce(() => busy(btn, 'AI กำลังแก้', () => db.ai('revise', { doc, instruction }))); }
  finally { $$('.ai-box button').forEach((b) => { b.disabled = false; }); }
  if (S.doc !== doc || S.view !== 'editor') return;
  if (JSON.stringify(S.doc) !== before && !confirm('ระหว่างที่ AI แก้ มีการพิมพ์เพิ่มในเอกสาร ใช้ผลจาก AI แทนหรือไม่? (กด "ย้อนกลับ" ได้ภายหลัง)')) return;
  pushUndo();
  const keepTo = S.doc.to;
  mergeAi(S.doc, r.doc);
  if (S.doc.type === 'memo') S.doc.to = cleanText(r.doc?.to).replace(/^เรียน\s*/, '') || keepTo;
  drawEditor(); changed(); toast('แก้แล้ว หากไม่ต้องการ กด "ย้อนกลับ"');
}

// ------------------------------------------------------------------ บันทึกอัตโนมัติ + ตัวอย่าง
let saveTimer = null; let pvTimer = null; let pvSeq = 0;
function changed() {
  S.saveState = 'dirty'; showSave();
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
    openCheck((r.issues || []).filter((x) => x && x.find));
  });
}

boot().catch((e) => { console.error(e); app.innerHTML = `<div class="card center"><h2>เปิดระบบไม่สำเร็จ</h2><p>${esc(e.message)}</p></div>`; });
