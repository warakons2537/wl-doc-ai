// ตัวช่วยกรอก: ถามทีละเรื่อง (บันทึกข้อความ/คำสั่ง จากแม่แบบ · ชุดเบิก) แล้วเขียนลงเอกสารให้
// หลัก: ถามเฉพาะที่ระบบไม่รู้ · คำตอบเดียวใช้ทุกจุดที่ซ้ำกัน · ข้ามได้ทุกข้อ · ไม่เขียนทับข้อความที่ผู้ใช้แก้เอง
import { cleanText, MONTHS, todayISO, toThaiDigits } from './thai.js';
import { docFromForm, forms, isCommittee } from './templates.js?v=2';
import { findHoles, fillHoles } from './holes.js';
import { bahtText, blankTrip, checkClaim, claimAdvice, claimCalc, carsOf, estimateTotal, fmtNum, num, remainingAfter, runAdvice, shortDate, syncLinks } from './claim.js?v=12';
import { drawClaimEditor } from './claim-ui.js?v=12';

const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

// ---------- วันที่และปี ----------
const ymd = (iso) => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || ''); return m ? { y: +m[1] + 543, m: +m[2], d: +m[3] } : null; };
export function dateText(from, to) {
  const a = ymd(from); const b = ymd(to); if (!a) return '';
  const full = (x) => `${x.d} ${MONTHS[x.m - 1]} ${x.y}`;
  if (!b || to <= from) return full(a);
  if (a.y !== b.y) return `${full(a)} – ${full(b)}`;
  return a.m === b.m ? `${a.d} – ${full(b)}` : `${a.d} ${MONTHS[a.m - 1]} – ${full(b)}`;
}
// ปีการศึกษาเริ่ม ๑๖ พ.ค. ภาคเรียนที่ ๒ เริ่ม ๑ พ.ย. · ปีงบประมาณเริ่ม ๑ ต.ค.
export function yearsOf(iso = todayISO()) {
  const p = ymd(iso) || ymd(todayISO()); const md = p.m * 100 + p.d;
  return { schoolYear: String(md >= 516 ? p.y : p.y - 1), term: md >= 516 && md < 1101 ? '1' : '2', budgetYear: String(p.m >= 10 ? p.y + 1 : p.y) };
}

// ---------- คำถามของแม่แบบบันทึก/คำสั่ง ----------
// slots = ความหมายของจุด "..." เรียงตามที่พบในแม่แบบ (@ = ระบบเติมเอง) · pages = หน้าคำถาม
const Q = {
  org: { l: 'หนังสือมาจากหน่วยงานไหน', ph: 'เช่น สำนักงานเขตพื้นที่การศึกษาประถมศึกษาสุโขทัย เขต 2', tip: 'ดูชื่อหน่วยงานที่หัวหนังสือที่ได้รับ ใช้ชื่อเต็ม' },
  refNo: { l: 'เลขที่หนังสือ', ph: 'เช่น ศธ 04159/ว 4096', tip: 'อยู่มุมบนซ้ายของหนังสือ หลังคำว่า "ที่" ไม่ต้องพิมพ์คำว่า "ที่"' },
  refDate: { l: 'หนังสือลงวันที่', t: 'date', tip: 'วันที่ในหนังสือที่ได้รับ ไม่ใช่วันที่ไปงาน' },
  refSubj: { l: 'หนังสือเรื่องอะไร', ph: 'คัดจากบรรทัด "เรื่อง"', tip: 'ไม่ต้องพิมพ์คำว่า "เรื่อง" ซ้ำ' },
  invited: { l: 'หนังสือแจ้งให้ใครเข้าร่วม', def: (c) => c.school, tip: 'ถ้าเชิญทั้งโรงเรียนใช้ชื่อโรงเรียนได้เลย' },
  event: { l: 'งานอะไร', ph: 'เช่น การอบรมการจัดการเรียนรู้เชิงรุก', tip: 'ใส่ชื่องานเต็มตามหนังสือหรือกำหนดการ' },
  when: { l: 'วันที่จัด/วันที่ไป', t: 'range', tip: 'ไปวันเดียวใส่ช่องแรกช่องเดียว' },
  place: { l: 'สถานที่', ph: 'เช่น โรงเรียน... อำเภอ... จังหวัด...', tip: 'ไม่ต้องพิมพ์คำว่า "ณ"' },
  vehicle: { l: 'เดินทางด้วยอะไร', ph: 'เช่น รถยนต์ส่วนตัว หมายเลขทะเบียน กง 8194 สุโขทัย', opts: ['รถยนต์ส่วนตัว', 'รถจักรยานยนต์ส่วนตัว', 'รถโดยสารประจำทาง', 'รถราชการ'], tip: 'ถ้าใช้รถส่วนตัว ควรใส่ทะเบียนต่อท้ายไว้ใช้ตอนเบิก' },
  money: { l: 'เป็นเงินกี่บาท', t: 'money', tip: 'พิมพ์ตัวเลขอย่างเดียว ระบบเขียนคำอ่านให้' },
  r1: { l: 'ผลหรือความรู้ที่ได้ ข้อที่ 1', t: 'area' }, r2: { l: 'ข้อที่ 2', t: 'area', tip: 'มีมากกว่า 2 ข้อ เพิ่มบนกระดาษได้' },
  project: { l: 'ชื่อโครงการ', ph: 'เช่น พัฒนาการศึกษาสู่ความเป็นเลิศทางวิชาการ', tip: 'ไม่ต้องพิมพ์คำว่า "โครงการ" ระบบใส่ทั้งในเรื่องและเนื้อหาให้' },
  who: { l: 'ใครเป็นผู้ขอ/ผู้จัดทำ', def: (c) => `ข้าพเจ้า ${c.me?.name || ''}`.trim(), tip: 'เปลี่ยนเป็นกลุ่มสาระหรือฝ่ายงานได้ เช่น กลุ่มบริหารงานวิชาการ' },
  by: { l: 'ปีงบประมาณ พ.ศ.', def: () => yearsOf().budgetYear, tip: 'ปีงบประมาณเริ่ม 1 ตุลาคม ระบบคำนวณจากวันนี้ให้' },
  purpose: { l: 'เพื่ออะไร', t: 'area', ph: 'เช่น พัฒนาทักษะการสื่อสารภาษาอังกฤษของนักเรียน', tip: 'ไม่ต้องขึ้นต้นด้วยคำว่า "เพื่อ"' },
  item: { l: 'ขอส่งอะไร', ph: 'เช่น แผนการจัดการเรียนรู้ รายวิชาภาษาอังกฤษ', tip: 'ชื่อนี้ใช้ทั้งในเรื่องและเนื้อหา' },
  qty: { l: 'จำนวนเท่าไร', ph: 'เช่น 1 เล่ม' },
  buy: { l: 'จะซื้ออะไร', ph: 'เช่น วัสดุสำนักงาน' }, nItems: { l: 'กี่รายการ', t: 'num' }, use: { l: 'ใช้ในงานอะไร', ph: 'เช่น การจัดกิจกรรมวันเด็ก' },
  fund: { l: 'ใช้เงินจากไหน', opts: ['เงินอุดหนุนค่าใช้จ่ายในการจัดการศึกษา', 'เงินกิจกรรมพัฒนาคุณภาพผู้เรียน', 'เงินรายได้สถานศึกษา'], tip: 'ไม่แน่ใจให้ถามงานการเงิน หรือข้ามไว้ก่อน' },
  klass: { l: 'นักเรียนชั้นไหน', ph: 'เช่น มัธยมศึกษาปีที่ 2' }, nStu: { l: 'นักเรียนกี่คน', t: 'num' }, nTeach: { l: 'ครูผู้ควบคุมกี่คน', t: 'num' },
  dest: { l: 'พาไปทำอะไร', ph: 'เช่น ทัศนศึกษา / เข้าร่วมการแข่งขันทักษะวิชาการ' },
  room: { l: 'ขอใช้สถานที่ไหน', ph: 'เช่น หอประชุม' }, time: { l: 'เวลาไหน', ph: 'เช่น 08.30 – 16.30' },
  brief: { l: 'หนังสือแจ้งว่าอย่างไร (ใจความสำคัญ)', t: 'area' }, assignee: { l: 'เห็นควรมอบให้ใครรับผิดชอบ', people: true },
  term: { l: 'ภาคเรียนที่', def: () => yearsOf().term }, year: { l: 'ปีการศึกษา', def: () => yearsOf().schoolYear, tip: 'ระบบคำนวณจากวันนี้ให้ แก้ได้' },
  t1: { l: 'เวรตั้งแต่เวลา', ph: '07.30' }, t2: { l: 'ถึงเวลา', ph: '16.30' },
  exam: { l: 'สอบอะไร', opts: ['กลางภาค', 'ปลายภาค', 'ปลายปี'] }, gradeBy: { l: 'ส่งผลสอบภายในวันที่', t: 'date' },
  d1: { l: 'งานวิชาการ ทำหน้าที่อะไร', t: 'area' }, d2: { l: 'งานงบประมาณ ทำหน้าที่อะไร', t: 'area' }, d3: { l: 'งานบุคคล ทำหน้าที่อะไร', t: 'area' }, d4: { l: 'งานทั่วไป ทำหน้าที่อะไร', t: 'area' },
  work: { l: 'ซื้อหรือจ้างอะไร', ph: 'เช่น จัดซื้อวัสดุคอมพิวเตอร์', tip: 'ขึ้นต้นด้วย จัดซื้อ หรือ จัดจ้าง' }, byDoc: { l: 'ตามเอกสารใด', ph: 'เช่น ใบสั่งซื้อเลขที่ 12/2570 ลงวันที่ ...' },
  law: { l: 'อาศัยอำนาจตามข้อใด', t: 'area', tip: 'ข้อกฎหมายต้องถูกต้อง ให้ถามเจ้าหน้าที่พัสดุ ถ้าไม่แน่ใจให้ข้ามไว้ก่อน' },
};
export const SPEC = {
  'm-travel': { s: 'org refNo refDate refSubj invited event when place @me @pos when vehicle', p: [['หนังสือที่ได้รับ', 'org refNo refDate refSubj'], ['ไปงานอะไร', 'event when place'], ['การเดินทาง', 'vehicle invited']] },
  'm-report-travel': { s: '@me event when place r1 r2', p: [['ไปงานอะไรมา', 'event when place'], ['ได้อะไรกลับมา', 'r1 r2']] },
  'm-claim': { s: '@me event when place money @words', p: [['ไปงานอะไร เบิกเท่าไร', 'event when place money']] },
  'm-project': { s: 'project who project by purpose when place money @words', p: [['โครงการอะไร', 'project purpose who'], ['จัดเมื่อไร ใช้เงินเท่าไร', 'when place money by']] },
  'm-project-report': { s: 'project who project when', p: [['โครงการที่ทำเสร็จแล้ว', 'project when who']] },
  'm-buy': { s: 'who buy nItems use fund by money @words', p: [['ซื้ออะไร ใช้ทำอะไร', 'buy nItems use who'], ['เงินที่ใช้', 'fund by money']] },
  'm-send': { s: 'item @me item item qty', p: [['ขอส่งอะไร', 'item qty']] },
  'm-field-trip': { s: 'who klass nStu dest purpose when place nTeach', p: [['พาใครไปทำอะไร', 'klass nStu dest purpose'], ['ไปเมื่อไร ที่ไหน', 'when place nTeach who']] },
  'm-place': { s: 'who room purpose when time', p: [['ขอใช้สถานที่', 'room purpose when time who']] },
  'm-committee': { s: 'event event when place', p: [['จัดงานอะไร', 'event when place']] },
  'm-forward': { s: 'org refSubj org refNo refDate refSubj brief assignee', p: [['หนังสือที่ได้รับ', 'org refNo refDate refSubj'], ['เสนอผู้อำนวยการ', 'brief assignee']] },
  'o-committee': { s: 'event event when place purpose event', p: [['จัดงานอะไร', 'event when place purpose']] },
  'o-duty': { s: 'term year t1 t2', p: [['เวรภาคเรียนไหน', 'term year t1 t2']] },
  'o-exam': { s: 'exam exam term year when gradeBy', p: [['การสอบ', 'exam term year when gradeBy']] },
  'o-assign': { s: 'year d1 d2 d3 d4', p: [['ปีการศึกษาและหน้าที่แต่ละฝ่าย', 'year d1 d2 d3 d4']] },
  'o-grade': { s: 'term year term year', p: [['ผลการเรียนภาคเรียนไหน', 'term year']] },
  'o-inspect': { s: 'work byDoc law', p: [['ตรวจรับอะไร', 'work byDoc law']] },
};
const slotsOf = (id) => SPEC[id].s.split(' ');
const keysOf = (id) => [...new Set(slotsOf(id).filter((k) => k[0] !== '@'))];

function answerText(k, a, ctx) {
  if (k === '@me') return cleanText(ctx.me?.name);
  if (k === '@pos') return cleanText((ctx.me?.position || [])[0]);
  if (k === '@words') return num(a.money) ? bahtText(num(a.money)) : '';
  const v = a[k]; const t = Q[k].t;
  if (t === 'date') return dateText(v);
  if (t === 'range') return dateText(v?.from, v?.to);
  if (t === 'money') return num(v) ? fmtNum(num(v)) : '';
  return cleanText(v);
}
// หน้าที่ในคณะ: คนแรกเป็นประธาน/หัวหน้า · คณะที่มีตั้งแต่ ๓ คนให้คนท้ายเป็นเลขานุการ (ตรวจรับพัสดุไม่มีเลขานุการ) แก้ต่อบนกระดาษได้
function membersOf(formId, g, names, people) {
  const base = g.members || []; const n = base.length + names.length;
  return [...base, ...names.map((name, i) => {
    const at = base.length + i; const p = people.find((x) => x.name === name);
    const role = /^เวร/.test(g.title) ? (at ? 'ครูเวร' : 'หัวหน้าเวร') : !isCommittee(g.title) ? (at ? '' : 'หัวหน้า')
      : !at ? 'ประธานกรรมการ' : at === n - 1 && n >= 3 && formId !== 'o-inspect' ? 'กรรมการและเลขานุการ' : 'กรรมการ';
    return { name, position: p?.tablePosition || '', role };
  })];
}
const PARTS = ['subject', 'paras', 'closing', 'groups'];
const finger = (d) => JSON.stringify(PARTS.map((k) => d[k] ?? null));
// สร้างข้อความจากแม่แบบ + คำตอบ (ข้อที่ยังไม่ตอบคงเป็น "...")
export function buildFromAnswers(formId, a, ctx, people = []) {
  const form = forms(ctx).find((f) => f.id === formId); const d = docFromForm(form, ctx);
  const holes = findHoles(d).filter((h) => h.kind === 'dots');
  fillHoles(holes, slotsOf(formId).map((k) => answerText(k, a, ctx)));
  (d.groups || []).forEach((g, i) => { g.members = membersOf(formId, g, a.groups?.[i] || [], people); });
  return d;
}
// เปิดตัวช่วยกับเอกสารนี้ได้แบบใด: pick = เลือกเรื่อง · ask = ถามตามแม่แบบ · edited = ผู้ใช้แก้ข้อความเองแล้ว
export function wizardMode(doc, ctx, people) {
  if (doc.type === 'claim') return 'claim';
  const empty = !cleanText(doc.subject) && !(doc.paras || []).some((p) => cleanText(p));
  if (empty) return 'pick';
  if (!SPEC[doc.formId]) return 'edited';
  const raw = docFromForm(forms(ctx).find((f) => f.id === doc.formId), ctx);
  if (finger(raw) === finger(doc)) return 'ask';
  return doc.wiz && finger(buildFromAnswers(doc.formId, doc.wiz, ctx, people)) === finger(doc) ? 'ask' : 'edited';
}

// ---------- คำแนะนำรายช่องของชุดเบิก ----------
const TIPS = [
  [/^parts$/, 'ยังไม่ได้ไป เลือก "ทั้งชุด" จะได้ทั้งบันทึกขออนุมัติและใบเบิก'],
  [/^eventName$/, 'ใช้ชื่องานตามหนังสือเชิญ ระบบเอาไปเขียนในบันทึกและใบเบิกให้'],
  [/^purpose$/, 'ข้อความนี้ต่อหน้าชื่องาน เช่น "การพานักเรียนเข้าร่วมการแข่งขัน"'],
  [/^refOrg$/, 'ดูที่หัวหนังสือ ใช้ชื่อเต็ม'], [/^refShort$/, 'ใช้ในที่แคบ เช่น สพป.สุโขทัย เขต 2'],
  [/^refNo$/, 'มุมบนซ้ายของหนังสือ หลังคำว่า "ที่"'], [/^refDate$/, 'วันที่ในหนังสือ ไม่ใช่วันที่ไปงาน'],
  [/^project$/, 'ไม่ต้องพิมพ์คำว่า "โครงการ"'], [/^activity$/, 'กิจกรรมย่อยในโครงการ ดูจากแผนปฏิบัติการของโรงเรียน'],
  [/^allocated$/, 'งบทั้งโครงการที่ได้รับอนุมัติในแผน'], [/^remainingBefore$/, 'เงินที่เหลือก่อนใช้ครั้งนี้ ถามงานแผนงานได้ถ้าไม่แน่ใจ'],
  [/\.(departTime|returnTime|out|back)$/, 'ใส่เวลาตามจริง เพราะใช้นับว่าเบิกเบี้ยเลี้ยงได้กี่วัน'],
  [/\.stay\.on$/, 'ค้างคืนจะได้ใบเบิกใบเดียวและมีช่องค่าที่พัก'], [/\.venue$/, 'ชื่อเต็มพร้อมอำเภอและจังหวัด ใช้ใน บก ๑๑๑'],
  [/\.date$/, 'ไปหลายวันแบบไปเช้าเย็นกลับ กด "+ ไปอีกวัน"'], [/teachers/, 'คนแรกเป็นผู้ขอเบิก เลือกจากรายชื่อแล้วตำแหน่งขึ้นเอง'],
  [/students/, 'ใส่ชื่อเต็มพร้อมคำนำหน้า เช่น เด็กชาย เด็กหญิง'], [/\.km$/, 'ระยะไปและกลับรวมกัน ดูจาก Google Maps แล้วคูณ 2'],
  [/\.plate$/, 'เช่น กง 8194 ใช้ใน บก ๑๑๑'], [/\.user$/, 'คนนี้ลงชื่อ บก ๑๑๑ และรับเงินค่ารถคันนี้'],
];

// ---------- หน้าต่างตัวช่วย ----------
// H: { doc, ctx, people, findPerson, norm, sheet, changed, done(snap), toast, openFill, goAi, hint, isOff, setOff, guard }
export function openWizard(H) {
  const mode = wizardMode(H.doc(), H.ctx, H.people);
  if (mode === 'edited') {
    if (findHoles(H.doc()).length) { H.openFill(); return; }
    H.toast('เอกสารนี้แก้ข้อความเองแล้วและไม่มีช่องที่ขาด ตัวช่วยจึงไม่เขียนทับ'); return;
  }
  const snap = JSON.stringify(H.doc()); let at = 0; let steps = []; const sheet = H.sheet;
  sheet.innerHTML = `<div class="sheet-bg"></div><div class="sheet cdlg wiz" role="dialog" aria-modal="true" aria-label="ตัวช่วยกรอก" tabindex="-1">
    <div class="wiz-h"><div class="row between"><b>🪄 ตัวช่วยกรอก</b><button class="btn ghost small" type="button" id="wzx">ปิดตัวช่วย</button></div>
      <div class="wiz-p" id="wzp"></div><h3 id="wzt"></h3></div>
    <div id="wzb" class="editor-cards"></div>
    <div class="wiz-b"><div class="wiz-tip" id="wztip" aria-live="polite"></div><p class="wiz-miss" id="wzm" role="alert"></p>
    <div class="wiz-f"><button class="btn" type="button" id="wzback">‹ ย้อนกลับ</button><button class="btn ghost" type="button" id="wzskip">ข้ามไปก่อน</button><button class="btn primary" type="button" id="wznext">ถัดไป ›</button></div></div>
    <label class="check small wiz-off"><input type="checkbox" id="wzoff" ${H.isOff() ? 'checked' : ''}> ไม่ต้องขึ้นเองเมื่อสร้างเอกสารใหม่ (กดปุ่ม 🪄 เรียกได้เสมอ)</label></div>`;
  const $ = (s) => sheet.querySelector(s); const box = $('.wiz'); const body = $('#wzb');
  const close = () => { document.removeEventListener('keydown', onKey); sheet.innerHTML = ''; H.done(snap); };
  const onKey = (e) => { if (e.key === 'Escape') close(); };
  document.addEventListener('keydown', onKey);
  const tip = (t) => { const el = $('#wztip'); el.hidden = !t; el.textContent = t ? `💡 ${t}` : ''; };
  function draw() {
    const s = steps[at]; const last = at === steps.length - 1;
    $('#wzp').innerHTML = steps.length > 1 ? `<span>ขั้นที่ ${toThaiDigits(at + 1)} จาก ${toThaiDigits(steps.length)}</span>${steps.map((_, i) => `<i class="${i <= at ? 'on' : ''}"></i>`).join('')}` : '';
    $('#wzt').textContent = s.title; $('#wzm').textContent = ''; tip(s.tip);
    $('#wzback').hidden = !at; $('#wzskip').hidden = last || !!s.noNext; $('#wznext').hidden = !!s.noNext; $('#wznext').textContent = last ? 'เสร็จสิ้น ✓' : 'ถัดไป ›';
    s.draw(body); box.scrollTop = 0; box.focus();
  }
  const go = (d) => { at += d; if (at >= steps.length) { close(); return; } draw(); };
  $('#wzx').onclick = close; $('.sheet-bg').onclick = close; $('#wzback').onclick = () => go(-1); $('#wzskip').onclick = () => go(1);
  $('#wznext').onclick = () => { const miss = steps[at].missing?.() || []; if (miss.length) { $('#wzm').textContent = `ยังขาด: ${miss.join(' · ')} — ถ้ายังไม่รู้ กด "ข้ามไปก่อน"`; return; } go(1); };
  $('#wzoff').onchange = (e) => H.setOff(e.target.checked);
  body.addEventListener('focusin', (e) => {
    const t = e.target.dataset.q ? Q[e.target.dataset.q].tip : TIPS.find(([re]) => re.test(e.target.dataset.p || ''))?.[1];
    tip(t || steps[at].tip);
  });
  const ui = { H, body, steps: (s, i = 0) => { steps = s; at = i; draw(); }, redraw: draw };
  if (mode === 'claim') ui.steps(claimSteps(ui)); else if (mode === 'pick') ui.steps([pickStep(ui)]); else ui.steps(formSteps(ui));
}

// ---------- บันทึก/คำสั่ง ----------
function pickStep(ui) {
  const { H } = ui; const d = H.doc();
  return {
    title: d.type === 'order' ? 'จะออกคำสั่งเรื่องอะไร?' : 'จะเขียนบันทึกเรื่องอะไร?', noNext: true, tip: 'เลือกเรื่องที่ใกล้เคียงที่สุด ระบบมีข้อความราชการให้แล้ว เหลือแค่ตอบคำถาม',
    draw: (root) => {
      const list = forms(H.ctx).filter((f) => f.type === d.type);
      root.innerHTML = `<div class="wiz-pick">${list.map((f) => `<button type="button" class="btn" data-f="${f.id}">${esc(f.name)}</button>`).join('')}</div>
        <p class="muted small">ไม่มีเรื่องที่ต้องการ?</p><div class="row wrap"><button type="button" class="btn small" data-ai>เล่าให้ AI ร่าง</button><button type="button" class="btn small" data-own>เขียนเองบนกระดาษ</button></div>`;
      root.querySelectorAll('[data-f]').forEach((b) => { b.onclick = () => {
        const f = docFromForm(list.find((x) => x.id === b.dataset.f), H.ctx);
        [...PARTS, 'formId'].forEach((k) => { if (f[k] !== undefined) d[k] = f[k]; }); H.changed(); ui.steps(formSteps(ui));
      }; });
      root.querySelector('[data-own]').onclick = () => document.querySelector('#wzx').click();
      root.querySelector('[data-ai]').onclick = () => { document.querySelector('#wzx').click(); H.goAi(d.type); };
    },
  };
}
function formSteps(ui) {
  const { H } = ui; const d = H.doc(); const id = d.formId; const a = (d.wiz ||= {});
  keysOf(id).forEach((k) => { if (a[k] === undefined && Q[k].def) a[k] = Q[k].def(H.ctx); });
  const apply = () => { const b = buildFromAnswers(id, a, H.ctx, H.people); PARTS.forEach((k) => { if (b[k] !== undefined) d[k] = b[k]; }); H.changed(); };
  apply();
  const field = (k) => {
    const q = Q[k]; const v = a[k]; const at = `data-q="${k}"`; let inner;
    if (q.t === 'date') inner = `<input type="date" ${at} value="${esc(v)}">`;
    else if (q.t === 'range') inner = `<span class="wiz-range"><input type="date" ${at} data-k="from" aria-label="วันเริ่ม" value="${esc(v?.from)}"> ถึง <input type="date" ${at} data-k="to" aria-label="วันสุดท้าย ถ้าหลายวัน" value="${esc(v?.to)}"></span>`;
    else if (q.t === 'area') inner = `<textarea ${at} rows="2" placeholder="${esc(q.ph)}">${esc(v)}</textarea>`;
    else inner = `<input ${at} value="${esc(v)}" placeholder="${esc(q.ph)}" autocomplete="off" ${q.t ? 'inputmode="decimal"' : ''} ${q.people ? 'list="wzpeople"' : ''}>`;
    return `<div class="field"><label><span>${esc(q.l)}</span>${inner}</label>${q.opts ? `<div class="chips">${q.opts.map((o) => `<button type="button" class="chip-btn" data-opt="${k}">${esc(o)}</button>`).join('')}</div>` : ''}</div>`;
  };
  const ok = (k) => !!answerText(k, a, H.ctx);
  const steps = SPEC[id].p.map(([title, ks]) => { const keys = ks.split(' '); return {
    title, tip: Q[keys[0]].tip, missing: () => keys.filter((k) => !ok(k)).map((k) => Q[k].l),
    draw: (root) => {
      root.innerHTML = `${keys.map(field).join('')}<datalist id="wzpeople">${H.people.map((p) => `<option value="${esc(p.name)}">`).join('')}</datalist>`;
      root.querySelectorAll('[data-q]').forEach((el) => el.addEventListener(el.type === 'date' ? 'change' : 'input', () => {
        const k = el.dataset.q; if (el.dataset.k) a[k] = { ...(a[k] || {}), [el.dataset.k]: el.value }; else a[k] = el.value; apply();
      }));
      root.querySelectorAll('[data-opt]').forEach((b) => { b.onclick = () => { const el = root.querySelector(`[data-q="${b.dataset.opt}"]`); el.value = b.textContent; a[b.dataset.opt] = b.textContent; apply(); el.focus(); }; });
    },
  }; });
  if (d.type === 'order' && d.groups?.length) steps.push({
    title: 'ใครอยู่คณะไหน?', tip: 'เลือกตามลำดับ คนแรกเป็นประธานหรือหัวหน้า ระบบใส่หน้าที่ให้ แก้ต่อบนกระดาษได้',
    missing: () => d.groups.filter((g) => !g.members.length).map((g) => g.title),
    draw: function drawG(root) {
      const G = (a.groups ||= []);
      root.innerHTML = d.groups.map((g, i) => `<div class="group"><b>${esc(g.title)}</b><ol class="wiz-mem">${g.members.map((m, j) => {
        const x = j - (g.members.length - (G[i] || []).length);
        return `<li>${esc(m.name)}${m.role ? ` <small>${esc(m.role)}</small>` : ''}${x >= 0 ? ` <button type="button" class="btn ghost small" data-del="${i}:${x}" aria-label="เอา ${esc(m.name)} ออก">✕</button>` : ''}</li>`; }).join('')}</ol>
        <select data-add="${i}" aria-label="เพิ่มชื่อใน ${esc(g.title)}"><option value="">+ เพิ่มชื่อ</option>${H.people.filter((p) => !g.members.some((m) => m.name === p.name)).map((p) => `<option>${esc(p.name)}</option>`).join('')}</select></div>`).join('');
      const again = () => { apply(); const y = root.closest('.wiz').scrollTop; drawG(root); root.closest('.wiz').scrollTop = y; };
      root.querySelectorAll('[data-add]').forEach((s) => { s.onchange = () => { (G[+s.dataset.add] ||= []).push(s.value); for (let i = 0; i < d.groups.length; i++) G[i] ||= []; again(); }; });
      root.querySelectorAll('[data-del]').forEach((b) => { b.onclick = () => { const [i, j] = b.dataset.del.split(':'); G[+i].splice(+j, 1); again(); }; });
    },
  });
  steps.push({
    title: 'ตรวจก่อนเสร็จ', tip: 'กด "เสร็จสิ้น" แล้วแก้ถ้อยคำต่อบนกระดาษได้',
    draw: (root) => {
      const n = findHoles(d).length; const mark = (s) => esc(s).replace(/\.{3,}/g, '<mark>...</mark>');
      root.innerHTML = `<div class="field"><label><span>ลงวันที่เอกสาร</span><input type="date" id="wzdate" value="${esc(d.date)}"></label></div>
        <div class="auto-box wiz-pv"><b>เรื่อง</b> ${mark(d.subject)}<br>${d.paras.map(mark).join('<br>')}${(d.groups || []).map((g) => `<br><b>${esc(g.title)}</b> ${g.members.map((m) => esc(m.name)).join(', ') || '<mark>ยังไม่มีชื่อ</mark>'}`).join('')}<br>${d.closing.map(mark).join('<br>')}<br><b>ลงนาม</b> ${esc(d.signer?.name)}</div>
        <p class="${n ? 'wiz-miss' : 'muted small'}">${n ? `ยังขาด ${toThaiDigits(n)} ช่อง (จุด "...") เติมบนกระดาษทีหลังได้` : '✓ ครบทุกช่องแล้ว'}</p>`;
      root.querySelector('#wzdate').onchange = (e) => { d.date = e.target.value || d.date; H.changed(); };
    },
  });
  return steps;
}

// ---------- ชุดเบิก ----------
function claimSteps(ui) {
  const { H, body } = ui; const d = H.doc();
  const T = () => d.trips || []; const nT = (i) => (T().length > 1 ? ` รายการที่ ${toThaiDigits(i + 1)}` : '');
  const each = (f) => T().flatMap((t, i) => f(t).map((m) => m + nT(i)));
  const has = (v) => !!cleanText(String(v ?? ''));
  const card = (k) => (root) => { root._only = null; drawClaimEditor(root, H, [k]); };
  const ensure = () => { if (!T().length) { (d.trips ||= []).push(blankTrip(d)); syncLinks(d); H.changed(); } };
  const steps = [
    { title: 'ไปงานอะไร?', tip: H.hint?.from ? `เติมให้จากชุดเบิกล่าสุดแล้ว: ${H.hint.from} ตรวจอีกครั้งในขั้นถัดไป` : 'หยิบหนังสือเชิญมาดูประกอบ จะกรอกได้เร็วขึ้น', draw: (r) => { card('w1')(r); r.querySelector('[data-p="parts"]')?.addEventListener('change', () => ui.steps(claimSteps(ui))); }, missing: () => (has(d.eventName) ? [] : ['ชื่องาน']) },
    ...(d.parts === 'b' ? [] : [{ title: 'ใช้เงินโครงการไหน?', tip: 'ข้อมูลโครงการดูจากแผนปฏิบัติการ ถ้ายอดเงินไม่แน่ใจให้ถามงานแผนงาน',
      draw: (r) => {
        card('w2')(r); const rem = H.hint?.rem; if (rem === undefined) return;
        const b = document.createElement('div'); b.className = 'auto-box';
        b.innerHTML = `ครั้งก่อนเหลือ <b>${esc(fmtNum(rem))}</b> บาท ถ้ายังไม่มีใครใช้เงินเพิ่ม <button type="button" class="btn small">ใช้ยอดนี้</button>`;
        b.querySelector('button').onclick = () => { d.remainingBefore = String(rem); H.changed(); ui.redraw(); };
        r.querySelector('.card').append(b);
      }, missing: () => [!has(d.project) && 'โครงการ', !has(d.remainingBefore) && 'เงินคงเหลือ'].filter(Boolean) }]),
    { title: 'ไปวันไหน ที่ไหน?', tip: 'ใส่เวลาตามจริง เพราะใช้นับเบี้ยเลี้ยง', draw: (r) => { ensure(); card('w3')(r); }, missing: () => each((t) => [!t.date && 'วันที่', !has(t.venue) && 'สถานที่'].filter(Boolean)) },
    { title: 'ใครไปบ้าง?', tip: 'ครูคนแรกเป็นผู้ขอเบิก', draw: (r) => { ensure(); card('w4')(r); }, missing: () => each((t) => ((t.teachers || []).some((x) => has(x.name)) ? [] : ['ครูอย่างน้อย ๑ คน'])) },
    { title: 'ไปรถใคร?', tip: 'ไม่ได้ใช้รถส่วนตัว ให้กด ✕ เอารถออก แล้วกด "ข้ามไปก่อน"', draw: (r) => { ensure(); card('w5')(r); }, missing: () => each((t) => carsOf(d, t).flatMap((v) => [!has(v.plate) && 'ทะเบียนรถ', !num(v.km) && 'ระยะทาง'].filter(Boolean))) },
    { title: 'สรุปก่อนเสร็จ', tip: 'กด "เสร็จสิ้น" แล้วตรวจและแก้บนกระดาษได้ทุกช่อง', draw: drawSum },
  ];
  function drawSum(root) {
    root._only = null; syncLinks(d);
    const adv = claimAdvice(d); const err = checkClaim(d).filter((x) => x.level === 'error');
    root.innerHTML = `<div class="auto-box">${d.parts === 'b' ? '' : `ประมาณการ <b>${esc(fmtNum(estimateTotal(d)))}</b> บาท · คงเหลือ <b>${esc(fmtNum(remainingAfter(d)))}</b> บาท<br>`}${d.parts === 'a' ? '' : (d.claims || []).map((c) => `ใบเบิก ${esc(shortDate(c.departDate) || 'ยังไม่ระบุวันที่')} <b>${esc(fmtNum(claimCalc(d, c).total))}</b> บาท · ผู้ขอเบิก ${esc(c.requester?.name || '-')}`).join('<br>')}</div>
      <ul class="issues">${err.map((x) => `<li class="error"><span class="ic">●</span><span class="msg">${esc(x.msg)}</span></li>`).join('')}${adv.map((x) => `<li class="warn"><span class="ic">▲</span><span class="msg">${esc(x.msg)}</span>${x.act ? `<button type="button" class="btn small" data-a="${esc(x.key)}">แก้ให้</button>` : ''}<button type="button" class="btn small ghost" data-ok="${esc(x.key)}">คงไว้</button></li>`).join('')}
      ${err.length || adv.length ? '' : '<li class="ok"><span class="ic">✓</span><span class="msg">ข้อมูลสำคัญครบแล้ว</span></li>'}</ul>`;
    root.querySelectorAll('[data-a],[data-ok]').forEach((b) => { b.onclick = () => { runAdvice(d, b.dataset.a || b.dataset.ok, 'ok' in b.dataset); syncLinks(d); H.changed(); drawSum(root); }; });
  }
  void body; return steps;
}
