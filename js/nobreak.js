// ห้ามตัดคำข้ามบรรทัด: ภาษาไทยไม่เว้นวรรคระหว่างคำ Word จึงตัดบรรทัดตามพจนานุกรมของตัวเอง
// ชื่อคน ชื่อสถานที่ คำย่อ ตัวเลขกับหน่วย จึงอาจขาดกลางคำหรือแยกคนละบรรทัด (นาย|วรากร, ตรงต่อ|กิจ)
// วิธีแก้: ไฟล์ Word ใส่จุดตัดบรรทัดล่องหนระหว่างคำ ยกเว้นในกลุ่ม "ห้ามตัด" (doc.noBreak + คำประสม BUILTIN)
// (Word Joiner U+2060 ใช้ไม่ได้: Word บน Mac ไม่ตัดทั้งช่วงระหว่างเว้นวรรค ทำให้บรรทัดถูกยืด) · บนกระดาษในเว็บใช้ white-space: nowrap
// ทุกไฟล์ต้อง import ด้วยเลขเวอร์ชันเดียวกัน (./nobreak.js?v=N) ให้ใช้รายการชุดเดียวกัน · แก้ไฟล์นี้ต้องเพิ่มเลขทุกที่
const C = (n) => String.fromCharCode(n);
const NBSP = C(160);
const TH_DIG = '๐๑๒๓๔๕๖๗๘๙';
const MAX_LEN = 60;                       // กลุ่มยาวเกินไปทำให้บรรทัดก่อนหน้าห่างมาก

export const norm = (s) => String(s ?? '').replace(/[๐-๙]/g, (d) => TH_DIG.indexOf(d))
  .replace(/\*\*|__/g, '').replace(/[\u00A0\s]+/g, ' ').trim();
const reEsc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
// ข้อความ → regex ที่จับได้ทั้งเลขไทย/อารบิก และเว้นวรรคธรรมดา/ไม่ตัดบรรทัด
function phraseSrc(p) {
  return [...norm(p)].map((c) => {
    if (/[0-9]/.test(c)) return `[${c}${TH_DIG[c]}]`;
    if (c === ' ') return '[ \\u00A0]+';
    return reEsc(c);
  }).join('');
}

// ---------- คำประสมในหนังสือราชการ: กันให้อัตโนมัติเสมอ (Word ชอบตัดกลาง เช่น ประจำปี|การศึกษา, เลิศทาง|วิชาการ) ----------
// กลุ่มสั้นที่สุดที่ไม่ควรแยก (กลุ่มยาวทำให้บรรทัดก่อนหน้าถูกยืดเมื่อจัดแบบกระจายไทย)
export const BUILTIN = [
  'ปีการศึกษา', 'ปีงบประมาณ', 'ภาคเรียนที่', 'ครั้งที่', 'ฉบับที่', 'ข้อที่', 'ลำดับที่', 'เลขที่', 'ชั้นปีที่', 'รุ่นที่',
  'ผู้อำนวยการ', 'เขตพื้นที่การศึกษา', 'ขั้นพื้นฐาน', 'ศึกษาธิการ', 'ศิลปหัตถกรรม', 'เลิศทางวิชาการ',
  'ข้าราชการ', 'บุคลากรทางการศึกษา', 'ชำนาญการพิเศษ', 'ชำนาญการ', 'ครูผู้ช่วย', 'วิทยฐานะ',
  'ประธานกรรมการ', 'เลขานุการ', 'คณะกรรมการ', 'งบประมาณ', 'ค่าใช้จ่าย', 'ค่าตอบแทน', 'ค่าใช้สอย', 'ค่าวัสดุ',
  'ค่าครุภัณฑ์', 'ค่าเบี้ยเลี้ยง', 'ค่าพาหนะ', 'ค่าเช่าที่พัก', 'ไปราชการ', 'เงินอุดหนุน', 'พระราชบัญญัติ',
  'เชิงปฏิบัติการ', 'ปฏิบัติการ', 'ปฏิบัติราชการ', 'ปฏิบัติหน้าที่',
];

// ---------- รายการที่ใช้อยู่ (ตั้งก่อนวาดกระดาษ/สร้างไฟล์) ----------
let LIST = []; let RE = null; let RISKY = []; let RISKY_RE = null;
const build = (arr) => {
  const u = [...new Set(arr.map(norm).filter((x) => x.length >= 2 && x.length <= MAX_LEN))].sort((a, b) => b.length - a.length);
  return u.length ? new RegExp(u.map(phraseSrc).join('|'), 'g') : null;
};
// AUTO: ชื่อโรงเรียนและรายชื่อบุคลากร (แอปตั้งให้) กันอัตโนมัติเหมือน BUILTIN
let AUTO = []; let AUTO_SRC = [];
RE = build(BUILTIN);
export function setNoBreak(list) { LIST = Array.isArray(list) ? list : []; RE = build([...LIST, ...AUTO, ...BUILTIN]); }
// ชื่อยาว (เช่น ชื่อโรงเรียน) กันเป็นท่อน: "โรงเรียน" | ชื่อ | "(ชื่อในวงเล็บ)" ให้ขึ้นบรรทัดได้ระหว่างท่อน
const parts = (x) => String(x || '').replace(/^โรงเรียน(?=\S)/, '').split(/(?=\()/).map((y) => y.trim()).filter((y) => y.length >= 2);
export function setAuto(list) { AUTO_SRC = (list || []).filter(Boolean); AUTO = (list || []).filter(Boolean).flatMap((x) => (norm(x).length > 20 ? parts(x) : [x])); RE = build([...LIST, ...AUTO, ...BUILTIN]); }
export function setRisky(list) { RISKY = list || []; RISKY_RE = build(RISKY); }
export const noBreakList = () => LIST;

// ---------- ไฟล์ Word ----------
// Word บน Mac ไม่ตัดคำไทยในไฟล์ที่ระบบสร้าง (ตัดได้แค่ตรงเว้นวรรค) บรรทัดยาวจึงถูกยืดตัวอักษรห่าง
// จึงใส่จุดตัดบรรทัดล่องหน (U+200B) ระหว่างคำไทยเอง ตามการตัดคำของเบราว์เซอร์ (Intl.Segmenter)
// และไม่ใส่ในกลุ่มห้ามตัด (เว้นวรรคในกลุ่มเป็นแบบไม่ตัดบรรทัด) · ทดสอบกับ Word บน Mac จริงแล้ว
export const ZWSP = C(0x200B);
const THL = /[\u0E01-\u0E2E\u0E30-\u0E45\u0E47-\u0E4E]/;        // อักษรไทย (ไม่รวม ฯ ๆ และเลขไทย)
let WSEG = null;
try { WSEG = new Intl.Segmenter('th', { granularity: 'word' }); } catch { WSEG = null; }
export function protectText(s) {
  if (!s) return s;
  s = String(s).replace(/บาท[ ]+(?=\()/g, `บาท${NBSP}`)     // "บาท (จำนวนเงินตัวอักษร)" ไม่แยกบรรทัด
    .replace(/(\.{3}|…)[ ]+(?=บาท)/g, `$1${NBSP}`);            // "... บาท" (ช่องเว้นเติมจำนวนเงิน)
  const prot = [];
  if (RE) {
    RE.lastIndex = 0;
    for (const m of s.matchAll(RE)) prot.push([m.index, m.index + m[0].length]);
    // เว้นวรรคในกลุ่ม → แบบไม่ตัดบรรทัด (ความยาวข้อความเท่าเดิม ตำแหน่งกลุ่มจึงยังใช้ได้)
    if (prot.length) s = s.split('').map((c, k) => (c === ' ' && prot.some(([x, y]) => k > x && k < y) ? NBSP : c)).join('');
  }
  if (!WSEG || !/[\u0E01-\u0E4E]{2}/.test(s)) return s;
  const inProt = (k) => prot.some(([x, y]) => k > x && k < y);
  let out = '';
  for (const { segment, index } of WSEG.segment(s)) {
    if (index > 0 && THL.test(s[index - 1]) && THL.test(s[index]) && !inProt(index)) out += ZWSP;
    out += segment;
  }
  return out;
}

// ---------- กระดาษในเว็บ: ช่วงห้ามตัด (span.nb) และช่วงเสี่ยง (mark.brk) ----------
// esc: ฟังก์ชันแปลงข้อความเป็น HTML ของส่วนที่เหลือ (เช่น ทำเครื่องหมาย "..." ด้วย)
export function markup(s, esc) {
  s = String(s ?? '');
  const spans = [];
  const scan = (re, cls) => {
    if (!re) return;
    re.lastIndex = 0;
    for (const m of s.matchAll(re)) {
      const a = m.index; const b = a + m[0].length;
      if (!spans.some((x) => a < x.b && b > x.a)) spans.push({ a, b, cls });
    }
  };
  scan(RE, 'nb'); scan(RISKY_RE, 'brk');
  if (!spans.length) return esc(s);
  spans.sort((x, y) => x.a - y.a);
  let out = ''; let at = 0;
  for (const x of spans) {
    out += esc(s.slice(at, x.a));
    out += x.cls === 'nb' ? `<span class="nb">${esc(s.slice(x.a, x.b))}</span>`
      : `<mark class="brk" title="อาจถูกตัดคนละบรรทัด · กด ห้ามตัด ได้">${esc(s.slice(x.a, x.b))}</mark>`;
    at = x.b;
  }
  return out + esc(s.slice(at));
}

// ---------- หากลุ่มคำเสี่ยง ----------
const TH = '\u0E01-\u0E4E';           // ตัวอักษร สระ วรรณยุกต์ (ไม่รวมเลขไทย)
const PREFIX = 'นางสาว|นาง|นาย|เด็กชาย|เด็กหญิง|ด\\.ช\\.|ด\\.ญ\\.|ว่าที่ร้อยตรีหญิง|ว่าที่ร้อยตรี|ว่าที่ ร\\.ต\\.|ร\\.ต\\.|ดร\\.|ผศ\\.|รศ\\.|ศ\\.|พระครู|พระ';
// คำที่ขึ้นต้นเหมือนคำนำหน้าแต่ไม่ใช่ชื่อคน
const NOT_NAME = /^(นาย(ก|อำเภอ|ทะเบียน|จ้าง|หน้า|ตรวจ|ช่าง|ทหาร|ร้อย|พัน|สิบ|ด่าน|ประกัน|บ้าน|กอง)|นาง(งาม|ฟ้า|พยาบาล)|พระ(ราช|บรม|บาท|ธรรม|พุทธ|สงฆ์|เจ้า|ภิกษุ|องค์|มหา|ที่นั่ง|ราชบัญญัติ))/;
const UNIT = 'บาท|คน|วัน|ชั่วโมง|ชม\\.|นาที|กิโลเมตร|กม\\.|เมตร|ชุด|เล่ม|รายการ|ครั้ง|ฉบับ|แผ่น|เครื่อง|ห้อง|ปี|เดือน|สัปดาห์|คัน|ลิตร|หน่วย|ชิ้น|ภาคเรียน|คาบ|เปอร์เซ็นต์|ราย|หลัง|โรงเรียน|ท่าน|รูป|ตัว|ลำ|น\\.';
const RULES = [
  ['name', 'ชื่อ-สกุล', new RegExp(`(?<![\u0E01-\u0E4E.])(?:${PREFIX})[ ]?[${TH}]{2,}(?:[ ]+[${TH}]{2,}){1}`, 'g')],
  ['place', 'ชื่อสถานที่', new RegExp(`(?:โรงเรียน)[${TH}()]{2,}(?:\\([${TH} ]+\\))?`, 'g')],
  ['abbr', 'คำย่อ/เลขที่หนังสือ', new RegExp(`(?:ศธ|มท|สธ)[ ]?[0-9๐-๙][0-9๐-๙.]*(?:/[ ]?ว?[ ]?[0-9๐-๙]+)?|(?:[ก-ฮ]{2,5}\\.|[ก-ฮ]\\.[ก-ฮ]{1,3}\\.)(?:[ก-ฮ]{1,3}\\.)*[ ]?[${TH}]{2,}(?:[ ]เขต[ ]?[0-9๐-๙]+)?`, 'g')],
  ['num', 'ตัวเลขกับหน่วย', new RegExp(`[0-9๐-๙][0-9๐-๙,.]*[ ]?(?:${UNIT})(?![${TH}])`, 'g')],
];
// ที่ docx.js ทำให้อยู่แล้ว (วันที่ เวลา น. บาท พ.ศ. ปีการศึกษา): ไม่ต้องเตือน
const AUTO_GLUED = /^[0-9๐-๙][0-9๐-๙,.]*[ ]?(บาท|น\.)$/;

// texts: [{ text, where }] · people: [{ name }] · school: ชื่อโรงเรียน
export function findRisky(texts, { people = [], school = '', protect = LIST } = {}) {
  const prot = [...(protect || []), ...AUTO_SRC, ...BUILTIN].map(norm);
  const covered = (t) => { const n = norm(t); return prot.some((p) => p.includes(n)); };
  const out = new Map();
  const add = (text, kind, label, where) => {
    const t = text.trim();
    if (t.length < 3 || t.length > MAX_LEN || !/ |[\u0E01-\u0E4E]{5,}/.test(t) || covered(t) || AUTO_GLUED.test(t)) return;
    const k = norm(t);
    if ([...out.keys()].some((x) => x !== k && x.includes(k))) return;      // อยู่ในกลุ่มที่ยาวกว่าแล้ว
    for (const x of [...out.keys()]) if (k.includes(x) && x !== k) out.delete(x);
    const r = out.get(k) || { text: t, kind, label, where: new Set(), n: 0 };
    r.n++; if (where) r.where.add(where); out.set(k, r);
  };
  const names = [...new Set(people.map((p) => norm(p.name)).filter((x) => x.includes(' ')))];
  const peopleRe = names.length ? new RegExp(names.map(phraseSrc).join('|'), 'g') : null;
  const schoolN = norm(school);
  for (const { text, where } of texts) {
    const s = String(text ?? '').replace(/\*\*|__/g, '');
    if (!s.trim()) continue;
    if (peopleRe) { peopleRe.lastIndex = 0; for (const m of s.matchAll(peopleRe)) add(m[0], 'name', 'ชื่อ-สกุล', where); }
    if (schoolN && norm(s).includes(schoolN)) {
      const m = new RegExp(phraseSrc(schoolN)).exec(s); if (m) add(m[0], 'place', 'ชื่อสถานที่', where);
    }
    for (const [kind, label, re] of RULES) {
      re.lastIndex = 0;
      for (const m of s.matchAll(re)) {
        if (kind === 'name' && NOT_NAME.test(m[0])) continue;
        add(m[0], kind, label, where);
      }
    }
  }
  return [...out.values()].map((r) => ({ ...r, where: [...r.where] }));
}

// ข้อความทุกช่องในเอกสาร (ทุกชนิด) พร้อมชื่อส่วน
const SKIP = /^(id|tripId|type|parts|dateMode|salute|kind|fund|map|src|file|noBreak|margins|header|footer|watermark|garuda|thaiDigits|memoAuto|notesAuto|bkNoteAuto|prefillBudget|departFrom|returnTo|forWhom|rates|auto|linked|linkV|noClaim|oldDiff|wiz|formId|adviceOk|round)$/;
const WHERE = { subject: 'เรื่อง', paras: 'เนื้อหา', closing: 'ย่อหน้าท้าย', signer: 'ผู้ลงนาม', groups: 'รายชื่อ', to: 'เรียน', dept: 'ส่วนราชการ', claims: 'ชุดเบิก', trips: 'การเดินทาง', signers: 'ผู้ลงนาม', extras: 'ประมาณการ' };
export function docTexts(doc, extra = []) {
  const out = [];
  const walk = (v, top, key) => {
    if (key && SKIP.test(key)) return;
    if (typeof v === 'string') { if (!/^\d{4}-\d{2}-\d{2}$/.test(v) && !/^data:/.test(v)) out.push({ text: v, where: WHERE[top] || 'ข้อมูล' }); return; }
    if (Array.isArray(v)) { v.forEach((x) => walk(x, top, '')); return; }
    if (v && typeof v === 'object') Object.entries(v).forEach(([k, x]) => walk(x, top || k, k));
  };
  walk(doc, '', '');
  return out.concat(extra);
}
