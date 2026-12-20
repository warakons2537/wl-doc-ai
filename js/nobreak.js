// ห้ามตัดคำข้ามบรรทัด: ภาษาไทยไม่เว้นวรรคระหว่างคำ Word จึงตัดบรรทัดตามพจนานุกรมของตัวเอง
// ชื่อคน ชื่อสถานที่ คำย่อ ตัวเลขกับหน่วย จึงอาจขาดกลางคำหรือแยกคนละบรรทัด (นาย|วรากร, ตรงต่อ|กิจ)
// วิธีแก้: กลุ่มคำที่ "ห้ามตัด" (doc.noBreak = รายการข้อความ) ในไฟล์ Word ใส่เว้นวรรคแบบไม่ตัดบรรทัด (U+00A0)
// และ Word Joiner (U+2060) ระหว่างตัวอักษร (ทีละกลุ่มอักษร ไม่แทรกก่อนสระ/วรรณยุกต์) · บนกระดาษในเว็บใช้ white-space: nowrap
// ไฟล์นี้ไม่มีเลขเวอร์ชันใน import โดยตั้งใจ: docx.js หลายเวอร์ชันต้องใช้รายการเดียวกัน
const C = (n) => String.fromCharCode(n);
export const NB_JOIN = C(0x2060);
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

// ---------- รายการที่ใช้อยู่ (ตั้งก่อนวาดกระดาษ/สร้างไฟล์) ----------
let LIST = []; let RE = null; let RISKY = []; let RISKY_RE = null;
const build = (arr) => {
  const u = [...new Set(arr.map(norm).filter((x) => x.length >= 2 && x.length <= MAX_LEN))].sort((a, b) => b.length - a.length);
  return u.length ? new RegExp(u.map(phraseSrc).join('|'), 'g') : null;
};
export function setNoBreak(list) { LIST = Array.isArray(list) ? list : []; RE = build(LIST); }
export function setRisky(list) { RISKY = list || []; RISKY_RE = build(RISKY); }
export const noBreakList = () => LIST;

const graphemes = (s) => {
  try { return [...new Intl.Segmenter('th', { granularity: 'grapheme' }).segment(s)].map((x) => x.segment); } catch { return [...s.replace(/(.)([\u0E31\u0E34-\u0E3A\u0E47-\u0E4E]+)/g, '$1$2\u0001')].join('').split('\u0001'); }
};
const glueOne = (m) => graphemes(m.replace(/ /g, NBSP)).join(NB_JOIN);
// สำหรับไฟล์ Word: ใส่ตัวห้ามตัดในกลุ่มคำที่อยู่ในรายการ
export function protectText(s) {
  if (!RE || !s) return s;
  RE.lastIndex = 0;
  return String(s).replace(RE, glueOne);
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
  const prot = (protect || []).map(norm);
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
const SKIP = /^(id|tripId|type|parts|dateMode|salute|kind|fund|map|src|file|noBreak|margins|header|footer|watermark|garuda|thaiDigits|memoAuto|notesAuto|bkNoteAuto|prefillBudget|departFrom|returnTo|forWhom|rates)$/;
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
