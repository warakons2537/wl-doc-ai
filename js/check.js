// ตรวจเอกสารตามกติกา (ไม่ใช้ AI): ช่องที่ยังว่าง จุดที่ต้องเติม คำภาษาพูด รูปแบบย่อหน้าสรุป
// แต่ละข้อ: { level: 'error'|'warn'|'info', msg, fix?: (doc) => void }
import { INVISIBLE, cleanText, toThaiDigits } from './thai.js';
import { AUTHORITY, isCommittee } from './templates.js';

// w = คำที่พบ · rep = คำแทน ('' = ตัดออก, null = แนะนำอย่างเดียว ไม่แก้ให้อัตโนมัติ) · re = รูปแบบค้น
// ภาษาไทยเขียนคำติดกัน จึงกำหนดขอบคำเฉพาะคำที่อาจเป็นส่วนของคำทางการ เช่น "จ้า" ใน "ข้าพเจ้า", "ตอนนี้" ใน "ขั้นตอนนี้"
const TH = 'ก-๛';
const COLLOQUIAL = [
  { w: 'นะครับ', rep: '', re: `นะครับ(?![${TH}])` },
  { w: 'นะคะ', rep: '', re: `นะคะ(?![${TH}])` },
  { w: 'ครับ', rep: '', re: `ครับ(?![${TH}])` },
  { w: 'ค่ะ', rep: '', re: `ค่ะ(?![${TH}])` },
  { w: 'จ้ะ', rep: '', re: `(?<!เ)จ้ะ(?![${TH}])` },
  { w: 'จ้า', rep: '', re: `(?<!เ)จ้า(?![${TH}])` },
  { w: 'เยอะ', rep: 'จำนวนมาก', re: 'เยอะ(?:แยะ)?' },
  { w: 'ได้มั้ย', rep: 'ได้หรือไม่', re: 'ได้มั้ย' },
  { w: 'ได้ไหม', rep: 'ได้หรือไม่', re: 'ได้ไหม' },
  { w: 'ตอนนี้', rep: 'ขณะนี้', re: '(?<!ขั้น|บท)ตอนนี้' },
  { w: 'เพราะว่า', rep: 'เนื่องจาก', re: 'เพราะว่า' },
  { w: 'อยากจะ', rep: 'มีความประสงค์จะ', re: 'อยากจะ' },
  { w: 'ผอ.', rep: 'ผู้อำนวยการ', re: `(?<![${TH}])ผอ\\.(?=\\s|$)`, abbr: true },
  { w: 'ผอ.', rep: null, re: `(?<![${TH}])ผอ\\.(?![\\s]|$)`, abbr: true, note: 'ควรเขียนชื่อตำแหน่งเต็ม เช่น "ผู้อำนวยการโรงเรียน..."' },
  { w: 'รองผอ.', rep: 'รองผู้อำนวยการ', re: 'รองผอ\\.(?=\\s|$)', abbr: true },
  { w: 'รองผอ.', rep: null, re: 'รองผอ\\.(?![\\s]|$)', abbr: true, note: 'ควรเขียนชื่อตำแหน่งเต็ม เช่น "รองผู้อำนวยการโรงเรียน..."' },
  { w: 'รร.', rep: 'โรงเรียน', re: `(?<![${TH}])รร\\.`, abbr: true },
  { w: 'โอเค', rep: null, re: 'โอเค', note: 'ควรใช้คำทางการตามความหมาย เช่น "เห็นชอบ" หรือ "เรียบร้อย"' },
];

// ย่อหน้าสรุปที่ควรใช้ตามเรื่อง
const CLOSING_BY_SUBJECT = [
  [/^ขออนุญาต/, /อนุญาต/, 'จึงเรียนมาเพื่อโปรดพิจารณาอนุญาต'],
  [/^(ขออนุมัติ|ขอเบิก)/, /อนุมัติ/, 'จึงเรียนมาเพื่อโปรดพิจารณาอนุมัติ'],
  [/^รายงาน/, /ทราบ/, 'จึงเรียนมาเพื่อโปรดทราบ'],
  [/^ขอความเห็นชอบ/, /เห็นชอบ/, 'จึงเรียนมาเพื่อโปรดพิจารณาให้ความเห็นชอบ'],
];

// ทุกช่องข้อความในเอกสาร พร้อมฟังก์ชันอ่าน/เขียน (ใช้ร่วมกับการแก้ทีละจุด)
export function textFields(doc) {
  const f = [];
  const add = (label, get, set) => f.push({ label, get, set });
  add('เรื่อง', () => doc.subject, (v) => { doc.subject = v; });
  if (doc.type === 'memo') {
    add('ส่วนราชการ', () => doc.dept, (v) => { doc.dept = v; });
    add('เรียน', () => doc.to, (v) => { doc.to = v; });
  } else add('ชื่อหน่วยงานในหัวคำสั่ง', () => doc.org, (v) => { doc.org = v; });
  (doc.paras || []).forEach((_, i) => add(`ย่อหน้าที่ ${i + 1}`, () => doc.paras[i], (v) => { doc.paras[i] = v; }));
  (doc.groups || []).forEach((g, i) => {
    add(`ชื่อคณะที่ ${i + 1}`, () => g.title, (v) => { g.title = v; });
    (g.duties || []).forEach((_, j) => add(`หน้าที่ของคณะที่ ${i + 1}`, () => g.duties[j], (v) => { g.duties[j] = v; }));
    (g.members || []).forEach((m) => {
      add(`ตำแหน่งในคณะที่ ${i + 1}`, () => m.position, (v) => { m.position = v; });
    });
  });
  (doc.closing || []).forEach((_, i) => add('ย่อหน้าท้าย', () => doc.closing[i], (v) => { doc.closing[i] = v; }));
  return f;
}

// แทนข้อความครั้งแรกที่พบ (ใช้กับข้อเสนอของ AI) คืนค่า true ถ้าแทนได้
export function replaceFirst(doc, find, replace) {
  if (!find) return false;
  for (const fl of textFields(doc)) {
    const v = String(fl.get() ?? '');
    const i = v.indexOf(find);
    if (i >= 0) { fl.set(v.slice(0, i) + replace + v.slice(i + find.length)); return true; }
  }
  return false;
}

const has = (s) => !!cleanText(s);

export function checkDoc(doc) {
  const out = [];
  const E = (msg, fix) => out.push({ level: 'error', msg, fix });
  const W = (msg, fix) => out.push({ level: 'warn', msg, fix });
  const I = (msg) => out.push({ level: 'info', msg });
  // ย่อหน้าขึ้นหน้าใหม่/ตาราง ไม่นับเป็นข้อความเนื้อหาหรือย่อหน้าสรุป
  const prose = (p) => has(p) && p.trim() !== '[[ขึ้นหน้าใหม่]]' && !/^\s*\|/.test(p);
  const paras = (doc.paras || []).filter(prose);
  const closing = (doc.closing || []).filter(prose);

  if (!has(doc.subject)) E('ยังไม่ได้ใส่ "เรื่อง"');
  if (/^\s*เรื่อง\s*/.test(doc.subject || '')) W('ช่องเรื่องไม่ต้องพิมพ์คำว่า "เรื่อง" ซ้ำ', (d) => { d.subject = d.subject.replace(/^\s*เรื่อง\s*/, ''); });
  if (!paras.length) E('ยังไม่มีเนื้อหา');
  if (!has(doc.signer?.name)) W('ยังไม่ได้เลือกผู้ลงนาม (จะพิมพ์เป็นวงเล็บว่างไว้ให้เขียนเอง)');

  if (doc.type === 'memo') {
    if (!has(doc.to)) E('ยังไม่ได้ใส่ "เรียน"');
    if (/^\s*เรียน\s*/.test(doc.to || '')) W('ช่องเรียนไม่ต้องพิมพ์คำว่า "เรียน" ซ้ำ', (d) => { d.to = d.to.replace(/^\s*เรียน\s*/, ''); });
    if (!has(doc.dept)) E('ยังไม่ได้ใส่ "ส่วนราชการ"');
    const last = closing[closing.length - 1] || '';
    // คู่คำ ตามที่...นั้น / บัดนี้...
    const p0 = cleanText(paras[0] || '');
    if (/^ตามที่/.test(p0)) {
      if (!/นั้น$/.test(p0) && !/นั้น\s+บัดนี้/.test(p0)) W('ย่อหน้าที่ขึ้นต้นด้วย "ตามที่" ควรลงท้ายด้วย "นั้น"');
      else if (paras[1] && !/^บัดนี้/.test(cleanText(paras[1]))) W('ย่อหน้าต่อจาก "ตามที่...นั้น" ควรขึ้นต้นด้วย "บัดนี้"');
    }
    if (!closing.length) W('ยังไม่มีย่อหน้าสรุป เช่น "จึงเรียนมาเพื่อโปรดพิจารณา"', (d) => { d.closing = ['จึงเรียนมาเพื่อโปรดพิจารณา']; });
    else if (!/^จึงเรียนมาเพื่อ/.test(last.trim())) W('ย่อหน้าสรุปของบันทึกข้อความควรขึ้นต้นด้วย "จึงเรียนมาเพื่อ..."');
    else {
      const rule = CLOSING_BY_SUBJECT.find(([subj]) => subj.test(cleanText(doc.subject)));
      if (rule && !rule[1].test(last)) {
        W(`เรื่องนี้ควรสรุปว่า "${rule[2]}"`, (d) => {
          const i = d.closing.map((c) => cleanText(c)).lastIndexOf(cleanText(last));
          if (i >= 0) d.closing[i] = rule[2]; else d.closing = [rule[2]];
        });
      }
    }
  } else {
    const authPara = paras.find((p) => p.includes('อาศัยอำนาจ'));
    if (!authPara) W('ยังไม่มีย่อหน้า "อาศัยอำนาจตาม..." ซึ่งคำสั่งต้องมี');
    else if (authPara.includes('อาศัยอำนาจตาม ...')) W('ยังไม่ได้ระบุข้อกฎหมายที่ให้อำนาจ (ตรงคำว่า "อาศัยอำนาจตาม ...")');
    else if (!toThaiDigits(authPara).includes(AUTHORITY.slice(6, 40))) I('ข้อความอำนาจต่างจากแบบที่โรงเรียนใช้ประจำ ตรวจให้ถูกต้องก่อนลงนาม');
    else I('ตรวจข้อความ "อาศัยอำนาจตาม..." ให้ตรงกับกฎหมายปัจจุบันก่อนลงนามทุกครั้ง');
    (doc.groups || []).forEach((g, i) => {
      const n = i + 1;
      if (!has(g.title)) W(`คณะที่ ${n} ยังไม่มีชื่อ`);
      const ms = (g.members || []).filter((m) => has(m.name));
      if (!ms.length) W(`คณะที่ ${n}${has(g.title) ? ` (${g.title})` : ''} ยังไม่มีรายชื่อ`);
      if (isCommittee(g.title)) ms.forEach((m) => { if (!has(m.role)) W(`${m.name} ยังไม่ได้ระบุหน้าที่ในคณะ (เช่น กรรมการ)`); });
      const roles = ms.map((m) => m.role);
      if (ms.length > 1 && !roles.includes('ประธานกรรมการ') && roles.some((r) => /กรรมการ/.test(r || ''))) I(`คณะที่ ${n} ยังไม่มีประธานกรรมการ`);
    });
    if (!closing.some((c) => /^ทั้งนี้/.test(c.trim()))) W('ท้ายคำสั่งควรมี "ทั้งนี้ ตั้งแต่..." เพื่อระบุวันที่มีผล', (d) => { d.closing = [...(d.closing || []).filter(has), 'ทั้งนี้ ตั้งแต่บัดนี้เป็นต้นไป']; });
  }

  // จุดที่ยังต้องเติม และคำภาษาพูด
  const fields = textFields(doc);
  const holes = fields.filter((f) => /\.{3}|…/.test(f.get() || '')).map((f) => f.label);
  if (holes.length) W(`ยังมีจุด "..." ที่ต้องเติม: ${[...new Set(holes)].join(', ')}`);
  for (const { w, rep, re: src, abbr, note } of COLLOQUIAL) {
    const re = new RegExp(src, 'g');
    const kind = abbr ? 'คำย่อ' : 'คำภาษาพูด';
    const hit = fields.find((f) => new RegExp(src).test(f.get() || ''));
    if (!hit) continue;
    if (rep === null) { W(`พบ${kind} "${w}" ใน${hit.label} ${note}`); continue; }
    W(`พบ${kind} "${w}" ใน${hit.label}${rep ? ` ควรใช้ "${rep}"` : ' ควรตัดออก'}`, (d) => {
      for (const f of textFields(d)) f.set(String(f.get() ?? '').replace(re, rep).replace(/ {2,}/g, ' ').trim());
    });
  }
  if (fields.some((f) => INVISIBLE.test(f.get() || ''))) {
    INVISIBLE.lastIndex = 0;
    W('มีอักขระล่องหนที่ติดมาจากการคัดลอก', (d) => { for (const f of textFields(d)) f.set(String(f.get() ?? '').replace(INVISIBLE, '')); });
  }
  INVISIBLE.lastIndex = 0;
  return out;
}
