// ช่องรอกรอก: จุด "..." ที่ยังต้องเติม + ช่องจำเป็นที่ยังว่าง (บันทึกข้อความ/คำสั่ง)
import { cleanText } from './thai.js';
import { textFields } from './check.js';

export const HOLE = /\.{3,}|…+/g;

// ช่องข้อความทั้งหมด รวมผู้ลงนาม (ต่อจาก textFields ของตัวตรวจ)
function fields(doc) {
  const f = textFields(doc);
  if (!doc.signer) doc.signer = { name: '', position: [] };
  f.push({ label: 'ชื่อผู้ลงนาม', path: 'signer.name', get: () => doc.signer.name, set: (v) => { doc.signer.name = v; } });
  f.push({ label: 'ตำแหน่งผู้ลงนาม', path: 'signer.position', get: () => (doc.signer.position || []).join('\n'), set: (v) => { doc.signer.position = String(v).split('\n').map((x) => x.trim()).filter(Boolean); } });
  return f;
}
// ช่องที่ต้องมีค่า (ถ้าว่างนับเป็นช่องรอกรอก)
const REQUIRED = { memo: ['เรื่อง', 'ส่วนราชการ', 'เรียน', 'ชื่อผู้ลงนาม', 'ตำแหน่งผู้ลงนาม'], order: ['เรื่อง', 'ชื่อหน่วยงานในหัวคำสั่ง', 'ชื่อผู้ลงนาม', 'ตำแหน่งผู้ลงนาม'] };

// คืนรายการ { label, kind: 'dots'|'empty', before, after, field, n } เรียงตามลำดับในเอกสาร
export function findHoles(doc) {
  if (!doc || (doc.type !== 'memo' && doc.type !== 'order')) return [];
  const req = REQUIRED[doc.type];
  const out = [];
  const fs = fields(doc);
  let paraEmpty = !(doc.paras || []).some((p) => cleanText(p) && cleanText(p) !== '[[ขึ้นหน้าใหม่]]');
  for (const f of fs) {
    const v = String(f.get() ?? '');
    if (!cleanText(v)) {
      if (req.includes(f.label)) out.push({ label: f.label, kind: 'empty', before: '', after: '', field: f, n: 0 });
      else if (paraEmpty && /^ย่อหน้าที่/.test(f.label)) { out.push({ label: 'เนื้อหา', kind: 'empty', before: '', after: '', field: f, n: 0 }); paraEmpty = false; }
      continue;
    }
    let n = 0;
    for (const m of v.matchAll(HOLE)) {
      out.push({ label: f.label, kind: 'dots', before: v.slice(Math.max(0, m.index - 24), m.index), after: v.slice(m.index + m[0].length, m.index + m[0].length + 24), field: f, n: n++ });
    }
  }
  return out;
}

// เติมคำตอบลงช่อง: answers[i] คู่กับ holes[i] · คำตอบว่าง = ข้าม · คืนจำนวนช่องที่เติม
export function fillHoles(holes, answers) {
  let done = 0;
  const byField = new Map();
  holes.forEach((h, i) => {
    const a = cleanText(answers[i]);
    if (!a) return;
    if (!byField.has(h.field)) byField.set(h.field, []);
    byField.get(h.field).push({ h, a });
  });
  for (const [f, list] of byField) {
    const empty = list.find((x) => x.h.kind === 'empty');
    if (empty) { f.set(empty.a); done++; continue; }
    const want = new Map(list.map((x) => [x.h.n, x.a]));
    let n = 0;
    f.set(String(f.get() ?? '').replace(HOLE, (m) => { const a = want.get(n++); if (a === undefined) return m; done++; return a; }));
  }
  return done;
}
