// ชุดเอกสาร "ขออนุมัติใช้เงิน + เบิกค่าเดินทาง" (doc.type = 'claim')
// ช่วง ก ขออนุมัติใช้เงิน: บันทึกข้อความ → หน้าความเห็น/อนุมัติ → ประมาณการค่าใช้จ่าย → แผนที่ระยะทาง
// ช่วง ข เบิกค่าเดินทาง (ต่อการเดินทาง ๑ ครั้ง): แบบ ๘๗๐๘ ส่วนที่ ๑ (๒ หน้า) → บก ๑๑๑ → หลักฐานการจ่ายเงิน ครู → นักเรียน
// สร้างจากแม่แบบ templates/memo.docx เดิม (สไตล์ ครุฑ เลขหน้า) แล้วแบ่ง section ตามหน้า
import { cleanText, toThaiDigits, memoDate, MONTHS, todayISO } from './thai.js';
import { makeText, memoXml, t, esc, textW, latinPieces, arabicFont } from './docx.js?v=10';
import { checkDoc } from './check.js';
import { setNoBreak } from './nobreak.js?v=5';

// ================================================================== ตัวเลขและวันที่
const WORD = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const UNIT = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];
function words6(n) {                      // 0 < n < 1,000,000
  const ds = String(n).split('').map(Number);
  let s = '';
  ds.forEach((d, i) => {
    const pos = ds.length - 1 - i;
    if (!d) return;
    if (pos === 1) s += d === 1 ? 'สิบ' : d === 2 ? 'ยี่สิบ' : `${WORD[d]}สิบ`;
    else if (pos === 0) s += d === 1 && n > 9 ? 'เอ็ด' : WORD[d];
    else s += WORD[d] + UNIT[pos];
  });
  return s;
}
function wordsInt(n) {
  if (n === 0) return '';
  if (n < 1e6) return words6(n);
  const hi = Math.floor(n / 1e6); const lo = n % 1e6;
  return `${wordsInt(hi)}ล้าน${lo ? words6(lo) : ''}`;
}
// ๘๐๔ → แปดร้อยสี่บาทถ้วน · ๑๒.๕๐ → สิบสองบาทห้าสิบสตางค์
export function bahtText(amount) {
  const v = Math.round(Number(amount || 0) * 100);
  const baht = Math.floor(v / 100); const st = v % 100;
  if (!baht && !st) return 'ศูนย์บาทถ้วน';
  return `${baht ? `${wordsInt(baht)}บาท` : ''}${st ? `${wordsInt(st)}สตางค์` : 'ถ้วน'}`;
}
// 7000 → 7,000 · 12.5 → 12.50
export function fmtNum(n) {
  const v = Number(n || 0);
  const r = Math.round(v * 100) / 100;
  const [i, f] = (Number.isInteger(r) ? String(r) : r.toFixed(2)).split('.');
  return i.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (f ? `.${f}` : '');
}
export const num = (v) => { const x = Number(String(v ?? '').replace(/[,\s]/g, '').replace(/[๐-๙]/g, (d) => '๐๑๒๓๔๕๖๗๘๙'.indexOf(d))); return Number.isFinite(x) ? x : 0; };
// เศษสตางค์ (doc.round): down ปัดทิ้ง (ค่าตั้งต้น) · near ๕๐ สตางค์ขึ้นไปปัดขึ้น · none ไม่ปัด
// ปัดทีละรายการ (ค่าน้ำมันต่อคัน เบี้ยเลี้ยง/ที่พักต่อคน) ผลรวมทุกหน้าจึงตรงกัน
export const ROUNDS = [['down', 'ปัดเศษสตางค์ทิ้ง'], ['near', 'ปัดตามหลัก (๕๐ สตางค์ขึ้นไปปัดขึ้น)'], ['none', 'ไม่ปัด (แสดงสตางค์)']];
export function roundBaht(doc, v) {
  const st = Math.round(Number(v || 0) * 100);   // สตางค์
  if (doc?.round === 'none') return st / 100;
  return doc?.round === 'near' ? Math.round(st / 100) : Math.floor(st / 100);
}
const SHORT_M = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
function dp(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  if (!m) return null;
  const Y = +m[1];
  return { y: Y > 2400 ? Y : Y + 543, m: +m[2], d: +m[3], iso };
}
export const fullDate = (iso) => { const p = dp(iso); return p ? `${p.d} ${MONTHS[p.m - 1]} ${p.y}` : ''; };
export const shortDate = (iso, year = true) => { const p = dp(iso); return p ? `${p.d} ${SHORT_M[p.m - 1]}${year ? ` ${p.y}` : ''}` : ''; };
const dayDiff = (a, b) => Math.round((Date.parse(b) - Date.parse(a)) / 86400000);
// "ระหว่างวันที่ ๓ – ๔ ธันวาคม ๒๕๖๙" / "ในวันที่ ๓ ธันวาคม ๒๕๖๙"
export function dateRangeText(isos) {
  const ds = [...new Set(isos.filter((x) => dp(x)))].sort();
  if (!ds.length) return '';
  if (ds.length === 1) return `ในวันที่ ${fullDate(ds[0])}`;
  const a = dp(ds[0]); const b = dp(ds[ds.length - 1]);
  const consecutive = ds.every((x, i) => !i || dayDiff(ds[i - 1], x) === 1);
  if (consecutive) {
    if (a.m === b.m && a.y === b.y) return `ระหว่างวันที่ ${a.d} – ${b.d} ${MONTHS[b.m - 1]} ${b.y}`;
    return `ระหว่างวันที่ ${fullDate(ds[0])} – ${fullDate(ds[ds.length - 1])}`;
  }
  const sameMY = ds.every((x) => dp(x).m === b.m && dp(x).y === b.y);
  const parts = ds.map((x) => (sameMY ? String(dp(x).d) : fullDate(x)));
  return `ในวันที่ ${parts.slice(0, -1).join(', ')} และ ${parts[parts.length - 1]}${sameMY ? ` ${MONTHS[b.m - 1]} ${b.y}` : ''}`;
}
// "07.30" ต่อ "16.30" วันเดียวกัน → { days: 0, hours: 9 }
function minutesOf(date, time) {
  const m = /^(\d{1,2})[.:](\d{2})$/.exec(String(time || '').trim().replace(/[๐-๙]/g, (d) => '๐๑๒๓๔๕๖๗๘๙'.indexOf(d)));
  if (!dp(date) || !m) return null;
  return Date.parse(`${date}T00:00:00Z`) / 60000 + (+m[1]) * 60 + (+m[2]);
}
export function duration(c) {
  const a = minutesOf(c.departDate, c.departTime); const b = minutesOf(c.returnDate, c.returnTime);
  if (a === null || b === null || b < a) return null;
  const h = Math.floor((b - a) / 60);
  return { days: Math.floor(h / 24), hours: h % 24, mins: (b - a) % 60 };
}

// ================================================================== ข้อมูลตั้งต้น
export const FUNDS = [
  ['subsidy', 'เงินอุดหนุนค่าใช้จ่ายในการจัดการศึกษา', 'เงินอุดหนุน'],
  ['free15', 'เงินสนับสนุนการศึกษา (เรียนฟรี ๑๕ ปี)', 'เงินสนับสนุนการศึกษา (เรียนฟรี ๑๕ ปี)'],
  ['income', 'เงินรายได้สถานศึกษา', 'เงินรายได้สถานศึกษา'],
  ['other', 'เงินอื่น ๆ', ''],
];
export const KINDS = [['comp', 'ค่าตอบแทน'], ['use', 'ค่าใช้สอย'], ['mat', 'ค่าวัสดุ'], ['asset', 'ค่าครุภัณฑ์']];
const uid = () => Math.random().toString(36).slice(2, 9);
const nm = (s) => cleanText(s).replace(/\s+/g, ' ');
const NBS = String.fromCharCode(160);
// (ชื่อ) ขีดเส้นประ · ชื่อว่างพิมพ์เส้นประให้เขียนเอง
const paren = (X, name, len = 36) => { const n = nm(name); return R('(') + R(n ? ` ${X.fix(n)} ` : NBS.repeat(len), { u: 'dotted' }) + R(')'); };

// people: [{name, signPosition, tablePosition}] จากรายชื่อบุคลากร · ctx: { school, schoolFull, director, me }
export function blankClaim(ctx, people = []) {
  const find = (re) => people.find((p) => re.test(`${p.tablePosition} ${p.signPosition}`)) || null;
  const byName = (n) => people.find((p) => nm(p.name).replace(/^(นาย|นางสาว|นาง)/, '').includes(n)) || null;
  const pick = (n, re, pos) => { const p = byName(n) || find(re); return { name: p?.name || '', position: pos }; };
  const me = ctx.me || { name: '', position: [] };
  const school = ctx.school || '';
  return {
    type: 'claim', parts: 'all', thaiDigits: true,
    // บันทึกข้อความ
    no: '', date: todayISO(), dateMode: 'full', dept: ctx.schoolFull || school, to: `ผู้อำนวยการ${school}`,
    subject: '', paras: [''], closing: ['จึงเรียนมาเพื่อโปรดพิจารณาอนุมัติ'], memoAuto: true,
    signer: { name: me.name || '', position: [...(me.position || [])] },
    // โครงการ / กิจกรรม
    project: '', activity: '', purpose: 'การพานักเรียนเข้าร่วมการแข่งขัน', eventName: '', eventItems: '',
    schoolYear: '', budgetYear: '',
    refOrg: '', refShort: '', refNo: '', refDate: '',
    fund: 'subsidy', fundOther: '', allocated: '', remainingBefore: '', prefillBudget: true,
    // ค่าใช้จ่าย
    rates: { teacher: 100, student: 50, perKm: 4 }, round: 'down',
    fromPlace: school, district: '', province: '', affiliation: '',
    trips: [], extras: [], mapPrefix: 'ระยะทางไปสถานที่แข่งขัน',
    signers: {
      plan: pick('สุรรัตน์', /แผนงาน/, 'หัวหน้างานแผนงานโรงเรียน'),
      supply: pick('รวีวรรณ', /พัสดุ/, 'เจ้าหน้าที่พัสดุ'),
      finance: pick('พราภรณ์', /การเงิน/, 'เจ้าหน้าที่การเงิน'),
      budgetHead: pick('ปิยะพร', /บริหารงบประมาณ/, 'หัวหน้ากลุ่มงานบริหารงบประมาณ'),
      director: { name: ctx.director?.name || '', position: `ผู้อำนวยการ${school}`, rank: '' },
    },
    claims: [], linkV: 1,
  };
}

export function blankTrip(doc) {
  const me = doc.signer?.name ? [{ name: doc.signer.name, position: (doc.signer.position || [])[0] || '' }] : [];
  // รถ: ใช้คันเดิมของการเดินทางก่อนหน้า (ไม่คัดระยะทาง)
  const prev = (doc.trips || [])[(doc.trips || []).length - 1];
  const vehicles = prev && carsOf(doc, prev).length ? carsOf(doc, prev).map((v) => ({ user: me.some((x) => nm(x.name) === nm(v.user)) ? v.user : '', plate: v.plate, province: v.province, km: '' })) : [{ ...blankCar(), plate: doc.plate || '', province: doc.plateProvince || '' }];
  return { id: uid(), date: '', label: '', title: '', venue: '', vehicles, teachers: me, students: [], map: null };
}

// เติมค่าที่ใช้ซ้ำทุกครั้งในชุดเบิกใหม่ จากชุดเบิกล่าสุด (prev) · คืน { from: รายการที่เติม, rem: เงินคงเหลือหลังใช้ครั้งก่อน (ให้ผู้ใช้ยืนยันเอง) }
export function prefillClaim(doc, prev, ctx, years) {
  Object.assign(doc, { schoolYear: years.schoolYear, budgetYear: years.budgetYear });
  const w = /อำเภอ(\S+)\s+จังหวัด(\S+)/.exec(ctx.schoolFull || ''); if (w) { doc.district = w[1]; doc.province = w[2]; }
  if (!prev) return {};
  const got = []; const take = (keys, label) => { let n = 0; keys.forEach((k) => { if (cleanText(String(prev[k] ?? ''))) { doc[k] = prev[k]; n++; } }); if (n) got.push(label); };
  take(['district', 'province', 'affiliation', 'fromPlace'], 'ที่ตั้งและสังกัด');
  take(['fund', 'fundOther', 'round', 'purpose', 'mapPrefix'], 'ประเภทเงิน');
  if (prev.rates) { doc.rates = { ...doc.rates, ...prev.rates }; got.push('อัตรา'); }
  Object.entries(prev.signers || {}).forEach(([k, v]) => { if (cleanText(v?.name)) doc.signers[k] = JSON.parse(JSON.stringify(v)); }); if (prev.signers) got.push('ผู้ลงนาม');
  const sameYear = String(num(prev.budgetYear)) === years.budgetYear;
  take(['project', 'activity', ...(sameYear ? ['allocated'] : [])], 'โครงการ');
  // ทะเบียนรถ: เฉพาะรถที่ผู้ใช้คนนี้เป็นคนใช้
  const me = bare(ctx.me?.name);
  const car = (prev.trips || []).flatMap((t) => carsOf(prev, t).filter((v) => cleanText(v.plate) && me && bare(v.user || people(t.teachers)[0]?.name) === me)).pop();
  if (car) { doc.plate = car.plate; doc.plateProvince = car.province; got.push('ทะเบียนรถ'); }
  const rem = sameYear && prev.parts !== 'b' && cleanText(String(prev.remainingBefore ?? '')) ? remainingAfter(prev) : undefined;
  return { from: got.join(' '), rem: rem > 0 ? rem : undefined };
}

// ================================================================== รถที่ใช้เดินทาง (หลายคันได้)
// vehicles: [{ user: ชื่อผู้ใช้รถ ('' = ผู้ขอเบิก/ครูคนแรก), plate, province, km: ระยะทางไป-กลับ, note?: หมายเหตุ บก ๑๑๑ ที่พิมพ์เอง }]
export const blankCar = () => ({ user: '', plate: '', province: '', km: '' });
// x = การเดินทางหรือชุดเบิก · เอกสารเก่า (ก่อนมี vehicles) ใช้ทะเบียนของทั้งชุดกับ km/cars เดิม
export function carsOf(doc, x) {
  if (Array.isArray(x?.vehicles)) return x.vehicles;
  const n = x?.cars === undefined ? 1 : Math.min(20, Math.max(0, Math.floor(num(x.cars))));
  return Array.from({ length: n }, (_, i) => ({ user: '', plate: i ? '' : doc.plate || '', province: i ? '' : doc.plateProvince || '', km: x?.km ?? '' }));
}
// แปลงเอกสารเก่าเป็นแบบ vehicles (เรียกตอนเปิดเอกสาร)
export function ensureVehicles(doc) {
  [doc.trips, doc.claims].filter(Array.isArray).forEach((arr) => arr.forEach((x) => {
    if (Array.isArray(x.vehicles)) return;
    x.vehicles = carsOf(doc, x); delete x.km; delete x.cars;
  }));
  return doc;
}

// ================================================================== ไปแบบค้างคืน (ใบเบิกใบเดียว)
// tr.stay: { on, endDate, out, back, mealDays ('' = นับให้), type: จ่ายจริง/เหมาจ่าย, rate: บาท/คน/คืน, who: teacher|all }
const DAY = 86400000;
const addDays = (iso, n) => new Date(Date.parse(`${iso}T00:00:00Z`) + n * DAY).toISOString().slice(0, 10);
export const blankStay = (tr) => ({ endDate: dp(tr.date) ? addDays(tr.date, 1) : '', out: '07.30', back: '16.30', mealDays: '', type: 'จ่ายจริง', rate: '', who: 'teacher' });
// นับวันเบี้ยเลี้ยงกรณีพักแรม: ๒๔ ชั่วโมง = ๑ วัน เศษเกิน ๑๒ ชั่วโมงนับเพิ่มอีก ๑ วัน
export const stayMealDays = (dur) => (dur ? dur.days + (dur.hours * 60 + dur.mins > 720 ? 1 : 0) : 0);
export function stayOf(tr, doc) {                   // null = ไปเช้าเย็นกลับ หรือวันที่ยังไม่ครบ
  const s = tr?.stay; if (!s?.on || !dp(tr.date) || !dp(s.endDate) || s.endDate <= tr.date) return null;
  const nights = dayDiff(tr.date, s.endDate);
  const dur = duration({ departDate: tr.date, departTime: s.out, returnDate: s.endDate, returnTime: s.back });
  const auto = stayMealDays(dur); const days = cleanText(String(s.mealDays ?? '')) ? num(s.mealDays) : auto;
  const heads = people(tr.teachers).length + (s.who === 'all' ? people(tr.students).length : 0);
  const each = roundBaht(doc, num(s.rate) * nights);
  return { nights, dur, auto, days, heads, each, total: Math.round(each * heads * 100) / 100, endDate: s.endDate };
}
// ทุกวันที่เดินทาง (ค้างคืนนับทุกวันจนถึงวันกลับ)
export const tripDates = (doc) => (doc.trips || []).flatMap((tr) => { const st = stayOf(tr); return st ? Array.from({ length: Math.min(st.nights, 60) + 1 }, (_, i) => addDays(tr.date, i)) : [tr.date]; });

// ================================================================== เชื่อมชุดเบิกกับการเดินทาง (๑ การเดินทาง = ๑ ชุดเบิก)
// c.linked = true: ครู นักเรียน รถ วันที่ไป สถานที่ อัตรา มาจากการเดินทางเสมอ · false = ผู้ใช้แยกแก้เอง
// ช่องใน SOFT ตามการเดินทางจนกว่าผู้ใช้จะพิมพ์แก้เอง (c.auto = ค่าที่ระบบใส่ให้ล่าสุด)
// tr.claimOff = ผู้ใช้ลบชุดเบิกของการเดินทางนี้แล้ว ไม่ต้องสร้างให้อีก
const STAY0 = { departTime: '07.30', returnTime: '16.30', mealDays: 1, lodgingType: '', lodgingDays: '', lodgingAmount: '' };   // ค่าตั้งต้นเมื่อไม่ค้างคืน
const HARD = ['departDate', 'toPlaceFull', 'teachers', 'students', 'vehicles', 'perKm', 'teacherRate', 'studentRate', 'lodgingEach', 'lodgingWho'];
const SOFT = ['date', 'orderDate', 'returnDate', 'mission', 'toPlace', 'forWhom', 'docs', ...Object.keys(STAY0)];
const pick2 = (o, keys) => Object.fromEntries(keys.map((k) => [k, o[k]]));
const autoOf = (f) => ({ ...pick2(f, SOFT), reqName: f.requester.name, reqPos: f.requester.position });
const same = (a, b) => String(a ?? '') === String(b ?? '');
export const isLinked = (c) => c?.linked === true;
function pullFromTrip(doc, c, tr) {
  const f = claimFromTrip(doc, tr); const was = { ...STAY0, ...c.auto }; const now = autoOf(f);
  const cars = c.vehicles || [];
  // หมายเหตุ บก ๑๑๑ ที่พิมพ์เอง ติดไปกับรถคันเดิม
  f.vehicles.forEach((v, i) => {
    const o = cars.find((x) => x.note !== undefined && cleanText(x.plate) && nm(x.plate) === nm(v.plate)) || (cars.length === f.vehicles.length ? cars[i] : null);
    if (o?.note !== undefined) v.note = o.note;
  });
  HARD.forEach((k) => { c[k] = f[k]; });
  SOFT.forEach((k) => { if (same(c[k], was[k])) c[k] = f[k]; });
  const r = c.requester || { name: '', position: '' }; const nameAuto = same(r.name, was.reqName);
  const posAuto = same(r.position, was.reqPos);
  const mine = nameAuto ? f.requester : f.teachers.find((x) => nm(x.name) === nm(r.name));
  c.requester = { name: nameAuto ? now.reqName : r.name, position: posAuto && mine ? mine.position : r.position };
  if (!nameAuto && posAuto) now.reqPos = c.requester.position;
  c.auto = now;
}
// จำนวนวันเบี้ยเลี้ยงของชุดเบิกที่เชื่อมอยู่ เก็บที่การเดินทาง ประมาณการจึงเปลี่ยนตาม
export function mealDaysPath(doc, ci) {
  const c = doc.claims[ci]; const ti = isLinked(c) ? (doc.trips || []).findIndex((x) => x.id === c.tripId) : -1;
  if (ti < 0 || !same(c.mealDays, c.auto?.mealDays ?? 1)) return `claims.${ci}.mealDays`;
  return doc.trips[ti].stay?.on ? `trips.${ti}.stay.mealDays` : `trips.${ti}.mealDays`;
}
export function linkClaim(doc, c) {           // กดเชื่อม: ใช้ข้อมูลจากการเดินทางแทนค่าเดิม (วันที่เขียนแบบและสถานที่ย่อที่แก้ไว้ คงเดิม)
  const tr = tripOf(doc, c); if (!tr) return;
  const f = autoOf(claimFromTrip(doc, tr));
  c.auto = { ...pick2(c, SOFT), reqName: c.requester?.name, reqPos: c.requester?.position, date: f.date, toPlace: f.toPlace, ...pick2(f, Object.keys(STAY0)) };
  c.linked = true; delete c.oldDiff; pullFromTrip(doc, c, tr);
}
export function unlinkClaim(c) { c.linked = false; delete c.auto; delete c.oldDiff; }
export function sortClaims(doc) {             // เรียงชุดเบิกตามลำดับการเดินทาง
  const at = (c) => { const n = (doc.trips || []).findIndex((x) => x.id === c.tripId); return n < 0 ? 999 : n; };
  (doc.claims || []).sort((a, b) => at(a) - at(b));
}
// ไปอีกวัน: คัดลอกการเดินทางเป็นรายการวันถัดไป (ครู นักเรียน รถ ระยะทาง สถานที่ แผนที่เหมือนเดิม)
export function nextDayTrip(tr) {
  const t = JSON.parse(JSON.stringify(tr)); t.id = uid(); delete t.claimOff;
  if (/^\d{4}-\d{2}-\d{2}$/.test(tr.date || '')) t.date = new Date(Date.parse(`${tr.date}T00:00:00Z`) + 86400000).toISOString().slice(0, 10);
  return t;
}
// ทำให้ชุดเบิกตรงกับการเดินทาง (เรียกทุกครั้งที่เอกสารเปลี่ยน เรียกซ้ำได้)
export function syncLinks(doc) {
  if (!Array.isArray(doc.claims)) doc.claims = [];
  const trips = doc.trips || [];
  if (!doc.linkV) {                            // เอกสารเก่า: เชื่อมเฉพาะชุดที่ข้อมูลตรงกันอยู่แล้ว ไม่ทับค่าที่ต่าง
    doc.claims.forEach((c) => {
      const tr = tripOf(doc, c); if (!tr) { c.linked = false; return; }
      const f = claimFromTrip(doc, tr);
      const key = (x) => JSON.stringify([x.departDate || '', nm(x.toPlaceFull), people(x.teachers).map((p) => [nm(p.name), nm(p.position)]), people(x.students).map((p) => nm(p.name)), num(x.perKm), num(x.teacherRate), num(x.studentRate)]);
      c.linked = key(c) === key(f) && sameCars(carsOf(doc, c), f.vehicles);
      if (c.linked) c.auto = autoOf(f); else c.oldDiff = true;
    });
    doc.linkV = 1;
  }
  doc.claims = doc.claims.filter((c) => !isLinked(c) || tripOf(doc, c));     // ลบการเดินทาง → ชุดเบิกที่เชื่อมอยู่หายตาม
  let added = false;
  if (doc.parts !== 'a') trips.forEach((tr) => {
    delete tr.noClaim;                         // v14 เคยกันไม่ให้สร้างในเอกสารเก่า
    if (tr.claimOff || doc.claims.some((c) => c.tripId === tr.id)) return;
    added = true;
    const c = claimFromTrip(doc, tr); doc.claims.push({ ...c, linked: true, auto: autoOf(c) });
  });
  if (added) sortClaims(doc);
  doc.claims.forEach((c) => { if (isLinked(c)) pullFromTrip(doc, c, tripOf(doc, c)); });
  return doc;
}
const sameCars = (a, b) => JSON.stringify(a.map((v) => [bare(v.user), nm(v.plate), nm(v.province), num(v.km)])) === JSON.stringify(b.map((v) => [bare(v.user), nm(v.plate), nm(v.province), num(v.km)]));

// ชุดเบิกค่าเดินทางของการเดินทาง ๑ ครั้ง: คัดลอกข้อมูลจากช่วงขออนุมัติมาให้แก้ต่อได้
export function claimFromTrip(doc, trip, old = {}) {
  const r = doc.rates || {};
  const first = people(trip.teachers)[0] || { name: doc.signer?.name || '', position: (doc.signer?.position || [])[0] || '' };
  const st = stayOf(trip, doc); const last = st ? st.endDate : trip.date;
  const c = {
    id: old.id || uid(), tripId: trip.id,
    date: old.date || last || todayISO(),
    orderText: old.orderText || 'บันทึกข้อความขออนุมัติใช้เงินฯ', orderDate: doc.date || '',
    requester: { name: first.name, position: first.position },
    departFrom: old.departFrom || 'school', returnTo: old.returnTo || 'school',
    departDate: trip.date, departTime: old.departTime || (st && cleanText(trip.stay.out)) || '07.30', returnDate: last, returnTime: old.returnTime || (st && cleanText(trip.stay.back)) || '16.30',
    forWhom: people(trip.teachers).length + people(trip.students).length > 1 ? 'group' : 'self',
    mission: [doc.purpose ? cleanText(doc.purpose).replace(/^การ/, '') : '', cleanText(doc.eventName), cleanText(trip.title)].filter(Boolean).join(' '),
    toPlace: old.toPlace || cleanText(trip.venue), toPlaceFull: cleanText(trip.venue),
    vehicles: carsOf(doc, trip).map((v, _, all) => ({ user: v.user || (all.length > 1 ? cleanText(first.name) : ''), plate: v.plate || '', province: v.province || '', km: v.km ?? '' })), perKm: r.perKm ?? 4,
    teachers: (trip.teachers || []).map((x) => ({ name: x.name, position: x.position })),
    students: (trip.students || []).map((x) => ({ name: x.name })),
    teacherRate: r.teacher ?? 100, studentRate: r.student ?? 50, mealDays: old.mealDays || (st ? st.days : cleanText(String(trip.mealDays ?? '')) ? num(trip.mealDays) : 1),       // trip.mealDays = จำนวนวันที่แก้เองกรณีไม่ค้างคืน
    lodgingType: old.lodgingType || (st?.total ? cleanText(trip.stay.type) : ''), lodgingDays: old.lodgingDays || (st?.total ? st.nights : ''), lodgingAmount: old.lodgingAmount || (st?.total || ''),
    lodgingEach: st?.each || 0, lodgingWho: trip.stay?.who || 'teacher',
    otherText: old.otherText || '', otherAmount: old.otherAmount || '',
    // หลักฐานที่แนบ: เพิ่ม บก ๑๑๑ ตามจำนวนรถที่เกินคันแรก
    docs: (num(old.docs) || 3) + Math.max(1, carsOf(doc, trip).length) - (old.id ? Math.max(1, carsOf(doc, old).length) : 1) + (!old.id && st?.total && trip.stay.type !== 'เหมาจ่าย' ? 1 : 0),
    loanNo: old.loanNo || '-', loanDate: old.loanDate || '-', loanName: old.loanName || '-', loanAmount: old.loanAmount || '-',
    notes: [], notesAuto: true, bkNote: '', bkNoteAuto: true,
  };
  return c;
}

// ================================================================== คำนวณ
const plateFull = (v) => [cleanText(v?.plate), cleanText(v?.province)].filter(Boolean).join(' ');
export const fundName = (doc) => (doc.fund === 'other' ? cleanText(doc.fundOther) : (FUNDS.find((f) => f[0] === doc.fund) || FUNDS[0])[2]);

// แถวประมาณการ: ต่อการเดินทาง = ค่าเบี้ยเลี้ยงครู · นักเรียน · ค่าน้ำมันรถ แล้วตามด้วยรายการอื่น
export function estimateRows(doc) {
  const r = doc.rates || {};
  const rows = [];
  (doc.trips || []).forEach((tr) => {
    const nT = (tr.teachers || []).filter((x) => cleanText(x.name)).length;
    const nS = (tr.students || []).filter((x) => cleanText(x.name)).length;
    const st = stayOf(tr, doc); const days = st ? st.days : cleanText(String(tr.mealDays ?? '')) ? num(tr.mealDays) : 1; const q2 = days === 1 ? {} : { qty2: `× ${fmtNum(days)} วัน` };
    const m2 = st && dp(tr.date).m === dp(st.endDate).m;
    const lb = cleanText(tr.label); const sd = st ? `${m2 ? dp(tr.date).d : shortDate(tr.date, false)} – ${shortDate(st.endDate, false)}` : shortDate(tr.date, false);
    const tag = `(${[lb, sd].filter(Boolean).join(' ')})`;
    if (nT && days) rows.push({ trip: tr.id, what: 'teacher', name: 'ค่าเบี้ยเลี้ยงครู', sub: tag, qty: `${nT} คน`, ...q2, price: num(r.teacher), amount: nT * roundBaht(doc, num(r.teacher) * days), kind: 'use' });
    if (nS && days) rows.push({ trip: tr.id, what: 'student', name: 'ค่าเบี้ยเลี้ยงนักเรียน', sub: tag, qty: `${nS} คน`, ...q2, price: num(r.student), amount: nS * roundBaht(doc, num(r.student) * days), kind: 'use' });
    if (st?.total) rows.push({ trip: tr.id, what: 'lodging', name: 'ค่าเช่าที่พัก', sub: tag, qty: `${st.heads} คน`, qty2: `× ${st.nights} คืน`, price: num(tr.stay.rate), amount: st.total, kind: 'use' });
    carsOf(doc, tr).filter((v) => num(v.km)).forEach((v) => rows.push({ trip: tr.id, what: 'fuel', name: `ค่าน้ำมันรถ ${cleanText(v.plate)}`.trim(), sub: sd ? `(${sd})` : '', qty: `${fmtNum(num(v.km))} กม.`, qty2: '(ไป-กลับ)', price: num(r.perKm), amount: roundBaht(doc, num(v.km) * num(r.perKm)), kind: 'use' }));
  });
  (doc.extras || []).filter((x) => cleanText(x.name)).forEach((x) => {
    const q = num(x.qty); const p = num(x.price);
    rows.push({ what: 'extra', name: cleanText(x.name), sub: '', qty: `${fmtNum(q)} ${cleanText(x.unit)}`.trim(), price: p, amount: roundBaht(doc, q * p), kind: x.kind || 'use' });
  });
  return rows;
}
export const estimateTotal = (doc) => Math.round(estimateRows(doc).reduce((a, x) => a + x.amount, 0) * 100) / 100;
export const remainingAfter = (doc) => Math.round((num(doc.remainingBefore) - estimateTotal(doc)) * 100) / 100;

// ประโยคขออนุญาตใช้รถยนต์ส่วนตัวในบันทึก (รถคันเดียวกันหลายวันนับครั้งเดียว)
function carRequest(doc) {
  const seen = new Set(); const cars = []; let group = false;
  (doc.trips || []).forEach((tr) => {
    const T = people(tr.teachers); if (T.length + people(tr.students).length > 1) group = true;
    carsOf(doc, tr).filter((v) => num(v.km)).forEach((v, i) => {
      const key = plateFull(v) || `?${i}`; if (seen.has(key)) return;
      seen.add(key); cars.push({ plate: plateFull(v), user: nm(v.user || T[0]?.name) });
    });
  });
  if (!cars.length) return '';
  const head = `ในการเดินทางไปราชการครั้งนี้ ข้าพเจ้า${group ? 'และคณะ' : ''}ขออนุญาตใช้รถยนต์ส่วนตัว`;
  if (cars.length === 1) return `${head}${cars[0].plate ? ` หมายเลขทะเบียน ${cars[0].plate}` : ''}`;
  const list = cars.filter((v) => v.plate).map((v) => `หมายเลขทะเบียน ${v.plate}${v.user ? ` (${v.user})` : ''}`);
  if (list.length > 1) list[list.length - 1] = `และ${list[list.length - 1]}`;
  return `${head} จำนวน ${cars.length} คัน${list.length ? ` ได้แก่ ${list.join(' ')}` : ''}`;
}

// ข้อความบันทึกข้อความอัตโนมัติ
export function memoAuto(doc) {
  const total = estimateTotal(doc); const rem = remainingAfter(doc);
  const me = doc.signer || {};
  const proj = cleanText(doc.project); const act = cleanText(doc.activity);
  const sy = cleanText(doc.schoolYear); const projY = proj ? `${proj}${sy ? ` ประจำปีการศึกษา ${sy}` : ''}` : '';
  const verb = cleanText(doc.purpose).replace(/^การ/, '');
  const range = dateRangeText(tripDates(doc));
  const ref = cleanText(doc.refNo) ? `ตามหนังสือ${cleanText(doc.refOrg)} ที่ ${cleanText(doc.refNo)}${doc.refDate ? ` ลงวันที่ ${fullDate(doc.refDate)}` : ''}` : '';
  const subject = `ขออนุมัติใช้เงินเป็นค่าใช้จ่ายใน${cleanText(doc.purpose)}${proj ? ` ในโครงการ${proj}` : ''}${cleanText(doc.schoolYear) ? ` ประจำปีการศึกษา ${cleanText(doc.schoolYear)}` : ''}${cleanText(doc.budgetYear) ? ` ปีงบประมาณ ${cleanText(doc.budgetYear)}` : ''}`;
  const p1 = [
    `เนื่องด้วยข้าพเจ้า ${nm(me.name)} ตำแหน่ง ${nm((me.position || [])[0] || '')}`,
    projY ? `รับผิดชอบโครงการ${projY}` : '', act ? `กิจกรรม${act}` : '',
    'เพื่อดำเนินการและพัฒนาในส่วนที่รับผิดชอบ',
    `โดย${verb}`, cleanText(doc.eventName), cleanText(doc.eventItems), range, ref,
    `จึงมีความประสงค์ขออนุมัติใช้เงินจาก${fundName(doc)} จำนวน ${fmtNum(total)} บาท (${bahtText(total)})`,
  ].filter(Boolean).join(' ');
  const p2 = `เมื่อใช้ครั้งนี้แล้ว${projY ? `โครงการ${projY} ` : ''}เหลือเงินจำนวน ${fmtNum(rem)} บาท (${bahtText(rem)})`;
  return { subject, paras: [p1, carRequest(doc), p2].filter(Boolean) };
}
export const memoView = (doc) => (doc.memoAuto ? { ...doc, ...memoAuto(doc) } : doc);

const people = (arr) => (arr || []).filter((x) => cleanText(x?.name));
export function claimCalc(doc, c) {
  const T = people(c.teachers); const St = people(c.students);
  const tr = num(c.teacherRate); const sr = num(c.studentRate); const days = num(c.mealDays) || 0;
  const mealT = roundBaht(doc, tr * days); const mealS = roundBaht(doc, sr * days);      // ต่อคน
  const meals = Math.round((T.length * mealT + St.length * mealS) * 100) / 100;
  // รถแต่ละคัน (เฉพาะคันที่มีระยะทาง) · idx = ลำดับใน vehicles
  const all = carsOf(doc, c);
  const cars = all.map((v, idx) => {
    const amount = roundBaht(doc, num(v.km) * num(c.perKm)); const legKm = num(v.km) / 2;
    const leg = roundBaht(doc, amount / 2);        // เที่ยวกลับ = ส่วนที่เหลือ ให้รวมแล้วตรงกับยอดของคัน
    const user = nm(v.user) ? T.find((x) => nm(x.name) === nm(v.user)) || { name: v.user, position: '' } : c.requester || {};
    return { idx, plate: plateFull(v), user: { name: nm(user.name), position: nm(user.position) }, km: num(v.km), amount, legKm, leg, legBack: Math.round((amount - leg) * 100) / 100 };
  }).filter((v) => v.amount);
  const sameKm = cars.every((v) => v.km === cars[0].km);
  const perCar = cars.length && sameKm ? cars[0].amount : 0;     // ระยะทางไม่เท่ากัน = ไม่มียอด "คันละ"
  const vehicle = Math.round(cars.reduce((a, v) => a + v.amount, 0) * 100) / 100;
  const lodging = roundBaht(doc, num(c.lodgingAmount)); const other = roundBaht(doc, num(c.otherAmount));
  const total = Math.round((meals + vehicle + lodging + other) * 100) / 100;
  const mealType = [T.length ? `ครู ${T.length} คน ${fmtNum(tr)} บ.` : '', St.length ? `นร. ${St.length} คน ${fmtNum(sr)} บ.` : ''].filter(Boolean).join(' ');
  // หลักฐานการจ่าย: ค่าใช้จ่ายอื่น (และค่าที่พักที่กรอกเป็นยอดรวม) อยู่ในแถวผู้ขอเบิก (คนแรก) · ค่าพาหนะอยู่แถวผู้ใช้รถแต่ละคัน
  // ค่าที่พักคิดต่อคนจากการเดินทาง: อยู่แถวของแต่ละคน
  const each = num(c.lodgingEach); const withSt = c.lodgingWho === 'all';
  const split = each && Math.abs(each * (T.length + (withSt ? St.length : 0)) - lodging) < 0.01;
  const reqName = nm(c.requester?.name || T[0]?.name);
  let reqIdx = T.findIndex((x) => nm(x.name) === reqName); if (reqIdx < 0) reqIdx = 0;
  const carRow = cars.map((v) => { const i = T.findIndex((x) => nm(x.name) === v.user.name); return i < 0 ? reqIdx : i; });
  const tRows = T.map((x, i) => {
    const r = { name: nm(x.name), position: nm(x.position), meal: mealT, lodging: split ? each : i === reqIdx ? lodging : 0, vehicle: cars.reduce((a, v, j) => a + (carRow[j] === i ? v.amount : 0), 0), other: i === reqIdx ? other : 0 };
    r.total = r.meal + r.lodging + r.vehicle + r.other; return r;
  });
  const sLodge = split && withSt ? each : 0;
  const sRows = St.map((x) => ({ name: nm(x.name), position: 'นักเรียน', meal: mealS, lodging: sLodge, vehicle: 0, other: 0, total: mealS + sLodge }));
  const sum = (rows, k) => rows.reduce((a, x) => a + x[k], 0);
  const dur = duration(c);
  return { T, St, meals, cars, sameKm, perCar, vehicle, lodging, other, total, mealType, tRows, sRows, sum, dur };
}
export function claimNotes(doc, c) {
  if (!c.notesAuto) return (c.notes || []);
  const k = claimCalc(doc, c);
  const place = c.departFrom === 'home' ? 'บ้านพัก' : 'โรงเรียน'; const back = c.returnTo === 'home' ? 'บ้านพัก' : 'โรงเรียน';
  const sameDay = c.departDate === c.returnDate;
  const n1 = `ออกจาก${place} วันที่ ${fullDate(c.departDate)} เวลา ${cleanText(c.departTime)} น. กลับถึง${back}${sameDay ? '' : ` วันที่ ${fullDate(c.returnDate)}`} เวลา ${cleanText(c.returnTime)} น.${k.dur ? ` รวม ${k.dur.days ? `${k.dur.days} วัน ` : ''}${k.dur.hours} ชั่วโมง` : ''}`;
  const n2 = !k.vehicle ? '' : k.cars.length === 1
    ? `ใช้รถยนต์ส่วนตัว หมายเลขทะเบียน ${k.cars[0].plate} ระยะทางไป-กลับ ${fmtNum(k.cars[0].km)} กิโลเมตร รายละเอียดตามแนบ บก ๑๑๑`
    : `ใช้รถยนต์ส่วนตัว จำนวน ${k.cars.length} คัน ${k.cars.map((v, i) => `(${i + 1}) หมายเลขทะเบียน ${v.plate} ${v.user.name} ระยะทางไป-กลับ ${fmtNum(v.km)} กิโลเมตร`).join(' ')} รายละเอียดตามแนบ บก ๑๑๑`;
  const n3 = cleanText(doc.refNo) ? `ตามหนังสือ ${cleanText(doc.refShort) || cleanText(doc.refOrg)} ที่ ${cleanText(doc.refNo)}${doc.refDate ? ` ลงวันที่ ${fullDate(doc.refDate)}` : ''}` : '';
  return [n1, n2, n3].filter(Boolean).map((x, i) => `${i + 1}. ${x}`);
}
// หมายเหตุ บก ๑๑๑ ของรถแต่ละคัน (car จาก claimCalc) · ข้อความที่พิมพ์เองของคันแรกอยู่ที่ c.bkNote คันอื่นอยู่ที่ vehicles[].note
export function bkNote(doc, c, car = claimCalc(doc, c).cars[0]) {
  const own = (c.vehicles || [])[car?.idx]?.note;
  if (own !== undefined) return cleanText(own);
  return c.bkNoteAuto || car?.idx ? `ขอเบิกเพียง ${fmtNum(car?.amount)} บาท` : cleanText(c.bkNote);
}
// ชื่อหน้า บก ๑๑๑: มีหลายคันให้บอกว่าคันที่เท่าไร
export const bkLabel = (k, i, date) => `บก ๑๑๑ (${date})${k.cars.length > 1 ? ` คันที่ ${i + 1}` : ''}`;
const tripOf = (doc, c) => (doc.trips || []).find((x) => x.id === c.tripId) || null;

// ลำดับหน้าในไฟล์ที่จะได้ (ใช้แสดงในหน้าตรวจ)
export function pageOrder(doc) {
  const out = [];
  const A = doc.parts !== 'b'; const B = doc.parts !== 'a';
  if (A) {
    out.push('บันทึกข้อความขออนุมัติใช้เงิน', 'หน้าความเห็น/อนุมัติ', 'ประมาณการค่าใช้จ่าย');
    (doc.trips || []).forEach((tr) => out.push(`แผนที่ระยะทาง ${shortDate(tr.date)}${tr.map ? '' : ' (ยังไม่มีภาพ)'}`));
  }
  if (B) (doc.claims || []).forEach((c) => {
    const d = shortDate(c.departDate);
    const k = claimCalc(doc, c);
    out.push(`แบบ ๘๗๐๘ ส่วนที่ ๑ หน้า ๑ (${d})`, `แบบ ๘๗๐๘ ส่วนที่ ๑ หน้า ๒ (${d})`);
    k.cars.forEach((v, i) => out.push(bkLabel(k, i, d)));
    out.push(`หลักฐานการจ่ายเงิน ครู (${d})`);
    if (k.sRows.length) out.push(`หลักฐานการจ่ายเงิน นักเรียน (${d})`);
  });
  return out.map((x) => toThaiDigits(x));
}

// ================================================================== XML ช่วยสร้าง
const NS_PIC = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
function rpr(o = {}) {
  let s = '';
  if (o.font) s += `<w:rFonts w:ascii="${o.font}" w:hAnsi="${o.font}" w:cs="${o.font}" w:eastAsia="${o.font}"/>`;
  if (o.b) s += '<w:b/><w:bCs/>';
  if (o.u) s += `<w:u w:val="${o.u}"/>`;
  if (o.sz) s += `<w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/>`;
  return s ? `<w:rPr>${s}</w:rPr>` : '';
}
const R = (s, o = {}) => (s === '' || s === null || s === undefined ? '' : latinPieces(s).map(([x, latin]) => `<w:r>${rpr(latin && !o.font ? { ...o, font: 'TH SarabunPSK' } : o)}${t(x)}</w:r>`).join(''));
const TAB = (o = {}) => `<w:r>${rpr(o)}<w:tab/></w:r>`;
const DTAB = TAB({ u: 'dotted' });
const BR = '<w:r><w:br/></w:r>';
const PAGE_BR = '<w:r><w:br w:type="page"/></w:r>';
// ช่องเลือก: ☐ ว่าง · ☑ เลือก · ○ ตัวเลือกที่ไม่เลือกในแบบ ๘๗๐๘ (ตามแบบฟอร์ม)
const box = (on, round = false) => `<w:r>${rpr({ sz: 28 })}<w:sym w:font="Wingdings" w:char="${on ? 'F0FE' : round ? 'F0A1' : 'F0A8'}"/></w:r>`;
function P(inner = '', o = {}) {
  let p = '';
  if (o.style) p += `<w:pStyle w:val="${o.style}"/>`;
  if (o.keepNext) p += '<w:keepNext/>';
  if (o.keepLines) p += '<w:keepLines/>';
  if (o.pageBreak) p += '<w:pageBreakBefore/>';
  if (o.border) p += '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>';
  if (o.tabs?.length) p += `<w:tabs>${o.tabs.map(([v, pos, ld]) => `<w:tab w:val="${v}" ${ld ? `w:leader="${ld}" ` : ''}w:pos="${Math.round(pos)}"/>`).join('')}</w:tabs>`;
  if (o.before !== undefined || o.after !== undefined || o.line) p += `<w:spacing w:before="${o.before || 0}" w:after="${o.after || 0}"${o.line ? ` w:line="${o.line}" w:lineRule="${o.lineRule || 'exact'}"` : ''}/>`;
  if (o.left || o.right || o.first || o.hanging) p += `<w:ind w:left="${o.left || 0}" w:right="${o.right || 0}"${o.first ? ` w:firstLine="${o.first}"` : ''}${o.hanging ? ` w:hanging="${o.hanging}"` : ''}/>`;
  if (o.jc) p += `<w:jc w:val="${o.jc}"/>`;
  if (o.sz) p += `<w:rPr><w:sz w:val="${o.sz}"/><w:szCs w:val="${o.sz}"/></w:rPr>`;
  if (o.sect) p += o.sect;
  return `<w:p>${p ? `<w:pPr>${p}</w:pPr>` : ''}${inner}</w:p>`;
}
// ย่อหน้าที่มีช่องกรอกแบบเส้นประ: segs = ['ป้าย', { v: 'ค่า', to: ตำแหน่งแท็บ }, { right: 'ข้อความชิดขวา' }, ...]
// วัดความกว้างโดยประมาณ ถ้าข้อความยาวเกินตำแหน่งแท็บ จะไม่ใช้แท็บ (กันบรรทัดแตก)
function fill(segs, X, o = {}) {
  const edge = (o.width || 9071) - 15;
  let x = (o.left || 0) + (o.first || 0);
  const tabs = []; let inner = '';
  for (const s of segs) {
    if (typeof s === 'string') { const v = `${/^\s/.test(s) ? ' ' : ''}${X.fix(s)}${/\s$/.test(s) ? ' ' : ''}`; inner += R(v); x += textW(v); continue; }
    if (s.lbl !== undefined) { const v = X.fix(s.lbl); inner += R(v, { b: true }); x += textW(v); continue; }
    if (s.box !== undefined) { inner += box(s.box, s.round) + R(` ${X.fix(s.text)}`); x += 260 + textW(` ${X.fix(s.text)}`); continue; }
    if (s.gap) { inner += R(' '.repeat(s.gap)); x += 69 * s.gap; continue; }
    if (s.tab !== undefined) { if (x < s.tab - 40) { tabs.push(['left', s.tab]); inner += TAB(); x = s.tab; } else { inner += R(' '); x += 69; } continue; }
    if (s.right !== undefined) { const v = X.fix(s.right); tabs.push(['right', edge]); inner += TAB() + R(v, s.b ? { b: true } : {}); x = edge; continue; }
    if (s.v !== undefined) {
      const raw = s.raw ? X.raw(s.v) : X.fix(s.v);
      const v = ` ${raw === '' ? '' : raw} `;
      inner += R(v, { u: 'dotted' }); x += textW(v);
      const to = Math.min(s.to || 0, edge);
      if (to && x < to - 40) { tabs.push(['left', to]); inner += DTAB; x = to; } else inner += R(' ');
      if (to && x >= edge - 40) x = 0;
    }
  }
  return P(inner, { ...o, tabs: [...(o.tabs || []), ...tabs] });
}

// ตาราง: cols = [กว้าง twip], rows = [{ cells: [{ w, span, vm, p: xml, vAlign, borders }], h, hRule, header }]
function table(cols, rows, o = {}) {
  const bd = o.borders === false ? '<w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders>'
    : `<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideH w:val="${o.noInsideH ? 'nil' : 'single'}" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>`;
  const mar = o.mar ?? 85;
  const W = cols.reduce((a, b) => a + b, 0);
  const trs = rows.map((r) => {
    let ci = 0;
    const tcs = r.cells.map((c) => {
      const span = c.span || 1; const w = cols.slice(ci, ci + span).reduce((a, b) => a + b, 0); ci += span;
      let pr = `<w:tcW w:w="${w}" w:type="dxa"/>`;
      if (span > 1) pr += `<w:gridSpan w:val="${span}"/>`;
      if (c.vm) pr += c.vm === 'restart' ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>';
      if (c.borders) pr += `<w:tcBorders>${c.borders}</w:tcBorders>`;
      if (c.vAlign) pr += `<w:vAlign w:val="${c.vAlign}"/>`;
      return `<w:tc><w:tcPr>${pr}</w:tcPr>${c.p || P()}</w:tc>`;
    }).join('');
    const trPr = `${r.cantSplit === false ? '' : '<w:cantSplit/>'}${r.h ? `<w:trHeight w:val="${r.h}" w:hRule="${r.hRule || 'atLeast'}"/>` : ''}${r.header ? '<w:tblHeader/>' : ''}`;
    return `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${tcs}</w:tr>`;
  }).join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="${W}" w:type="dxa"/>${o.ind ? `<w:tblInd w:w="${o.ind}" w:type="dxa"/>` : ''}${bd}<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="${mar}" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="${mar}" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr>`
    + `<w:tblGrid>${cols.map((c) => `<w:gridCol w:w="${c}"/>`).join('')}</w:tblGrid>${trs}</w:tbl>`;
}
const C = (p, o = {}) => ({ p, ...o });
const PC = (s, X, o = {}) => P(R(s === '' ? '' : X.fix(String(s)), o.r || {}), { jc: o.jc || 'center', ...o });

// section: hdr 'num' = เลขหน้า "- ๒ -" ที่หัวกระดาษ (หน้าแรกของ section ไม่มีถ้า titlePg) · 'none' = ไม่มี
function sect({ hdr = 'none', titlePg = false, start, land = false, top = 1418 }) {
  const refs = hdr === 'num'
    ? `<w:headerReference w:type="default" r:id="rIdHdr1"/><w:headerReference w:type="first" r:id="rIdHdr2"/>`
    : `<w:headerReference w:type="default" r:id="rIdHdr2"/><w:headerReference w:type="first" r:id="rIdHdr2"/>`;
  const sz = land ? '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>' : '<w:pgSz w:w="11906" w:h="16838"/>';
  return `<w:sectPr>${refs}<w:type w:val="nextPage"/>${sz}<w:pgMar w:top="${top}" w:right="1134" w:bottom="1134" w:left="1701" w:header="567" w:footer="567" w:gutter="0"/>${start ? `<w:pgNumType w:start="${start}"/>` : ''}<w:cols w:space="708"/>${titlePg ? '<w:titlePg/>' : ''}<w:docGrid w:linePitch="435"/></w:sectPr>`;
}
const sectBreak = (s) => P('', { line: 20, sz: 2, sect: s });

// ลงชื่อ ............ คำลงท้าย / (ชื่อ) / ตำแหน่ง ... (กลุ่มลายเซ็นในหน้าเต็ม)
function signLines(X, { name, pos, posLabel = false, tail = '', left = 3402, width = 9071, date = null, gap = 2, dateLine = false, dots = true }) {
  const out = [];
  for (let i = 0; i < gap; i++) out.push(P('', { keepNext: true }));
  const tailW = tail ? textW(X.fix(tail)) + 60 : 0;
  out.push(P(R('ลงชื่อ') + DTAB + R(X.fix(tail)), { left, keepNext: true, tabs: [['left', width - tailW]] }));
  const n = nm(name);
  out.push(P(dots || !n ? paren(X, n) : R(`(${X.fix(n)})`), { left, right: tailW, jc: 'center', keepNext: true }));
  if (pos !== undefined && pos !== null) {
    out.push(posLabel ? P(R('ตำแหน่ง') + R(` ${X.fix(pos)} `, { u: 'dotted' }), { left, right: tailW, jc: 'center', keepNext: !!(date || dateLine) })
      : P(R(X.fix(pos)), { left, right: tailW, jc: 'center', keepNext: !!(date || dateLine) }));
  }
  if (date) out.push(P(R(X.raw(date)), { left, right: tailW, jc: 'center' }));
  if (dateLine) out.push(P(R('วันที่') + DTAB, { left, tabs: [['left', width - tailW - 15]] }));
  return out.join('');
}

// ================================================================== หน้าความเห็น/อนุมัติ
const CW = 4535;                         // ครึ่งตาราง ๘ ซม.
const IN = 284;                          // เยื้องตัวเลือก ๐.๕ ซม.
function cellSign(X, s, { rank = '', label = true } = {}) {
  const right = CW - 2 * 85 - 40;
  const out = [P(''), P('')];
  if (rank) out.push(P(R(X.fix(rank)), { left: 567 }));
  out.push(P((label ? R('ลงชื่อ') : '') + DTAB, { left: 567, tabs: [['left', right - 300]] }));
  out.push(nm(s?.name) ? PC(`(${nm(s.name)})`, X) : P(paren(X, '', 30), { jc: 'center' }));
  out.push(PC(nm(s?.position), X));
  out.push(PC('วันที่..........เดือน....................พ.ศ...............', X));
  return out.join('');
}
function approvalPage(doc, X) {
  const S = doc.signers || {};
  const pre = !!doc.prefillBudget;
  const total = estimateTotal(doc);
  const right = CW - 2 * 85 - 40;
  const opt = (on, text, o = {}) => P(box(on) + R(` ${X.fix(text)}`) + (o.dots ? DTAB : ''), { left: o.left ?? IN, tabs: o.dots ? [['left', right]] : [] });
  const money = (label, v) => P(R(X.fix(label)) + R(v === '' ? '  ' : ` ${X.raw(fmtNum(v))} `, { u: 'dotted' }) + DTAB + R(' บาท'), { tabs: [['left', right - textW(' บาท') - 30]] });
  const fundOn = (k) => pre && doc.fund === k;
  const L1 = [
    P(R('ความเห็นของหัวหน้าแผนงานโรงเรียน', { b: true })),
    P(box(false) + R(' มีในแผน') + TAB() + box(false) + R(' ไม่มีในแผน'), { left: IN, tabs: [['left', 2268]] }),
    opt(false, 'งานนโยบาย', { dots: true }),
    P(R('โดยใช้เงินจาก')),
    opt(fundOn('subsidy'), FUNDS[0][1]), opt(fundOn('free15'), FUNDS[1][1]), opt(fundOn('income'), FUNDS[2][1]),
    P(box(fundOn('other')) + R(' เงินอื่น ๆ') + R(pre && doc.fund === 'other' ? ` ${X.fix(doc.fundOther)} ` : ' ', { u: 'dotted' }) + DTAB, { left: IN, tabs: [['left', right]] }),
    money('งบประมาณที่ได้รับการจัดสรร', pre && cleanText(String(doc.allocated)) ? num(doc.allocated) : ''),
    money('ปัจจุบันงบประมาณคงเหลือ', pre && cleanText(String(doc.remainingBefore)) ? num(doc.remainingBefore) : ''),
    money('งบประมาณที่ขอดำเนินการครั้งนี้', pre ? total : ''),
    opt(false, 'งปม. เหลือพอดำเนินการ'), opt(false, 'งปม. ไม่พอดำเนินการ'),
    P(R('เห็นควร') + DTAB, { left: 851, tabs: [['left', right]] }),
    cellSign(X, S.plan),
  ].join('');
  const R1 = [
    P(R('ความเห็นของหัวหน้ากลุ่มงานบริหารงบประมาณ', { b: true })),
    opt(false, 'ทราบ เห็นควรอนุมัติ'), opt(false, 'ไม่ควรอนุมัติ'),
    P(R('เพราะ') + DTAB, { tabs: [['left', right]] }),
    cellSign(X, S.finance),
    P(''),
    P(R('ความเห็นของหัวหน้ากลุ่มงานบริหารงบประมาณ', { b: true })),
    opt(false, 'เห็นควรอนุมัติ โดยมอบพัสดุดำเนินการ'), opt(false, 'ไม่ควรอนุมัติ'),
    P(R('เพราะ') + DTAB, { tabs: [['left', right]] }),
    cellSign(X, S.budgetHead),
  ].join('');
  const L2 = [
    P(R('ความเห็นของเจ้าหน้าที่พัสดุ กลุ่มงานบริหาร', { b: true }) + '<w:r><w:br/></w:r>' + R('งบประมาณ', { b: true })),
    opt(false, 'ทราบ เห็นควรอนุมัติ'), opt(false, 'ไม่ควรอนุมัติ'),
    P(R('เพราะ') + DTAB, { tabs: [['left', right]] }),
    cellSign(X, S.supply),
  ].join('');
  const dir = S.director || {};
  const R2 = [
    P(R('การพิจารณาสั่งการของผู้บริหารโรงเรียน', { b: true })),
    opt(false, 'ทราบ'),
    P(box(false) + R(' อนุมัติ') + TAB() + box(false) + R(' ไม่อนุมัติ'), { left: IN, tabs: [['left', 2268]] }),
    opt(false, 'ความเห็นอื่น ๆ', { dots: true }),
    cellSign(X, dir, { rank: cleanText(dir.rank) }),
  ].join('');
  return table([CW, 9071 - CW], [
    { cells: [C(L1), C(R1)], h: 8650 },
    { cells: [C(L2), C(R2)], h: 5450 },
  ], { mar: 85 });
}

// ================================================================== ประมาณการค่าใช้จ่าย
const EST_COLS = [454, 2041, 1077, 850, 1304, 1134, 1077, 1134];
function estimatePage(doc, X) {
  const rows = estimateRows(doc); const total = estimateTotal(doc);
  const verb = cleanText(doc.purpose);
  const range = dateRangeText(tripDates(doc));
  const inPar = [verb, cleanText(doc.eventName), range].filter(Boolean).join(' ');
  const out = [
    P(R('ประมาณการค่าใช้จ่าย', { b: true, sz: 36 }), { jc: 'center', pageBreak: true, after: 120 }),
    P(R('ชื่อกิจกรรม', { b: true }) + R(` ${[X.fix(cleanText(doc.activity)), inPar ? `(${X.fix(inPar)})` : ''].filter(Boolean).join(' ')}`), { jc: 'thaiDistribute' }),
    P(R('เป็นส่วนหนึ่งของโครงการ', { b: true }) + R(` ${X.fix(cleanText(doc.project))}${cleanText(doc.schoolYear) ? ` ประจำปีการศึกษา ${X.fix(doc.schoolYear)}` : ''}`)),
    P(R('งบประมาณที่ได้รับอนุมัติ', { b: true }) + R(` ${X.raw(fmtNum(num(doc.allocated)))} บาท`), { after: 120 }),
  ];
  const h = (s) => P(R(X.fix(s), { b: true }), { jc: 'center' });
  const head1 = { header: true, cells: [C(h('ที่'), { vm: 'restart', vAlign: 'center' }), C(h('รายการ'), { vm: 'restart', vAlign: 'center' }),
    C(h('จำนวน') + h('หน่วย'), { vm: 'restart', vAlign: 'center' }), C(h('ราคา/') + h('หน่วย'), { vm: 'restart', vAlign: 'center' }), C(h('จำนวนเงิน(บาท)'), { span: 4 })] };
  const head2 = { header: true, cells: [C(P(), { vm: 'c' }), C(P(), { vm: 'c' }), C(P(), { vm: 'c' }), C(P(), { vm: 'c' }), ...KINDS.map(([, n]) => C(h(n)))] };
  const body = rows.map((r, i) => ({
    cells: [
      C(PC(String(i + 1), X)),
      C(P(R(X.fix(r.name))) + (r.sub ? P(R(X.fix(r.sub))) : '')),
      C(PC(r.qty, X) + (r.qty2 ? PC(r.qty2, X) : '')),
      C(PC(fmtNum(r.price), X)),
      ...KINDS.map(([k]) => C(r.kind === k ? P(R(X.raw(fmtNum(r.amount))), { jc: 'right' }) : P())),
    ],
  }));
  const foot = { cells: [C(P(R('รวมทั้งสิ้น', { b: true }), { jc: 'center' }), { span: 4 }), C(P(R(X.raw(`${fmtNum(total)} บาท`), { b: true }), { jc: 'right' }), { span: 4 })] };
  out.push(table(EST_COLS, [head1, head2, ...body, foot], { mar: 57 }));
  out.push(P(R(X.raw(`(${bahtText(total)})`)), { jc: 'right' }));
  out.push(signLines(X, { name: doc.signer?.name, pos: `ตำแหน่ง ${nm((doc.signer?.position || [])[0] || '')}`, tail: 'ผู้ประมาณการค่าใช้จ่าย', left: 2268, gap: 2, dots: false }));
  return out.join('');
}

// ================================================================== แผนที่ระยะทาง (๒ ภาพต่อหน้า)
const EMU = 635;                          // twip → EMU
function mapImage(rid, i, w, h) {
  const maxW = 9071 * EMU; const maxH = 5390 * EMU; // ๑๖ × ๙.๕ ซม.
  let cx = maxW; let cy = Math.round((maxW * h) / Math.max(1, w));
  if (cy > maxH) { cy = maxH; cx = Math.round((maxH * w) / Math.max(1, h)); }
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${100 + i}" name="แผนที่ ${i + 1}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks ${NS_PIC} noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic ${NS_PIC}><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${100 + i}" name="map${i + 1}"/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}
function mapPages(doc, X, media) {
  return (doc.trips || []).map((tr, i) => {
    const head = [
      `${cleanText(doc.mapPrefix)} ${cleanText(tr.title)}`.trim(),
      tr.date ? `วันที่ ${fullDate(tr.date)}` : '',
      cleanText(tr.venue),
    ].filter(Boolean);
    const hx = head.map((s, j) => P(R(X.fix(s), { b: true, sz: 36 }), { jc: 'center', keepNext: true, pageBreak: j === 0 && i % 2 === 0, before: j === 0 && i % 2 === 1 ? 480 : 0 })).join('');
    const m = media.find((x) => x.trip === tr.id);
    const img = m ? P(mapImage(m.rid, i, m.w, m.h), { jc: 'center', before: 120 })
      : table([9071], [{ cells: [C(P(R('วางภาพแผนที่ระยะทางที่นี่'), { jc: 'center' }), { vAlign: 'center' })], h: 4800 }]);
    return hx + img;
  }).join('');
}

// ================================================================== แบบ ๘๗๐๘ ส่วนที่ ๑
// จัดรายการลงบรรทัด (ตัดระหว่างรายการเท่านั้น)
function packLines(items, firstW, restW) {
  const lines = [[]]; let w = 0; let cap = firstW;
  for (const it of items) {
    const iw = textW(` ${it}`);
    if (lines[lines.length - 1].length && w + iw > cap) { lines.push([]); w = 0; cap = restW; }
    lines[lines.length - 1].push(it); w += iw;
  }
  return lines.map((l) => l.join(' '));
}
const SEG = typeof Intl !== 'undefined' && Intl.Segmenter ? new Intl.Segmenter('th', { granularity: 'word' }) : null;
function thTokens(text) {
  const out = [];
  String(text).split(' ').forEach((chunk, ci) => {
    if (!chunk) return;
    const k = chunk.indexOf(NBS);
    const head = k < 0 ? chunk : chunk.slice(0, k); const tail = k < 0 ? '' : chunk.slice(k);
    const words = SEG && head ? [...SEG.segment(head)].map((x) => x.segment) : [head];
    if (tail) { if (words.length) words[words.length - 1] += tail; else words.push(tail); }
    words.forEach((w, wi) => out.push({ w, sp: wi === 0 && ci > 0 && out.length > 0 }));
  });
  return out;
}
// แบ่งข้อความเป็นบรรทัดตามความกว้างโดยประมาณ (ข้อความที่ fix แล้ว)
function wrapLines(text, firstW, restW) {
  const lines = ['']; let cap = firstW;
  for (const t of thTokens(text)) {
    const cur = lines[lines.length - 1];
    const add = (t.sp && cur ? ' ' : '') + t.w;
    if (cur && textW(cur + add) > cap) { lines.push(t.w); cap = restW; } else lines[lines.length - 1] = cur + add;
  }
  return lines;
}
const brJoin = (lines, o = {}) => lines.map((l) => R(l, o)).join('<w:r><w:br/></w:r>');
function form8708(doc, c, X) {
  const k = claimCalc(doc, c);
  const school = cleanText(doc.fromPlace) || '';
  const schoolShort = school.replace(/^โรงเรียน/, '');
  const p = dp(c.date) || {};
  const out = [];
  out.push(fill(['สัญญาเงินยืมเลขที่', { v: c.loanNo, to: 4300 }, 'วันที่', { v: c.loanDate, to: 7600 }, { right: 'ส่วนที่ ๑' }], X));
  out.push(fill(['ชื่อผู้ยืม', { v: c.loanName, to: 4300 }, 'จำนวนเงิน', { v: c.loanAmount, to: 7050 }, 'บาท', { right: 'แบบ ๘๗๐๘' }], X));
  out.push(P(R('ใบเบิกค่าใช้จ่ายในการเดินทางไปราชการ', { b: true, sz: 36 }), { jc: 'center', before: 120, after: 120 }));
  out.push(fill(['ที่ทำการ', { v: school, to: 9071 }], X, { left: 4536 }));
  out.push(fill(['วันที่', { v: p.d ? String(p.d) : '', to: 5900, raw: true }, 'เดือน', { v: p.m ? MONTHS[p.m - 1] : '', to: 7700 }, 'พ.ศ.', { v: p.y ? String(p.y) : '', to: 9071, raw: true }], X, { left: 4536 }));
  out.push(P(R('เรื่อง') + TAB() + R('ขออนุมัติเบิกค่าใช้จ่ายในการเดินทางไปราชการ'), { before: 120, tabs: [['left', 680]] }));
  out.push(P(R('เรียน') + TAB() + R(X.fix(cleanText(doc.to))), { tabs: [['left', 680]] }));
  // ตามคำสั่ง/บันทึก ... ลงวันที่ ... ได้อนุมัติให้
  const od = c.orderDate ? shortDate(c.orderDate) : '';
  const lineW = 1417 + textW(X.fix(`ตามคำสั่ง/บันทึก  ${cleanText(c.orderText)}  ลงวันที่  ${od}  ได้อนุมัติให้`));
  out.push(fill(['ตามคำสั่ง/บันทึก', { v: c.orderText }, 'ลงวันที่', { v: od, to: lineW < 8900 ? 9071 - textW('ได้อนุมัติให้') - 20 : 0 }, 'ได้อนุมัติให้'], X, { first: 1417, before: 120 }));
  const others = k.T.filter((x) => nm(x.name) !== nm(c.requester?.name));
  const comp = [...others.map((x) => `${nm(x.name)} ตำแหน่ง ${nm(x.position)}`), ...k.St.map((x) => nm(x.name))];
  if (comp.length > 1) comp[comp.length - 1] = `และ ${comp[comp.length - 1]}`;
  const compLines = packLines((comp.length ? comp : ['-']).map((x) => X.fix(x).replace(/ /g, NBS)), (9071 - textW('พร้อมด้วย') - 240) * 0.93, (9071 - 240) * 0.93);
  out.push(fill(['ข้าพเจ้า', { v: c.requester?.name }, 'ตำแหน่ง', { v: c.requester?.position }, 'โรงเรียน', { v: schoolShort, to: 9071 }], X));
  out.push(fill(['สังกัด', { v: doc.affiliation, to: 9071 }], X));
  compLines.forEach((v, i) => out.push(i ? P(R(`${X.raw(v)} `, { u: 'dotted' }) + DTAB, { tabs: [['left', 9056]] }) : fill(['พร้อมด้วย', { v, raw: true, to: 9071 }], X)));
  out.push(fill(['เดินทางไปปฏิบัติราชการ', { v: c.mission, to: 9071 }], X));
  out.push(P(R('โดยออกเดินทางจาก')));
  out.push(fill([{ box: c.departFrom === 'home', round: true, text: 'บ้านพัก' }, { gap: 2 }, { box: c.departFrom !== 'home', text: 'โรงเรียน' }, { tab: 3402 }, 'ตั้งแต่วันที่', { v: fullDate(c.departDate), to: 6900, raw: true }, 'เวลา', { v: c.departTime, to: 8650, raw: true }, 'น.'], X));
  out.push(fill(['และกลับถึง ', { box: c.returnTo === 'home', round: true, text: 'บ้านพัก' }, { gap: 2 }, { box: c.returnTo !== 'home', text: 'โรงเรียน' }, { tab: 3402 }, 'วันที่', { v: fullDate(c.returnDate), to: 6900, raw: true }, 'เวลา', { v: c.returnTime, to: 8650, raw: true }, 'น.'], X));
  const d = k.dur;
  out.push(fill(['รวมเวลาไปราชการครั้งนี้', { v: d ? (d.days ? String(d.days) : '-') : '', to: 4300, raw: true }, 'วัน', { v: d ? String(d.hours) : '', to: 5900, raw: true }, 'ชั่วโมง'], X));
  out.push(fill(['ข้าพเจ้าขอเบิกค่าใช้จ่ายในการเดินทางไปราชการสำหรับ ', { box: c.forWhom !== 'group', round: true, text: 'ข้าพเจ้า' }, { gap: 2 }, { box: c.forWhom === 'group', text: 'คณะเดินทาง' }, ' ดังนี้'], X, { first: 1417 }));
  const dash = (v) => (v ? fmtNum(v) : '-');
  out.push(fill(['ค่าเบี้ยเลี้ยงเดินทางประเภท', { v: k.mealType || '-', to: 5800 }, 'จำนวน', { v: String(num(c.mealDays) || '-'), to: 7100, raw: true }, 'วัน รวม', { v: dash(k.meals), to: 8650, raw: true }, 'บาท'], X));
  out.push(fill(['ค่าเช่าที่พักประเภท', { v: cleanText(c.lodgingType) || '-', to: 5800 }, 'จำนวน', { v: cleanText(String(c.lodgingDays || '')) || '-', to: 7100, raw: true }, 'วัน รวม', { v: dash(k.lodging), to: 8650, raw: true }, 'บาท'], X));
  out.push(fill(['ค่าพาหนะ จาก', { v: school }, 'ถึง', { v: c.toPlace, to: 9071 }], X));
  out.push(fill(['ระยะทางไป-กลับ', { v: k.cars.length && k.sameKm ? fmtNum(k.cars[0].km) : '-', to: 2700, raw: true }, 'กิโลเมตร จำนวน', { v: String(k.cars.length || '-'), to: 4950, raw: true }, 'คัน คันละ', { v: dash(k.perCar), to: 6650, raw: true }, 'บาท', { tab: 7100 }, 'รวม', { v: dash(k.vehicle), to: 8650, raw: true }, 'บาท'], X));
  out.push(fill(['ค่าใช้จ่ายอื่น', { v: cleanText(c.otherText) || '-', to: 7100 }, 'รวม', { v: dash(k.other), to: 8650, raw: true }, 'บาท'], X));
  out.push(fill(['รวมทั้งสิ้น', { v: fmtNum(k.total), to: 8650, raw: true }, 'บาท'], X, { left: 6100 }));
  out.push(fill(['จำนวนเงิน (ตัวอักษร)', { v: `(${bahtText(k.total)})`, to: 9071 }], X));
  out.push(P(R('ข้าพเจ้าขอรับรองว่ารายการที่กล่าวมาข้างต้นเป็นความจริง และหลักฐานการจ่ายที่ส่งมาด้วย จำนวน') + R(` ${X.raw(String(num(c.docs) || ''))} `, { u: 'dotted' }) + R(' ฉบับ รวมทั้งจำนวนเงินที่ขอเบิกถูกต้องตามกฎหมายทุกประการ'), { first: 1417, before: 120, jc: 'thaiDistribute' }));
  out.push(signLines(X, { name: c.requester?.name, pos: nm(c.requester?.position), posLabel: true, tail: 'ผู้ขอรับเงิน', left: 3402, gap: 1 }));
  // ---- หน้า ๒
  const S = doc.signers || {}; const dir = S.director || {};
  const BL = 4252; const BR2 = 9071 - BL;
  const sgn = (s, pos, w) => [
    P(R('ลงชื่อ') + DTAB, { left: 567, tabs: [['left', w - 170 - 240]] }),
    P(paren(X, s?.name), { jc: 'center' }),
    P(R('ตำแหน่ง') + R(` ${X.fix(pos)} `, { u: 'dotted' }), { jc: 'center' }),
  ].join('');
  const boxL = [P(R('ได้ตรวจสอบหลักฐานการเบิกจ่ายเงินที่แนบ'), { first: 284 }), P(R('ถูกต้องแล้ว เห็นควรอนุมัติให้เบิกจ่าย')), P(''), sgn(S.finance, nm(S.finance?.position), BL), P(''), P(R('วันที่') + DTAB, { tabs: [['left', BL - 210]] })].join('');
  const boxR = [P(R('อนุมัติให้เบิกจ่าย')), P(''), P(''), sgn(dir, nm(dir.position), BR2), P(''), P(R('วันที่') + DTAB, { tabs: [['left', BR2 - 210]] })].join('');
  out.push(P(PAGE_BR));
  out.push(table([BL, BR2], [{ cells: [C(boxL), C(boxR)] }]));
  out.push(fill(['ได้รับเงินค่าใช้จ่ายในการเดินทางไปราชการ จำนวน', { v: fmtNum(k.total), to: 8300, raw: true }, 'บาท'], X, { left: 1417, before: 240 }));
  out.push(fill(['(', { v: bahtText(k.total), to: 6000 }, ') ไว้เป็นการถูกต้องแล้ว'], X));
  const half = 4535;
  const sg2 = (s, pos, tail) => [
    P(''),
    P(R('ลงชื่อ') + DTAB + R(tail), { left: 284, tabs: [['left', half - 85 - textW(tail) - 60]] }),
    P(paren(X, s?.name, 30), { jc: 'center', right: textW(tail) }),
    P(R('ตำแหน่ง') + R(` ${X.fix(pos)} `, { u: 'dotted' }), { jc: 'center', right: textW(tail) }),
    P(R('วันที่') + DTAB, { tabs: [['left', half - 200]] }),
  ].join('');
  out.push(table([half, 9071 - half], [{ cells: [C(sg2(c.requester, nm(c.requester?.position), 'ผู้รับเงิน')), C(sg2(S.finance, nm(S.finance?.position), 'ผู้จ่ายเงิน'))] }], { borders: false, mar: 0 }));
  out.push(fill(['จากเงินยืมตามสัญญาเลขที่', { v: c.loanNo, to: 5600 }, 'วันที่', { v: c.loanDate, to: 9071 }], X, { border: true, after: 120 }));
  out.push(P(R('หมายเหตุ', { b: true, u: 'single' }), { before: 120 }));
  const notes = claimNotes(doc, c);
  const dotLine = (txt) => {
    const v = txt ? `${X.fix(txt)} ` : ''; const hang = /^[0-9๐-๙]+\. /.test(v) ? textW(v.match(/^[0-9๐-๙]+\. /)[0]) : 0;
    const lines = v ? wrapLines(v.trim(), 9056 * 0.95, (9056 - hang) * 0.95) : [''];
    const last = lines[lines.length - 1];
    return P(brJoin(lines.map((l, i) => (i === lines.length - 1 ? `${l} ` : l)), { u: 'dotted' }) + (textW(last) + (lines.length > 1 ? hang : 0) < 8800 ? DTAB : ''), { tabs: [['left', 9056]], left: hang, hanging: hang });
  };
  for (let i = 0; i < Math.max(3, notes.length); i++) out.push(dotLine(notes[i]) + dotLine(''));
  out.push(P(R('คำชี้แจง', { b: true, u: 'single' }) + TAB() + R(X.fix('1. กรณีเดินทางไปเป็นหมู่คณะและจัดทำใบเบิกค่าใช้จ่ายรวมฉบับเดียวกัน หากระยะเวลาในการเริ่มต้นและสิ้นสุดการเดินทางของแต่ละบุคคลแตกต่างกัน ให้แสดงรายละเอียดของวันเวลาที่แตกต่างกันของบุคคลนั้นในช่องหมายเหตุ')), { before: 120, jc: 'thaiDistribute', tabs: [['left', 1417]] }));
  out.push(P(R(X.fix('2. ในกรณียื่นขอเบิกค่าใช้จ่ายรายบุคคล ให้ผู้ขอรับเงินเป็นผู้ลงลายมือชื่อผู้รับเงินและวัน เดือน ปี ที่รับเงิน กรณีที่มีการยืมเงินให้ระบุวันที่ที่ได้รับเงินยืม เลขที่สัญญายืมและวันที่อนุมัติเงินยืมด้วย')), { first: 1417, jc: 'thaiDistribute' }));
  out.push(P(R(X.fix('3. กรณีที่ยื่นขอเบิกค่าใช้จ่ายรวมเป็นหมู่คณะ ผู้ขอรับเงินมิต้องลงลายมือชื่อในช่องผู้รับเงิน ทั้งนี้ ให้ผู้มีสิทธิแต่ละคน ลงลายมือชื่อผู้รับเงินในหลักฐานการจ่ายเงิน (ส่วนที่ 2)')), { first: 1417, jc: 'thaiDistribute' }));
  return out.join('');
}

// ================================================================== บก ๑๑๑
const BK_COLS = [1417, 5273, 907, 283, 1191];
function formBk111(doc, c, X, car) {        // รถ ๑ คัน = ๑ ใบ ผู้ใช้รถเป็นผู้รับรองและลงชื่อ
  const p = dp(c.date) || {};
  const school = cleanText(doc.fromPlace);
  const where = [school, cleanText(doc.district) ? `อำเภอ${cleanText(doc.district)}` : '', cleanText(doc.province) ? `จังหวัด${cleanText(doc.province)}` : ''];
  const venue = cleanText(c.toPlaceFull) || cleanText(c.toPlace);
  const legs = [
    { name: 'เที่ยวไป', amount: car.leg, date: c.departDate, from: [where[0], `${where[1]} ${where[2]}`.trim()], to: venue },
    { name: 'เที่ยวกลับ', amount: car.legBack, date: c.returnDate, from: [venue], to: [where[0], `${where[1]} ${where[2]}`.trim()] },
  ];
  const nb = '<w:top w:val="nil"/><w:bottom w:val="nil"/>';
  const out = [
    P(R(X.raw('แบบ บก ๑๑๑'), { b: true }), { jc: 'right' }),
    P(R('ใบรับรองแทนใบเสร็จรับเงิน', { b: true, sz: 36 }), { jc: 'center' }),
    fill(['วันที่', { v: p.d ? String(p.d) : '', to: 5900, raw: true }, 'เดือน', { v: p.m ? MONTHS[p.m - 1] : '', to: 7700 }, 'พ.ศ.', { v: p.y ? String(p.y) : '', to: 9071, raw: true }], X, { left: 4536 }),
    P(R(`ส่วนราชการ  ${X.fix(school)}`), { jc: 'center', before: 240, after: 120 }),
  ];
  const h = (s) => P(R(X.fix(s), { b: true }), { jc: 'center' });
  const head = { header: true, h: 520, cells: [C(h('วัน เดือน ปี'), { vAlign: 'center' }), C(h('รายละเอียดรายจ่าย'), { vAlign: 'center' }), C(h('จำนวนเงิน'), { span: 2, vAlign: 'center' }), C(h('หมายเหตุ'), { vAlign: 'center' })] };
  const note = bkNote(doc, c, car);
  const legRows = legs.map((g, i) => {
    const det = [
      `${i + 1}. ค่าชดเชยน้ำมันรถยนต์ส่วนตัวในการเดินทางไปราชการ`,
      `หมายเลขทะเบียน ${car.plate}`,
      ...g.from.map((x, j) => (j === 0 ? `ออกจาก${x}` : x)),
      ...[].concat(g.to).filter(Boolean).map((x, j) => (j === 0 ? `ถึง${x}` : x)),
      `ระยะทาง ${fmtNum(car.legKm)} กิโลเมตร กิโลเมตรละ ${fmtNum(num(c.perKm))} บาท เป็นเงิน`,
    ].map((s, j) => P(brJoin(wrapLines(X.fix(s), (BK_COLS[1] - 114 - (j ? 284 : 0)) * 0.95, (BK_COLS[1] - 114 - (j ? 284 : 0)) * 0.95)), { left: j ? 284 : 0, before: j === 0 ? 240 : 0 })).join('');
    const noteP = i === legs.length - 1 && note ? note.split(/(?<=เพียง) /).map((s) => P(R(X.fix(s)), { jc: 'center', before: 240 })).join('') : P();
    return { cells: [
      C(P(R(g.name), { before: 240 }) + P(R(X.raw(shortDate(g.date))))),
      C(det), C(P(R(X.raw(fmtNum(g.amount))), { jc: 'center' }), { vAlign: 'bottom' }), C(P()), C(noteP),
    ].map((x) => ({ ...x, borders: nb })) };
  });
  const filler = { h: 1400, cells: [C(P()), C(P()), C(P()), C(P()), C(P())].map((x) => ({ ...x, borders: nb })) };
  const foot = { cells: [
    C(P(R('รวมเงินทั้งสิ้น', { b: true }), { jc: 'center' })),
    C(P(R(X.raw(`(ตัวอักษร)${bahtText(car.amount)}`)) + DTAB, { tabs: [['left', BK_COLS[1] - 154]] })),
    C(P(R(X.raw(fmtNum(car.amount))), { jc: 'center' })), C(P()), C(P()),
  ] };
  out.push(table(BK_COLS, [head, ...legRows, filler, foot], { mar: 57 }));
  out.push(P(R('ข้าพเจ้า') + R(` ${X.fix(car.user.name)} `, { u: 'dotted' }) + R('ตำแหน่ง') + R(` ${X.fix(car.user.position)} `, { u: 'dotted' }) + R(X.fix(school)), { first: 1417, before: 360, keepNext: true }));
  out.push(P(R('ขอรับรองว่ารายจ่ายข้างต้นนี้ ไม่อาจเรียกใบเสร็จรับเงินจากผู้รับได้'), { keepNext: true }));
  out.push(P(R('และข้าพเจ้าได้จ่ายไปในงานของราชการโดยแท้')));
  out.push(signLines(X, { name: car.user.name, tail: 'ผู้ขอรับเงิน', left: 3402, gap: 2, date: `วันที่ ${fullDate(c.date)}` }));
  return out.join('');
}

// ================================================================== หลักฐานการจ่ายเงิน (แนวนอน)
const LW = 16838 - 1701 - 1134;          // กว้างพื้นที่พิมพ์แนวนอน ๑๔,๐๐๓
const EV_COLS = [850, 2721, 1418, 1150, 1150, 1150, 1247, 907, 1247, 1191, 972];
function evidencePage(doc, c, X, students) {
  const k = claimCalc(doc, c);
  const p = dp(c.date) || {};
  const rows = students ? k.sRows : k.tRows;
  const S = doc.signers || {};
  const out = [];
  out.push(P(TAB() + R(X.fix(`หลักฐานการจ่ายเงินค่าใช้จ่ายในการเดินทางไปราชการ${students ? ' (สำหรับนักเรียน)' : ''}`), { b: true }) + TAB() + R(X.raw('แบบ ๘๗๐๘ ส่วนที่ ๒')),
    { tabs: [['center', LW / 2], ['right', LW]], pageBreak: !!students }));
  out.push(P(R('ชื่อส่วนราชการ', { b: true }) + R(` ${X.fix(cleanText(doc.fromPlace))} `, { u: 'dotted' }) + R('อำเภอ', { b: true }) + R(` ${X.fix(cleanText(doc.district))} `, { u: 'dotted' }) + R('จังหวัด', { b: true }) + R(` ${X.fix(cleanText(doc.province))} `, { u: 'dotted' }), { jc: 'center' }));
  out.push(P(R('ประกอบใบเบิกค่าใช้จ่ายในการเดินทางของ', { b: true }) + R(` ${X.fix(nm(c.requester?.name))}${students ? ' และนักเรียน' : ''} `, { u: 'dotted' }) + R('ลงวันที่', { b: true }) + R(` ${X.raw(p.d || '')} `, { u: 'dotted' }) + R('เดือน', { b: true }) + R(` ${p.m ? MONTHS[p.m - 1] : ''} `, { u: 'dotted' }) + R('พ.ศ.', { b: true }) + R(` ${X.raw(p.y || '')} `, { u: 'dotted' }), { jc: 'center', after: 60 }));
  const h = (s) => P(R(X.fix(s), { b: true }), { jc: 'center' });
  const vm = (x) => C(x, { vm: 'restart', vAlign: 'center' });
  const head1 = { header: true, cells: [vm(h('ลำดับที่')), vm(h(students ? 'ชื่อ' : 'ชื่อ – สกุล')), vm(h('ตำแหน่ง')), C(h('ค่าใช้จ่าย'), { span: 4 }), vm(h('รวม')), vm(h('ลายมือชื่อ') + h('ผู้รับเงิน')), vm(h('วันเดือนปี') + h('ที่รับเงิน')), vm(h('หมายเหตุ'))] };
  const cont = () => C(P(), { vm: 'c' });
  const head2 = { header: true, cells: [cont(), cont(), cont(), C(h('ค่าเบี้ยเลี้ยง')), C(h('ค่าเช่าที่พัก')), C(h('ค่าพาหนะ')), C(h('ค่าใช้จ่ายอื่น')), cont(), cont(), cont(), cont()] };
  const v = (n) => (n ? fmtNum(n) : '-');
  const n = Math.max(rows.length, 7);
  const body = [];
  for (let i = 0; i < n; i++) {
    const r = rows[i];
    body.push({ h: 420, cells: r ? [
      C(PC(String(i + 1), X)), C(P(R(X.fix(r.name)))), C(PC(r.position, X)),
      C(PC(v(r.meal), X)), C(PC(v(r.lodging), X)), C(PC(v(r.vehicle), X)), C(PC(v(r.other), X)), C(PC(v(r.total), X)), C(P()), C(P()), C(P()),
    ] : EV_COLS.map(() => C(P())) });
  }
  const sum = (key) => rows.reduce((a, x) => a + x[key], 0);
  const tot = sum('total');
  body.push({ cells: [C(P(R('รวมเงิน', { b: true }), { jc: 'center' }), { span: 3 }), ...['meal', 'lodging', 'vehicle', 'other', 'total'].map((key) => C(PC(v(sum(key)), X, { r: { b: true } }))), C(P()), C(P()), C(P())] });
  out.push(table(EV_COLS, [head1, head2, ...body], { mar: 57 }));
  out.push(fill(['จำนวนเงินรวมทั้งสิ้น (ตัวอักษร)', { v: `(${bahtText(tot)})`, to: 8700 }, 'ตามสัญญายืมเงินเลขที่', { v: c.loanNo, to: 11800 }, 'วันที่', { v: c.loanDate, to: LW }], X, { width: LW, before: 60 }));
  out.push(signLines(X, { name: S.finance?.name, pos: nm(S.finance?.position), posLabel: true, tail: 'ผู้จ่ายเงิน', left: 8500, width: LW, gap: 1, dateLine: true }));
  out.push(P(R('ชี้แจง', { b: true }) + TAB() + R(X.fix('1. ค่าเบี้ยเลี้ยงและค่าเช่าที่พักให้ระบุอัตราวันละและจำนวนวันที่ขอเบิกของแต่ละบุคคลในช่องหมายเหตุ')), { tabs: [['left', 851]], before: 120 }));
  out.push(P(R(X.fix('2. ให้ผู้มีสิทธิแต่ละคนเป็นผู้ลงลายมือชื่อผู้รับเงินและวันเดือนปีที่ได้รับเงิน กรณีเป็นการรับจากเงินยืม ให้ระบุวันที่ที่ได้รับเงินจากเงินยืม')), { left: 851 }));
  out.push(P(R(X.fix('3. ผู้จ่ายเงิน หมายถึง ผู้ที่ขอยืมเงินจากทางราชการ และจ่ายเงินยืมนั้นให้แก่ผู้เดินทางแต่ละคน เป็นผู้ลงลายมือชื่อผู้จ่ายเงิน')), { left: 851 }));
  return out.join('');
}

// ================================================================== ประกอบไฟล์
function sections(doc, X, media) {
  const A = doc.parts !== 'b'; const B = doc.parts !== 'a';
  const secs = [];                       // [{ xml, sect }]
  if (A) {
    secs.push({ xml: memoXml(memoView(doc), X), sect: sect({ hdr: 'num', titlePg: true, start: 1, top: 850 }) });
    secs.push({ xml: approvalPage(doc, X) + estimatePage(doc, X) + mapPages(doc, X, media), sect: sect({ hdr: 'num' }) });
  }
  if (B) (doc.claims || []).forEach((c) => {
    const k = claimCalc(doc, c);
    secs.push({ xml: form8708(doc, c, X), sect: sect({ hdr: 'num', titlePg: true, start: 1 }) });
    k.cars.forEach((v) => secs.push({ xml: formBk111(doc, c, X, v), sect: sect({}) }));
    secs.push({ xml: evidencePage(doc, c, X, false) + (k.sRows.length ? evidencePage(doc, c, X, true) : ''), sect: sect({ land: true }) });
  });
  return secs;
}

// ภาพแผนที่ data URL → ไฟล์ใน word/media พร้อม relationship
function dataUrlParts(src) {
  const m = /^data:image\/(png|jpe?g);base64,(.+)$/.exec(String(src || ''));
  return m ? { ext: m[1] === 'png' ? 'png' : 'jpeg', b64: m[2] } : null;
}

export async function buildClaimDocx(doc, { JSZip, template, output = 'blob' }) {
  setNoBreak(doc.noBreak);              // กลุ่มคำห้ามตัดบรรทัด (nobreak.js)
  const zip = await JSZip.loadAsync(template);
  let xml = await zip.file('word/document.xml').async('string');
  const mark = '<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:t>{{BODY}}</w:t></w:r></w:p>';
  if (!xml.includes(mark)) throw new Error('แม่แบบเอกสารไม่ถูกต้อง');
  const X0 = makeText(doc.thaiDigits !== false);
  const NB = String.fromCharCode(160);
  const X = { raw: X0.raw, fix: (v) => X0.fix(v).replace(/(ศธ|\/ว|^ว|\sว) (?=[0-9๐-๙])/g, `$1${NB}`)
    .replace(new RegExp(` (เขต${NB}[0-9๐-๙])`, 'g'), `${NB}$1`).replace(/(ที่) (?=ศธ)/g, `$1${NB}`)
    .replace(/(แนบ) (บก) (?=[0-9๐-๙])/g, `$1${NB}$2${NB}`).replace(/(รวม) ([0-9๐-๙]+) (ชั่วโมง|วัน)/g, `$1${NB}$2${NB}$3`) };
  // ภาพแผนที่
  const media = [];
  if (doc.parts !== 'b') {
    let rels = await zip.file('word/_rels/document.xml.rels').async('string');
    let ct = await zip.file('[Content_Types].xml').async('string');
    (doc.trips || []).forEach((tr, i) => {
      const d = dataUrlParts(tr.map?.src); if (!d) return;
      const rid = `rIdMap${i + 1}`; const name = `map${i + 1}.${d.ext}`;
      zip.file(`word/media/${name}`, d.b64, { base64: true });
      rels = rels.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${name}"/></Relationships>`);
      media.push({ trip: tr.id, rid, w: tr.map.w || 1600, h: tr.map.h || 900 });
      if (d.ext === 'jpeg' && !ct.includes('Extension="jpeg"')) ct = ct.replace('<Default Extension="png"', '<Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="png"');
    });
    zip.file('word/_rels/document.xml.rels', rels);
    zip.file('[Content_Types].xml', ct);
  }
  const secs = sections(doc, X, media);
  if (!secs.length) throw new Error('ยังไม่มีหน้าเอกสาร: เพิ่มการเดินทาง หรือสร้างชุดเบิกค่าเดินทางก่อน');
  const body = secs.map((s, i) => s.xml + (i < secs.length - 1 ? sectBreak(s.sect) : '')).join('');
  if (doc.parts === 'b') xml = xml.replace(/<w:p><w:pPr><w:pStyle w:val="MemoTitle"\/><\/w:pPr>[\s\S]*?<\/w:p>/, '');
  xml = xml.replace(mark, () => body).replace(/<w:sectPr>(?:(?!<w:sectPr>)[\s\S])*<\/w:sectPr><\/w:body>/, () => `${secs[secs.length - 1].sect}</w:body>`);
  if (doc.thaiDigits !== false) {        // เลขหน้าแบบเลขไทย (Word)
    xml = xml.replace(/(<w:pgMar [^>]*\/>)(?:<w:pgNumType w:start="(\d+)"\/>)?/g, (m, mar, st) => `${mar}<w:pgNumType w:fmt="thaiNumbers"${st ? ` w:start="${st}"` : ''}/>`);
  }
  zip.file('word/document.xml', xml);
  if (doc.thaiDigits === false) {
    for (const f of Object.keys(zip.files).filter((n) => /^word\/header\d+\.xml$/.test(n))) {
      const h = await zip.file(f).async('string');
      zip.file(f, h.replace(/<w:t>๒<\/w:t>/g, '<w:t>2</w:t>'));
    }
    await arabicFont(zip);
  }
  const core = await zip.file('docProps/core.xml').async('string');
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('docProps/core.xml', core.replace('{{TITLE}}', () => esc(cleanText(memoView(doc).subject))).replaceAll('{{NOW}}', () => now));
  return zip.generateAsync({ type: output, compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}

// ================================================================== ตรวจชุดเอกสาร (ลำดับหน้า + ความสอดคล้องข้ามหน้า)
// คืน [{ level: 'error'|'warn'|'info', msg, fix? }] · ไม่ใช้ AI
const PFX = /^(เด็กชาย|เด็กหญิง|ด\.ช\.|ด\.ญ\.|นางสาว|นาง|นาย|น\.ส\.|ว่าที่\s*(ร้อยตรี|ร้อยโท|ร้อยเอก|ร\.ต\.|ร\.ท\.|ร\.อ\.)(หญิง)?|ดร\.)\s*/;
const bare = (s) => nm(s).replace(PFX, '').replace(/\s+/g, ' ').trim();
function editDist(a, b) {
  if (Math.abs(a.length - b.length) > 2) return 3;
  const d = Array.from({ length: a.length + 1 }, (_, i) => [i]);
  for (let j = 1; j <= b.length; j++) d[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
  return d[a.length][b.length];
}
const sameSet = (a, b) => { const x = a.map(bare).sort().join('|'); const y = b.map(bare).sort().join('|'); return x === y; };

// ================================================================== จุดที่ควรเปลี่ยน (เกณฑ์เบิกค่าใช้จ่ายเดินทางไปราชการ)
// จำนวนวันเบี้ยเลี้ยงที่เบิกได้ตามเวลา · ไม่พักแรม: เกิน ๑๒ ชม. = ๑ วัน เกิน ๖ ชม. = ครึ่งวัน · พักแรม: ๒๔ ชม. = ๑ วัน เศษเกิน ๑๒ ชม. = อีก ๑ วัน
export function mealLimit(c) {
  const dur = duration(c); if (!dur) return null;
  const min = (dur.days * 24 + dur.hours) * 60 + dur.mins; const stay = c.returnDate > c.departDate;
  return { stay, min, days: stay ? stayMealDays(dur) : min > 720 ? 1 : min > 360 ? 0.5 : 0 };
}
export const LIMITS = { meal: 240, mealHigh: 270, perKm: 4, actual: 1500, actualHigh: 2200, flat: 800, flatHigh: 1200 };
const isHigh = (list) => people(list).some((x) => /เชี่ยวชาญ|ทรงคุณวุฒิ/.test(x.position || ''));
const daysText = (d) => (d === 0.5 ? 'ครึ่งวัน (0.5)' : `${fmtNum(d)} วัน`);
const hoursText = (m) => `${Math.floor(m / 60)} ชั่วโมง${m % 60 ? ` ${m % 60} นาที` : ''}`;
// คืน [{ key, ci: ชุดเบิกที่เกี่ยว, spot: meal|lodging|fuel, msg, act?(doc) }] · key มีค่าอยู่ด้วย ค่าเปลี่ยนแล้วเตือนใหม่ · doc.adviceOk = จุดที่ผู้ใช้กดคงไว้
export function claimAdvice(doc) {
  const out = []; const ok = doc.adviceOk || []; const L = LIMITS;
  const add = (key, ci, spot, msg, act) => {
    if (ok.includes(key)) return;
    const o = out.find((x) => x.key === key); if (o) { o.ci.push(...ci); return; }
    out.push({ key, ci: [...ci], spot, msg: toThaiDigits(msg), act });
  };
  const trips = doc.trips || []; const claims = doc.parts === 'a' ? [] : doc.claims || [];
  const at = (iso) => (iso ? ` (${shortDate(iso)})` : '');
  const ciOf = (tr) => claims.flatMap((c, i) => (c.tripId === tr.id ? [i] : []));
  claims.forEach((c, i) => {
    const n = `ชุดเบิก ${i + 1}${at(c.departDate)}`; const lim = mealLimit(c); const d = num(c.mealDays);
    if (lim && d !== lim.days && (num(c.teacherRate) || num(c.studentRate))) {
      const why = lim.stay ? 'พักแรมนับ 24 ชั่วโมงเป็น 1 วัน เศษต้องเกิน 12 ชั่วโมงจึงนับเพิ่ม' : 'ไม่พักแรม เกิน 6 ชั่วโมงได้ครึ่งวัน เกิน 12 ชั่วโมงได้ 1 วัน';
      add(`meal-${c.id}-${lim.min}-${d}`, [i], 'meal', `${n}: ไปราชการ ${hoursText(lim.min)} เบิกเบี้ยเลี้ยงได้ ${lim.days ? daysText(lim.days) : '0 วัน'} แต่ใส่ไว้ ${daysText(d)} ${d > lim.days ? '(เกินที่เบิกได้)' : '(เบิกได้มากกว่านี้)'} · ${why}`, (x) => {
        const cl = x.claims[i]; const tr = isLinked(cl) && tripOf(x, cl);
        if (tr) { if (tr.stay?.on) tr.stay.mealDays = String(lim.days); else tr.mealDays = String(lim.days); }
        cl.mealDays = lim.days;
      });
    }
  });
  // อัตรา: ชุดเบิกที่เชื่อมอยู่ใช้อัตรากลาง จึงเตือนครั้งเดียว
  const rate = (field, src, spot, bad, msg, val) => {
    const linked = claims.flatMap((c, i) => (isLinked(c) ? [i] : []));
    if (bad(num(doc.rates?.[src]), trips.flatMap((t) => t.teachers || []))) add(`${src}-${num(doc.rates[src])}`, linked, spot, msg(num(doc.rates[src])), (x) => { x.rates[src] = val; });
    claims.forEach((c, i) => { if (!isLinked(c) && bad(num(c[field]), c.teachers)) add(`${src}-${c.id}-${num(c[field])}`, [i], spot, `ชุดเบิก ${i + 1}: ${msg(num(c[field]))}`, (x) => { x.claims[i][field] = val; }); });
  };
  rate('teacherRate', 'teacher', 'meal', (v, T) => v > (isHigh(T) ? L.mealHigh : L.meal), (v) => `เบี้ยเลี้ยงครู ${fmtNum(v)} บาท/วัน เกินอัตราเหมาจ่าย ${L.meal} บาท (ระดับเชี่ยวชาญขึ้นไป ${L.mealHigh} บาท)`, L.meal);
  rate('perKm', 'perKm', 'fuel', (v) => v > L.perKm, (v) => `ค่าชดเชยรถยนต์ ${fmtNum(v)} บาท/กม. เกินอัตรา ${L.perKm} บาท/กม.`, L.perKm);
  trips.forEach((tr, i) => {
    const st = stayOf(tr, doc); const v = num(tr.stay?.rate); if (!st || !v) return;
    const flat = tr.stay.type === 'เหมาจ่าย'; const high = isHigh(tr.teachers);
    const cap = flat ? (high ? L.flatHigh : L.flat) : high ? L.actualHigh : L.actual;
    if (v > cap) add(`stay-${tr.id}-${flat}-${v}`, ciOf(tr), 'lodging', `การเดินทางที่ ${i + 1}${at(tr.date)}: ค่าที่พัก ${fmtNum(v)} บาท/คน/คืน เกินเพดาน${flat ? 'เหมาจ่าย' : 'จ่ายจริง (ห้องพักคนเดียว)'} ${fmtNum(cap)} บาท`);
  });
  // คนหรือรถเดียวกันอยู่ ๒ การเดินทางในวันเดียวกัน = เบิกซ้ำ
  const byDay = trips.map((tr) => new Set(tripDates({ trips: [tr] }).filter(Boolean)));
  for (let a = 0; a < trips.length; a++) for (let b = a + 1; b < trips.length; b++) {
    const day = [...byDay[a]].find((x) => byDay[b].has(x)); if (!day) continue;
    const who = (t) => [...people(t.teachers), ...people(t.students)].map((x) => nm(x.name)); const B = new Set(who(trips[b]).map(bare));
    const dup = who(trips[a]).filter((x) => B.has(bare(x)));
    const ci = [...ciOf(trips[a]), ...ciOf(trips[b])]; const tt = `การเดินทางที่ ${a + 1} และ ${b + 1}${at(day)}`; const id = `${trips[a].id}-${trips[b].id}-${day}`;
    if (dup.length) add(`dup-${id}-${dup.join(',')}`, ci, 'meal', `${tt}: ${dup.join(', ')} อยู่ทั้ง 2 รายการในวันเดียวกัน เบี้ยเลี้ยงจะเบิกซ้ำ ควรเอาชื่อออกจากรายการหนึ่ง`);
    const cars = (t) => carsOf(doc, t).filter((v) => num(v.km) && cleanText(v.plate)).map((v) => nm(v.plate)); const P2 = cars(trips[b]);
    const car = cars(trips[a]).filter((x) => P2.includes(x));
    if (car.length) add(`car-${id}-${car.join(',')}`, ci, 'fuel', `${tt}: รถทะเบียน ${car.join(', ')} คิดค่าน้ำมันทั้ง 2 รายการในวันเดียวกัน ถ้าไปรอบเดียวควรคิดรายการเดียว`);
  }
  return out;
}
export function runAdvice(doc, key, keep) {    // keep = กด "คงไว้" ไม่เตือนจุดนี้อีกจนกว่าค่าจะเปลี่ยน
  const x = claimAdvice(doc).find((o) => o.key === key); if (!x) return false;
  if (keep) (doc.adviceOk ||= []).push(key); else if (x.act) x.act(doc); else return false;
  return true;
}
function checkCars(n, cars, teachers, W, main = teachers[0]?.name) {
  const many = cars.length > 1; const at = (i) => (many ? `${n} รถคันที่ ${i + 1}` : n);
  const users = new Set(); const plates = new Set();
  cars.forEach((v, i) => {
    if (many && !num(v.km)) W(`${at(i)}: ยังไม่ได้ระบุระยะทาง (คันนี้จะไม่อยู่ในเอกสาร)`);
    if (num(v.km) && !cleanText(v.plate)) W(`${at(i)}: ยังไม่ได้กรอกทะเบียนรถ (ใช้ใน บก ๑๑๑ และหมายเหตุ)`);
    if (nm(v.user) && !teachers.some((x) => nm(x.name) === nm(v.user))) W(`${at(i)}: ผู้ใช้รถ "${nm(v.user)}" ไม่อยู่ในรายชื่อครูที่เดินทาง`);
    const u = nm(v.user || main); const p = nm(v.plate);
    if (u && users.has(u)) W(`${at(i)}: ผู้ใช้รถซ้ำกับคันอื่น (${u})`); users.add(u);
    if (p && plates.has(p)) W(`${at(i)}: ทะเบียนรถซ้ำกับคันอื่น (${p})`); plates.add(p);
  });
}

export function checkClaim(doc) {
  const out = []; const E = (msg, fix) => out.push({ level: 'error', msg, fix }); const W = (msg, fix) => out.push({ level: 'warn', msg, fix });
  const I = (msg) => out.push({ level: 'info', msg });
  const A = doc.parts !== 'b'; const B = doc.parts !== 'a';
  const trips = doc.trips || []; const claims = doc.claims || [];
  const tName = (tr, i) => `การเดินทางที่ ${i + 1}${tr.date ? ` (${shortDate(tr.date)})` : ''}`;

  // ---------- บันทึกข้อความ (ใช้ตัวตรวจเดิม)
  if (A) {
    const view = { ...memoView(doc), type: 'memo' };
    checkDoc(view).forEach((x) => {
      const fix = x.fix && (doc.memoAuto
        ? (d) => { const a = memoAuto(d); d.memoAuto = false; d.subject = a.subject; d.paras = [...a.paras]; x.fix(d); }
        : x.fix);
      out.push({ ...x, msg: `บันทึกข้อความ: ${x.msg}`, fix });
    });
    if (!trips.length) E('ยังไม่ได้เพิ่มการเดินทาง (ประมาณการและหน้าแผนที่จะว่าง)');
    if (!cleanText(String(doc.remainingBefore ?? ''))) W('ยังไม่ได้กรอกเงินคงเหลือก่อนใช้ครั้งนี้ (ยอด "เหลือเงิน" ในบันทึกจะผิด)');
    else if (remainingAfter(doc) < 0) E(`ประมาณการ ${fmtNum(estimateTotal(doc))} บาท เกินเงินคงเหลือ ${fmtNum(num(doc.remainingBefore))} บาท`);
    if (num(doc.allocated) && num(doc.remainingBefore) > num(doc.allocated)) W('เงินคงเหลือมากกว่างบที่ได้รับจัดสรร');
    if (!estimateTotal(doc) && trips.length) W('ประมาณการรวมเป็น ๐ บาท (ยังไม่มีครู นักเรียน หรือระยะทาง)');
    // จำนวนเงินกับคำอ่านในย่อหน้าที่พิมพ์เอง
    if (!doc.memoAuto) {
      const txt = [...(doc.paras || []), ...(doc.closing || [])].join(' ');
      for (const m of txt.matchAll(/([0-9๐-๙][0-9๐-๙,]*(?:\.[0-9๐-๙]+)?)\s*บาท\s*\(([^)]*)\)/g)) {
        const want = bahtText(num(m[1]));
        if (cleanText(m[2]).replace(/\s/g, '') !== want) E(`จำนวนเงิน ${m[1]} บาท ในบันทึกไม่ตรงกับคำอ่าน "${cleanText(m[2])}" (ที่ถูกคือ "${want}")`);
      }
      const est = fmtNum(estimateTotal(doc));
      if (estimateTotal(doc) && !toThaiDigits(txt.replace(/,/g, '')).includes(toThaiDigits(est.replace(/,/g, '')))) W(`ยอดในบันทึกข้อความไม่มี ${est} บาท ซึ่งเป็นยอดรวมประมาณการ`);
    }
    const sg = doc.signers || {};
    [['plan', 'งานแผนงาน'], ['supply', 'งานพัสดุ'], ['finance', 'งานการเงิน'], ['budgetHead', 'หัวหน้ากลุ่มงานบริหารงบประมาณ'], ['director', 'ผู้อำนวยการ']]
      .forEach(([k, l]) => { if (!cleanText(sg[k]?.name)) W(`หน้าความเห็น: ยังไม่มีชื่อ${l}`); });
  }

  // ---------- การเดินทาง
  trips.forEach((tr, i) => {
    const n = tName(tr, i);
    if (!tr.date) E(`${n}: ยังไม่ได้ระบุวันที่`);
    if (tr.stay?.on && tr.date) {
      const st = stayOf(tr);
      if (!st) E(`${n}: เลือกค้างคืนแล้ว แต่วันที่กลับยังไม่ถูกต้อง (ต้องอยู่หลังวันที่ไป)`);
      else {
        if (!st.dur) W(`${n}: เวลาไปหรือเวลากลับไม่ถูกต้อง (นับวันเบี้ยเลี้ยงไม่ได้)`);
        else if (!B && st.days > st.auto) W(`${n}: เบี้ยเลี้ยง ${fmtNum(st.days)} วัน มากกว่าที่นับตามเวลาเดินทาง (${st.auto} วัน)`);
        if (!st.total) I(`${n}: ค้างคืนแต่ยังไม่ได้ใส่ค่าที่พัก`);
      }
    }
    if (!cleanText(tr.venue)) W(`${n}: ยังไม่ได้ระบุสถานที่`);
    if (!carsOf(doc, tr).some((v) => num(v.km))) W(`${n}: ยังไม่ได้ระบุระยะทาง (ไม่มีค่าน้ำมันและ บก ๑๑๑)`);
    else checkCars(n, carsOf(doc, tr), people(tr.teachers), W);
    if (!people(tr.teachers).length) E(`${n}: ยังไม่มีครูที่เดินทาง`);
    if (A && !tr.map?.src) W(`${n}: ยังไม่มีภาพแผนที่ (ในไฟล์จะเป็นกรอบว่าง)`);
    const lb = cleanText(tr.label); const tt = cleanText(tr.title);
    if (lb && tt && !tt.replace(/\s/g, '').includes(lb.replace(/\s/g, ''))) W(`${n}: ชื่อย่อในประมาณการ "${lb}" ไม่ตรงกับหัวข้อแผนที่ "${tt}"`);
  });
  const dates = trips.map((x) => x.date).filter(Boolean);
  if (new Set(dates).size < dates.length) W('มีการเดินทางวันที่ซ้ำกัน');
  if (A && doc.date && dates.some((x) => x < doc.date)) W('วันที่บันทึกขออนุมัติอยู่หลังวันเดินทาง (ควรขออนุมัติก่อนเดินทาง)');

  // ---------- ชุดเบิก
  if (B) {
    if (!claims.length) (trips.length ? W : E)('ยังไม่ได้สร้างชุดเบิกค่าเดินทาง');
    else trips.forEach((tr, i) => { if (!claims.some((c) => c.tripId === tr.id)) W(`${tName(tr, i)}: ยังไม่มีชุดเบิก (สร้างได้ในหน้าต่างชุดเบิก)`); });
    claims.forEach((c, i) => {
      const tr = tripOf(doc, c); const k = claimCalc(doc, c);
      const n = `ชุดเบิก ${i + 1}${c.departDate ? ` (${shortDate(c.departDate)})` : ''}`;
      if (!tr) { E(`${n}: ไม่พบการเดินทางที่อ้างถึง (อาจถูกลบไปแล้ว)`); }
      else {
        if (c.oldDiff) W(`${n}: ข้อมูลไม่ตรงกับการเดินทาง และยังไม่ได้เชื่อมกัน (กด "เชื่อมกับการเดินทาง" ในหน้าต่างชุดเบิก)`);
        if (tr.date && c.departDate !== tr.date) W(`${n}: วันที่ไปไม่ตรงกับการเดินทาง (${shortDate(tr.date)})`);
        if (cleanText(tr.venue) && bare(c.toPlaceFull) !== bare(tr.venue)) W(`${n}: สถานที่ใน บก ๑๑๑ "${cleanText(c.toPlaceFull)}" ไม่ตรงกับการเดินทาง "${cleanText(tr.venue)}"`);
        if (!sameCars(carsOf(doc, c), carsOf(doc, tr))) W(`${n}: รถที่ใช้ (ผู้ใช้รถ ทะเบียน หรือระยะทาง) ไม่ตรงกับการเดินทาง`);
        if (!sameSet(people(c.teachers).map((x) => x.name), people(tr.teachers).map((x) => x.name))) W(`${n}: รายชื่อครูไม่ตรงกับการเดินทาง`);
        if (!sameSet(people(c.students).map((x) => x.name), people(tr.students).map((x) => x.name))) W(`${n}: รายชื่อนักเรียนไม่ตรงกับการเดินทาง`);
        const est = estimateRows(doc).filter((x) => x.trip === tr.id).reduce((a, x) => a + x.amount, 0);
        if (A && k.total > est + 0.001) W(`${n}: ยอดเบิก ${fmtNum(k.total)} บาท มากกว่าที่ประมาณการไว้ ${fmtNum(est)} บาท`);
        if (num(c.perKm) !== num(doc.rates?.perKm)) I(`${n}: อัตราค่าน้ำมัน ${fmtNum(num(c.perKm))} บาท/กม. ต่างจากประมาณการ ${fmtNum(num(doc.rates?.perKm))} บาท/กม.`);
      }
      const lk = isLinked(c);                  // เรื่องเดียวกันแจ้งที่การเดินทางแล้ว ไม่แจ้งซ้ำ
      if (lk && !c.departDate) { /* แจ้งแล้ว */ } else if (!c.departDate || !c.returnDate) E(`${n}: ยังไม่ได้ระบุวันที่ไปหรือวันที่กลับ`);
      else if (c.returnDate < c.departDate) E(`${n}: วันที่กลับอยู่ก่อนวันที่ไป`);
      else if (!k.dur && cleanText(c.departTime) && cleanText(c.returnTime)) E(`${n}: เวลากลับอยู่ก่อนเวลาไป`);
      if (c.date && c.returnDate && c.date < c.returnDate) W(`${n}: วันที่เขียนแบบ ๘๗๐๘ อยู่ก่อนวันกลับ`);
      if (c.orderDate && c.departDate && c.orderDate > c.departDate) W(`${n}: บันทึกที่อนุมัติลงวันที่หลังวันเดินทาง`);
      if (A && doc.date && c.orderDate && c.orderDate !== doc.date) W(`${n}: ลงวันที่ของบันทึกที่อนุมัติ ไม่ตรงกับวันที่บันทึกขออนุมัติ (${shortDate(doc.date)})`, (d) => { d.claims[i].orderDate = d.date; });
      const req = bare(c.requester?.name);
      if (!req) { if (!lk) E(`${n}: ยังไม่มีชื่อผู้ขอเบิก`); }
      else if (!people(c.teachers).some((x) => bare(x.name) === req)) W(`${n}: ผู้ขอเบิกไม่อยู่ในรายชื่อครูที่เดินทาง`);
      if (!num(c.mealDays) && mealLimit(c)?.days !== 0) W(`${n}: จำนวนวันเบี้ยเลี้ยงเป็น ๐`);
      if (k.St.length && c.forWhom !== 'group') W(`${n}: มีนักเรียนร่วมเดินทาง ควรเลือก "คณะเดินทาง"`, (d) => { d.claims[i].forWhom = 'group'; });
      if (!lk && carsOf(doc, c).length) checkCars(n, carsOf(doc, c), k.T, W, c.requester?.name);
    });
  }

  // ---------- จุดที่ควรเปลี่ยนตามเกณฑ์การเบิก (ไม่รวมใน "แก้ทั้งหมด" เพราะยอดเงินเปลี่ยน)
  claimAdvice(doc).forEach((x) => out.push({ level: 'warn', msg: x.msg, advice: x.key, act: x.act }));

  // ---------- ชื่อสะกดต่างกัน / คำนำหน้าปนกัน
  const names = [];
  const add = (s, where) => { if (cleanText(s)) names.push({ raw: nm(s), b: bare(s), where }); };
  add(doc.signer?.name, 'ผู้เสนอ');
  Object.values(doc.signers || {}).forEach((x) => add(x?.name, 'ผู้ลงความเห็น'));
  trips.forEach((tr) => { people(tr.teachers).forEach((x) => add(x.name)); people(tr.students).forEach((x) => add(x.name)); });
  claims.forEach((c) => { add(c.requester?.name); people(c.teachers).forEach((x) => add(x.name)); people(c.students).forEach((x) => add(x.name)); });
  const uniq = [...new Map(names.map((x) => [x.b, x])).values()];
  const seen = new Set();
  for (let i = 0; i < uniq.length; i++) for (let j = i + 1; j < uniq.length; j++) {
    const [f1, ...l1] = uniq[i].b.split(' '); const [f2, ...l2] = uniq[j].b.split(' ');
    const a = l1.join(' '); const b = l2.join(' ');
    const close = (f1 === f2 && a && b && editDist(a, b) <= 2) || (a && a === b && f1 !== f2 && editDist(f1, f2) === 1);
    const key = `${uniq[i].b}|${uniq[j].b}`;
    if (close && !seen.has(key)) { seen.add(key); W(`ชื่อสะกดต่างกัน: "${uniq[i].raw}" กับ "${uniq[j].raw}" ตรวจว่าเป็นคนเดียวกันหรือไม่`); }
  }
  const raws = names.map((x) => x.raw);
  if (raws.some((x) => /^ด\.[ชญ]\./.test(x)) && raws.some((x) => /^เด็ก(ชาย|หญิง)/.test(x))) W('ใช้คำนำหน้าทั้งแบบย่อ (ด.ช./ด.ญ.) และแบบเต็ม (เด็กชาย/เด็กหญิง) ควรใช้แบบเดียวกันทั้งชุด');

  // ---------- ข้อความ: คำซ้ำติดกัน / ช่องที่ยังเป็น ...
  const fields = [['ชื่องาน', doc.eventName], ['รายการที่เข้าร่วม', doc.eventItems], ['โครงการ', doc.project], ['กิจกรรม', doc.activity]];
  trips.forEach((tr, i) => fields.push([`หัวข้อแผนที่ ${tName(tr, i)}`, tr.title], [`สถานที่ ${tName(tr, i)}`, tr.venue]));
  claims.forEach((c, i) => {
    fields.push([`ไปปฏิบัติราชการ ชุดเบิก ${i + 1}`, c.mission], [`สถานที่ ชุดเบิก ${i + 1}`, c.toPlace], [`ตามคำสั่ง ชุดเบิก ${i + 1}`, c.orderText]);
    if (!c.notesAuto) (c.notes || []).forEach((x) => fields.push([`หมายเหตุ ชุดเบิก ${i + 1}`, x]));
    if (!c.bkNoteAuto) fields.push([`หมายเหตุ บก ๑๑๑ ชุดเบิก ${i + 1}`, c.bkNote]);
  });
  fields.forEach(([l, v]) => {
    const s = cleanText(v); if (!s) return;
    const m = /(?:^|\s)(\S{2,})\s+\1(?=\s|$)/.exec(s);
    if (m) W(`${l}: มีคำซ้ำติดกัน "${m[1]} ${m[1]}"`);
    if (/\.{3}|…/.test(s)) W(`${l}: ยังมีช่อง "..." ที่ต้องเติม`);
  });
  return out.map((x) => ({ ...x, msg: toThaiDigits(x.msg) }));
}
