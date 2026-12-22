// ตัวแก้ชุดเอกสาร "ขออนุมัติใช้เงิน + เบิกค่าเดินทาง" (แยกจาก app.js เพื่อไม่แตะตัวแก้บันทึกข้อความ/คำสั่งเดิม)
import { cleanText } from './thai.js';
import {
  FUNDS, KINDS, blankTrip, claimCalc, claimNotes, bkNote, estimateRows, estimateTotal, remainingAfter,
  memoAuto, fmtNum, shortDate, pageOrder, blankCar, carsOf, num, syncLinks, linkClaim, unlinkClaim, isLinked, sortClaims, nextDayTrip, stayOf, blankStay, roundBaht, ROUNDS, mealDaysPath, mealLimit,
} from './claim.js?v=14';

const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const $$ = (s, r) => [...r.querySelectorAll(s)];
const NUM = 'inputmode="decimal" class="num"';

const F = (label, inner, cls = '') => `<label class="field ${cls}"><span>${label}</span>${inner}</label>`;
const I = (p, v, ph = '', extra = '') => `<input data-p="${p}" value="${esc(v)}" placeholder="${esc(ph)}" ${extra}>`;
const T = (p, v, rows = 2, ph = '', extra = '') => `<textarea data-p="${p}" rows="${rows}" placeholder="${esc(ph)}" ${extra}>${esc(v)}</textarea>`;
const D = (p, v) => `<input type="date" data-p="${p}" value="${esc(v)}">`;
const SEL = (p, v, opts) => `<select data-p="${p}">${opts.map(([k, l]) => `<option value="${esc(k)}" ${String(v) === String(k) ? 'selected' : ''}>${esc(l)}</option>`).join('')}</select>`;
const CHK = (p, v, label) => `<label class="check"><input type="checkbox" data-p="${p}" ${v ? 'checked' : ''}> ${label}</label>`;
const BTN = (attr, label, cls = 'ghost small') => `<button class="btn ${cls}" ${attr}>${label}</button>`;
const TOOLS = (kind, i, n) => `<span class="tools row-tools">
  <button data-mv="${kind}:${i}:-1" ${i === 0 ? 'disabled' : ''} aria-label="ย้ายขึ้น">↑</button>
  <button data-mv="${kind}:${i}:1" ${i === n - 1 ? 'disabled' : ''} aria-label="ย้ายลง">↓</button>
  <button data-rm="${kind}:${i}" aria-label="ลบ">✕</button></span>`;

// รายชื่อครู: ชื่อ + ตำแหน่ง · นักเรียน: ชื่ออย่างเดียว
function personList(base, arr, withPos, addLabel) {
  return `<div class="plist">${(arr || []).map((x, i) => `<div class="prow ${withPos ? '' : 'one'}">
      <span class="num-i">${i + 1}.</span>
      ${I(`${base}.${i}.name`, x.name, 'ชื่อ-สกุล', `${withPos ? 'list="cpeople" class="p-name"' : ''} aria-label="ชื่อ ลำดับ ${i + 1}"`)}
      ${withPos ? I(`${base}.${i}.position`, x.position, 'ตำแหน่ง', `class="p-pos" aria-label="ตำแหน่ง ลำดับ ${i + 1}"`) : ''}
      ${TOOLS(base, i, arr.length)}</div>`).join('')}
    ${BTN(`data-addp="${base}"`, addLabel)}</div>`;
}

// รถที่ใช้เดินทาง: ผู้ใช้รถ (เลือกจากครูในรายการเดียวกัน) ทะเบียน ระยะทางของแต่ละคัน
function carUserOptions(x, v) {
  const names = [...new Set((x.teachers || []).map((t) => cleanText(t.name)).filter(Boolean))];
  const u = cleanText(v.user); const first = cleanText(x.requester?.name) || names[0] || '';
  const opts = [['', first ? `${first} (${x.requester ? 'ผู้ขอเบิก' : 'ครูคนแรก'})` : '— เพิ่มครูก่อน —'], ...names.filter((n) => n !== first || n === u).map((n) => [n, n])];
  if (u && !names.includes(u)) opts.push([u, `${u} (ไม่อยู่ในรายชื่อครู)`]);
  return opts.map(([k, l]) => `<option value="${esc(k)}" ${u === k ? 'selected' : ''}>${esc(l)}</option>`).join('');
}
function carList(d, base, x) {
  const cars = carsOf(d, x); const n = cars.length;
  return `<h4>รถที่ใช้เดินทาง</h4>
    ${cars.map((v, i) => `<div class="group car">
      <div class="row between"><b>รถคันที่ ${i + 1}</b>${TOOLS(`${base}.vehicles`, i, n)}</div>
      ${F('ผู้ใช้รถ (ลงชื่อ บก ๑๑๑ และรับเงินค่ารถ)', `<select data-p="${base}.vehicles.${i}.user" data-caruser="${base}">${carUserOptions(x, v)}</select>`)}
      <div class="grid3">${F('ทะเบียนรถ', I(`${base}.vehicles.${i}.plate`, v.plate, 'เช่น กง 8194'))}${F('จังหวัดของทะเบียน', I(`${base}.vehicles.${i}.province`, v.province))}${F('ระยะทางไป-กลับ (กม.)', I(`${base}.vehicles.${i}.km`, v.km, '', NUM))}</div>
      ${i === 0 && n > 1 ? BTN(`data-copykm="${base}"`, 'คัดลอกระยะทางนี้ไปทุกคัน', 'small') : ''}
    </div>`).join('')}
    ${BTN(`data-addcar="${base}"`, '+ เพิ่มรถ')}
    <div class="sum-line" data-info="cars:${base}"></div>`;
}
const carSum = (d, cars, perKm) => { const on = cars.filter((v) => num(v.km)); return `รถ ${on.length} คัน · ค่าน้ำมันรวม <b>${fmtNum(on.reduce((a, v) => a + roundBaht(d, num(v.km) * num(perKm)), 0))}</b> บาท`; };

function memoCard(d, H) {
  const auto = memoAuto(d);
  const signers = H.people.map((p, i) => `<option value="${i}" ${H.norm(p.name) === H.norm(d.signer?.name) ? 'selected' : ''}>${esc(p.name)}</option>`).join('');
  return `<div class="card"><h3>บันทึกข้อความขออนุมัติใช้เงิน</h3>
    ${F('ส่วนราชการ', I('dept', d.dept))}
    ${F('ที่', I('no', d.no, 'เว้นว่างได้ (จะเป็นเส้นประให้เขียนเอง)'))}
    <div class="grid2">${F('วันที่', D('date', d.date))}
      ${F('รูปแบบวันที่', SEL('dateMode', d.dateMode, [['full', 'ระบุวันที่เต็ม'], ['month', 'เว้นช่องวันที่ไว้เขียนเอง']]))}</div>
    ${F('เรียน', I('to', d.to))}
    ${CHK('memoAuto', d.memoAuto, 'ให้ระบบเขียนเรื่องและเนื้อหาจากข้อมูลโครงการและการเดินทาง')}
    ${d.memoAuto
    ? `<div class="auto-box" data-info="memo"><b>เรื่อง</b> ${esc(auto.subject)}<br>${auto.paras.map((p) => esc(p)).join('<br>')}</div>
       <p class="muted small">ต้องการแก้ถ้อยคำเอง ให้เอาเครื่องหมายออก ระบบจะคัดข้อความนี้ไปให้แก้ต่อ</p>`
    : `${F('เรื่อง', T('subject', d.subject, 2))}
       ${(d.paras || []).map((p, i) => `<div class="para">${T(`paras.${i}`, p, 4)}${TOOLS('paras', i, d.paras.length)}</div>`).join('')}
       ${BTN('data-addline="paras"', '+ เพิ่มย่อหน้า')}`}
    ${F('ย่อหน้าท้าย', T('closing.0', (d.closing || [])[0] || '', 1))}
    <h4>ผู้เสนอ (ผู้ลงนามบันทึก)</h4>
    ${F('เลือกจากรายชื่อ', `<select id="csigner"><option value="">— พิมพ์เอง —</option>${signers}</select>`)}
    <div class="grid2">${F('ชื่อ', I('signer.name', d.signer?.name))}${F('ตำแหน่ง', I('signer.position.0', (d.signer?.position || [])[0] || ''))}</div>
  </div>`;
}

function projectCard(d) {
  return `<div class="card"><h3>โครงการและงบประมาณ</h3>
    ${F('โครงการ (ไม่ต้องพิมพ์คำว่า โครงการ)', I('project', d.project))}
    ${F('กิจกรรม (ไม่ต้องพิมพ์คำว่า กิจกรรม)', I('activity', d.activity))}
    ${F('ใช้เงินเพื่อ', I('purpose', d.purpose, 'เช่น การพานักเรียนเข้าร่วมการแข่งขัน'))}
    ${F('ชื่องาน/รายการ', T('eventName', d.eventName, 2))}
    ${F('รายการที่เข้าร่วม (ถ้ามี)', T('eventItems', d.eventItems, 2))}
    <div class="grid2">${F('ปีการศึกษา', I('schoolYear', d.schoolYear, '2569', NUM))}${F('ปีงบประมาณ', I('budgetYear', d.budgetYear, '2570', NUM))}</div>
    <h4>หนังสืออ้างอิง</h4>
    ${F('จากหน่วยงาน (ชื่อเต็ม)', I('refOrg', d.refOrg))}
    <div class="grid2">${F('ชื่อย่อหน่วยงาน', I('refShort', d.refShort, 'เช่น สพป.สุโขทัย เขต 2'))}${F('เลขที่หนังสือ', I('refNo', d.refNo, 'เช่น ศธ 04159/ว 4096'))}</div>
    ${F('ลงวันที่', D('refDate', d.refDate))}
    <h4>เงินที่ใช้</h4>
    <div class="grid2">${F('ประเภทเงิน', SEL('fund', d.fund, FUNDS.map((f) => [f[0], f[1]])))}
      ${d.fund === 'other' ? F('ระบุชื่อเงิน', I('fundOther', d.fundOther)) : '<span></span>'}</div>
    <div class="grid2">${F('งบที่ได้รับจัดสรร (บาท)', I('allocated', d.allocated, '', NUM))}${F('เงินคงเหลือก่อนใช้ครั้งนี้ (บาท)', I('remainingBefore', d.remainingBefore, '', NUM))}</div>
    ${CHK('prefillBudget', d.prefillBudget, 'เติมยอดเงินในหน้าความเห็นของงานแผนงานให้ (เอาออก = เว้นให้เขียนเอง)')}
    <div class="sum-line" data-info="budget"></div>
    <h4>อัตรา</h4>
    <div class="grid3">${F('เบี้ยเลี้ยงครู/คน/วัน', I('rates.teacher', d.rates?.teacher, '', NUM))}${F('เบี้ยเลี้ยงนักเรียน/คน/วัน', I('rates.student', d.rates?.student, '', NUM))}${F('ค่าน้ำมัน บาท/กม.', I('rates.perKm', d.rates?.perKm, '', NUM))}</div>
    ${F('เศษสตางค์ (ใช้ทั้งชุด)', SEL('round', d.round || 'down', ROUNDS))}
    ${F('ต้นทาง (สถานที่ออกเดินทาง)', I('fromPlace', d.fromPlace))}
    <div class="grid2">${F('อำเภอ', I('district', d.district))}${F('จังหวัด', I('province', d.province))}</div>
    ${F('สังกัด (ใช้ในหลักฐานการจ่ายเงิน)', I('affiliation', d.affiliation))}
  </div>`;
}

// ไปแบบค้างคืน: ใบเบิกใบเดียว ค่าน้ำมันไป-กลับรอบเดียว
function stayFields(tr, i) {
  const p = `trips.${i}.stay`; const s = tr.stay || {};
  const chk = CHK(`${p}.on`, s.on, 'ไปแบบค้างคืน (ใบเบิกใบเดียว ค่าน้ำมันไป-กลับรอบเดียว)');
  if (!s.on) return chk;
  return `${chk}<div class="group">
      <div class="grid3">${F('วันที่กลับ', D(`${p}.endDate`, s.endDate))}${F('เวลาออกเดินทาง', I(`${p}.out`, s.out, '07.30'))}${F('เวลากลับถึง', I(`${p}.back`, s.back, '16.30'))}</div>
      ${F('จำนวนวันเบี้ยเลี้ยง (เว้นว่าง = ระบบนับตามเวลา)', I(`${p}.mealDays`, s.mealDays, 'ระบบนับให้', NUM))}
      <div class="grid3">${F('ค่าที่พัก บาท/คน/คืน', I(`${p}.rate`, s.rate, 'ไม่เบิกให้เว้นว่าง', NUM))}${F('แบบเบิก', SEL(`${p}.type`, s.type, [['จ่ายจริง', 'จ่ายจริง'], ['เหมาจ่าย', 'เหมาจ่าย']]))}${F('เบิกที่พักให้', SEL(`${p}.who`, s.who, [['teacher', 'ครู'], ['all', 'ครูและนักเรียน']]))}</div>
      <div class="sum-line" data-info="stay:${i}"></div></div>`;
}

function tripCard(d) {
  const trips = d.trips || [];
  return `<div class="card"><h3>การเดินทาง (หนึ่งรายการต่อวัน หรือต่อการค้างคืนหนึ่งครั้ง)</h3>
    <p class="muted small">ใช้สร้างประมาณการ หน้าแผนที่ และชุดเบิกค่าเดินทาง</p>
    ${F('คำนำหน้าหัวข้อแผนที่', I('mapPrefix', d.mapPrefix))}
    ${trips.map((tr, i) => `<div class="group trip">
      <div class="row between"><b>การเดินทางที่ ${i + 1}</b>${TOOLS('trips', i, trips.length)}</div>
      ${F(tr.stay?.on ? 'วันที่ไป' : 'วันที่เดินทาง', D(`trips.${i}.date`, tr.date))}
      ${stayFields(tr, i)}
      ${F('ชื่อย่อในประมาณการ', I(`trips.${i}.label`, tr.label, 'เช่น คณิตศาสตร์'))}
      ${F('หัวข้อแผนที่/รายการ', I(`trips.${i}.title`, tr.title, 'เช่น รายการการแข่งขันอัจฉริยภาพทางคณิตศาสตร์'))}
      ${F('สถานที่ไป (ชื่อเต็ม)', I(`trips.${i}.venue`, tr.venue, 'เช่น โรงเรียน... อำเภอ... จังหวัด...'))}
      <h4>ครูที่เดินทาง</h4>${personList(`trips.${i}.teachers`, tr.teachers, true, '+ เพิ่มครู')}
      <h4>นักเรียน</h4>${personList(`trips.${i}.students`, tr.students, false, '+ เพิ่มนักเรียน')}
      ${carList(d, `trips.${i}`, tr)}
      <h4>ภาพแผนที่ระยะทาง</h4>
      ${tr.map?.src ? `<img class="map-thumb" src="${esc(tr.map.src)}" alt="แผนที่ ${i + 1}">` : '<p class="muted small">ยังไม่มีภาพ (ในไฟล์จะเป็นกรอบว่างให้วางภาพเอง)</p>'}
      <div class="row wrap"><label class="btn small"><input type="file" accept="image/*" data-map="${i}" hidden>${tr.map?.src ? 'เปลี่ยนภาพ' : 'เลือกภาพแผนที่'}</label>
        ${tr.map?.src ? BTN(`data-unmap="${i}"`, 'เอาภาพออก') : ''}</div>
      ${tr.stay?.on ? '' : BTN(`data-nextday="${i}"`, '+ ไปอีกวัน (คัดลอกรายการนี้เป็นวันถัดไป)', 'small')}
    </div>`).join('')}
    ${BTN('data-addtrip="1"', '+ เพิ่มการเดินทาง', 'small')}
  </div>`;
}

function extrasCard(d) {
  const ex = d.extras || [];
  return `<div class="card"><h3>รายการค่าใช้จ่ายอื่นในประมาณการ</h3>
    <p class="muted small">ค่าเบี้ยเลี้ยงและค่าน้ำมันคำนวณจากการเดินทางให้แล้ว เพิ่มเฉพาะรายการอื่น</p>
    ${ex.map((x, i) => `<div class="group">
      <div class="row between">${I(`extras.${i}.name`, x.name, 'ชื่อรายการ', 'class="grow"')}${TOOLS('extras', i, ex.length)}</div>
      <div class="grid4">${F('จำนวน', I(`extras.${i}.qty`, x.qty, '', NUM))}${F('หน่วย', I(`extras.${i}.unit`, x.unit))}${F('ราคา/หน่วย', I(`extras.${i}.price`, x.price, '', NUM))}${F('หมวด', SEL(`extras.${i}.kind`, x.kind || 'use', KINDS))}</div>
    </div>`).join('')}
    ${BTN('data-addextra="1"', '+ เพิ่มรายการ')}
    <div class="sum-line" data-info="estimate"></div>
  </div>`;
}

function signersCard(d) {
  const s = d.signers || {};
  const row = (k, label) => `<h4>${label}</h4><div class="grid2">${F('ชื่อ', I(`signers.${k}.name`, s[k]?.name, '', 'list="cpeople"'))}${F('ตำแหน่ง', I(`signers.${k}.position`, s[k]?.position))}</div>`;
  return `<div class="card"><h3>ผู้ลงความเห็นและผู้อนุมัติ</h3>
    ${row('plan', 'งานแผนงาน')}${row('supply', 'งานพัสดุ')}${row('finance', 'งานการเงิน')}${row('budgetHead', 'หัวหน้ากลุ่มงานบริหารงบประมาณ')}${row('director', 'ผู้อำนวยการ')}
    ${F('ยศหรือคำนำหน้าผู้อำนวยการ (ถ้ามี)', I('signers.director.rank', s.director?.rank, 'เช่น ว่าที่ร้อยเอก'))}
  </div>`;
}

function claimCard(d) {
  const trips = d.trips || [];
  const claims = d.claims || [];
  const free = trips.filter((tr) => !claims.some((c) => c.tripId === tr.id));
  const where = [['school', 'โรงเรียน'], ['home', 'บ้านพัก']];
  return `<div class="card"><h3>ชุดเบิกค่าเดินทาง (แบบ ๘๗๐๘ · บก ๑๑๑ · หลักฐานการจ่ายเงิน)</h3>
    <p class="muted small">ระบบสร้างให้การเดินทางละ ๑ ชุด ผู้ขอเบิกคือครูคนแรก แก้ครู นักเรียน หรือรถที่การเดินทาง ชุดเบิกจะเปลี่ยนตาม</p>
    ${claims.map((c, i) => {
    const tr = trips.find((x) => x.id === c.tripId);
    const p = `claims.${i}`; const lk = isLinked(c) && !!tr;
    return `<div class="group claim">
      <div class="row between"><b>ชุดเบิก ${i + 1}${tr ? ` · ${esc(shortDate(tr.date))} ${esc(cleanText(tr.label))}` : ' · ไม่พบการเดินทางที่อ้างถึง'}</b>${TOOLS('claims', i, claims.length)}</div>
      ${lk ? `<div class="auto-box"><b>เชื่อมกับการเดินทางที่ ${trips.indexOf(tr) + 1}</b><br><span data-info="link:${i}"></span></div>
      <div class="row wrap">${BTN('data-totrips="1"', 'แก้ครู นักเรียน รถ ที่การเดินทาง', 'small')}${BTN(`data-unlink="${i}"`, 'แยกแก้เอง')}</div>`
    : tr ? `<p class="muted small">${c.oldDiff ? 'ข้อมูลชุดนี้ไม่ตรงกับการเดินทาง จึงยังไม่ได้เชื่อมให้' : 'ชุดนี้แยกแก้เอง ไม่เปลี่ยนตามการเดินทาง'}</p>${BTN(`data-link="${i}"`, 'เชื่อมกับการเดินทาง', 'small')}` : ''}
      <div class="sum-line" data-info="claim:${i}"></div>
      <div class="grid2">${F('วันที่เขียนแบบ ๘๗๐๘', D(`${p}.date`, c.date))}${F('ลงวันที่ของบันทึกที่อนุมัติ', D(`${p}.orderDate`, c.orderDate))}</div>
      ${F('ตามคำสั่ง/บันทึก', I(`${p}.orderText`, c.orderText))}
      <div class="grid2">${F('ผู้ขอเบิก', I(`${p}.requester.name`, c.requester?.name, '', 'list="cpeople"'))}${F('ตำแหน่ง', I(`${p}.requester.position`, c.requester?.position))}</div>
      ${F('ไปปฏิบัติราชการ', T(`${p}.mission`, c.mission, 2))}
      ${F('สถานที่ (ในแบบ ๘๗๐๘)', I(`${p}.toPlace`, c.toPlace))}
      ${lk ? '' : F('สถานที่ชื่อเต็ม (ใน บก ๑๑๑)', I(`${p}.toPlaceFull`, c.toPlaceFull))}
      <div class="${lk ? 'grid2' : 'grid3'}">${F('ออกเดินทางจาก', SEL(`${p}.departFrom`, c.departFrom, where))}${lk ? '' : F('วันที่ไป', D(`${p}.departDate`, c.departDate))}${F('เวลาไป', I(`${p}.departTime`, c.departTime, '07.30'))}</div>
      <div class="grid3">${F('กลับถึง', SEL(`${p}.returnTo`, c.returnTo, where))}${F('วันที่กลับ', D(`${p}.returnDate`, c.returnDate))}${F('เวลากลับ', I(`${p}.returnTime`, c.returnTime, '16.30'))}</div>
      ${F('ขอเบิกสำหรับ', SEL(`${p}.forWhom`, c.forWhom, [['self', 'ข้าพเจ้า'], ['group', 'คณะเดินทาง']]))}
      ${lk ? F('จำนวนวันเบี้ยเลี้ยง', I(mealDaysPath(d, i), c.mealDays, '', NUM)) : `<h4>ครู</h4>${personList(`${p}.teachers`, c.teachers, true, '+ เพิ่มครู')}
      <h4>นักเรียน</h4>${personList(`${p}.students`, c.students, false, '+ เพิ่มนักเรียน')}
      <div class="grid3">${F('เบี้ยเลี้ยงครู', I(`${p}.teacherRate`, c.teacherRate, '', NUM))}${F('เบี้ยเลี้ยงนักเรียน', I(`${p}.studentRate`, c.studentRate, '', NUM))}${F('จำนวนวัน', I(`${p}.mealDays`, c.mealDays, '', NUM))}</div>
      ${carList(d, p, c)}
      ${F('ค่าน้ำมัน บาท/กม.', I(`${p}.perKm`, c.perKm, '', NUM))}`}
      <div class="grid3">${F('ค่าที่พัก ประเภท', I(`${p}.lodgingType`, c.lodgingType, '-'))}${F('จำนวนวัน', I(`${p}.lodgingDays`, c.lodgingDays, '-', NUM))}${F('รวม (บาท)', I(`${p}.lodgingAmount`, c.lodgingAmount, '-', NUM))}</div>
      <div class="grid2">${F('ค่าใช้จ่ายอื่น', I(`${p}.otherText`, c.otherText, '-'))}${F('จำนวนเงิน (บาท)', I(`${p}.otherAmount`, c.otherAmount, '-', NUM))}</div>
      ${F('หลักฐานการจ่ายที่แนบ (ฉบับ)', I(`${p}.docs`, c.docs, '', NUM))}
      <h4>สัญญายืมเงิน (ไม่มีให้ใส่ -)</h4>
      <div class="grid2">${F('เลขที่', I(`${p}.loanNo`, c.loanNo))}${F('วันที่', I(`${p}.loanDate`, c.loanDate))}</div>
      <div class="grid2">${F('ชื่อผู้ยืม', I(`${p}.loanName`, c.loanName))}${F('จำนวนเงิน', I(`${p}.loanAmount`, c.loanAmount))}</div>
      <h4>หมายเหตุในแบบ ๘๗๐๘ หน้า ๒</h4>
      ${CHK(`${p}.notesAuto`, c.notesAuto, 'ให้ระบบเขียนหมายเหตุให้')}
      ${c.notesAuto ? `<div class="auto-box" data-info="notes:${i}"></div>`
    : T(`${p}.notes`, (c.notes || []).join('\n'), 4, 'หนึ่งบรรทัดต่อหนึ่งข้อ', 'data-lines="1"')}
      <h4>หมายเหตุใน บก ๑๑๑</h4>
      ${carsOf(d, c).length > 1 ? '<p class="muted small">ระบบเขียน "ขอเบิกเพียง ... บาท" ตามยอดของรถแต่ละคัน แก้ได้บนหน้า บก ๑๑๑ ของคันนั้น</p>'
    : `${CHK(`${p}.bkNoteAuto`, c.bkNoteAuto, 'ใช้ "ขอเบิกเพียง ... บาท" ตามค่าพาหนะ')}
      ${c.bkNoteAuto ? '' : I(`${p}.bkNote`, c.bkNote)}`}
    </div>`;
  }).join('')}
    ${free.length ? `<div class="row wrap"><select id="newclaim">${free.map((tr) => `<option value="${esc(tr.id)}">${esc(`${shortDate(tr.date) || 'ยังไม่ระบุวันที่'} ${cleanText(tr.label)}`)}</option>`).join('')}</select>
      ${BTN('data-addclaim="1"', '+ สร้างชุดเบิกจากการเดินทางนี้', 'small')}</div>`
    : (trips.length ? '<p class="muted small">ทุกการเดินทางมีชุดเบิกแล้ว</p>' : '<p class="muted small">เพิ่มการเดินทางก่อน แล้วจึงสร้างชุดเบิก</p>')}
  </div>`;
}

// ---------- การ์ดของตัวช่วยกรอก (wizard.js): ถามเฉพาะช่องที่จำเป็น ช่องที่เหลืออยู่ใน "รายละเอียดเพิ่ม" ----------
const MORE = (inner) => `<details class="wiz-more"><summary>รายละเอียดเพิ่ม (ไม่บังคับ)</summary>${inner}</details>`;
const wTrips = (d, f) => (d.trips || []).map((tr, i, all) => `<div class="group trip">${all.length > 1 ? `<div class="row between"><b>รายการที่ ${i + 1}${tr.date ? ` · ${esc(shortDate(tr.date))}` : ''}</b>${f.tools ? TOOLS('trips', i, all.length) : ''}</div>` : ''}${f(tr, i)}</div>`).join('');
const WIZ = {
  w1: (d) => `<div class="card">
    ${F('ต้องการทำเอกสารส่วนไหน', SEL('parts', d.parts || 'all', [['all', 'ทั้งชุด: ขออนุมัติใช้เงิน + ใบเบิก'], ['a', 'เฉพาะขออนุมัติใช้เงิน (ยังไม่ได้ไป)'], ['b', 'เฉพาะใบเบิก (ขออนุมัติไปแล้ว)']]))}
    ${F('ชื่องาน', T('eventName', d.eventName, 2, 'เช่น “Smart Kids SKT2 Challenge” ปีการศึกษา 2569'))}
    ${F('ไปทำอะไร', I('purpose', d.purpose, 'เช่น การพานักเรียนเข้าร่วมการแข่งขัน'))}
    <h4>หนังสือเชิญ/หนังสือต้นเรื่อง</h4>
    ${F('จากหน่วยงาน (ชื่อเต็ม)', I('refOrg', d.refOrg, 'เช่น สำนักงานเขตพื้นที่การศึกษาประถมศึกษาสุโขทัย เขต 2'))}
    <div class="grid2">${F('เลขที่หนังสือ', I('refNo', d.refNo, 'เช่น ศธ 04159/ว 4096'))}${F('ลงวันที่', D('refDate', d.refDate))}</div>
    ${MORE(`${F('ชื่อย่อหน่วยงาน', I('refShort', d.refShort, 'เช่น สพป.สุโขทัย เขต 2'))}${F('รายการที่เข้าร่วม', T('eventItems', d.eventItems, 2))}`)}</div>`,
  w2: (d) => `<div class="card">
    ${F('โครงการ', I('project', d.project))}${F('กิจกรรม', I('activity', d.activity))}
    ${F('ประเภทเงิน', SEL('fund', d.fund, FUNDS.map((f) => [f[0], f[1]])))}${d.fund === 'other' ? F('ระบุชื่อเงิน', I('fundOther', d.fundOther)) : ''}
    <div class="grid2">${F('งบที่ได้รับจัดสรร (บาท)', I('allocated', d.allocated, '', NUM))}${F('เงินคงเหลือก่อนใช้ครั้งนี้ (บาท)', I('remainingBefore', d.remainingBefore, '', NUM))}</div>
    ${MORE(`<div class="grid2">${F('ปีการศึกษา', I('schoolYear', d.schoolYear, '', NUM))}${F('ปีงบประมาณ', I('budgetYear', d.budgetYear, '', NUM))}</div>`)}</div>`,
  w3: (d) => {
    const one = (tr, i) => {
      const ci = (d.claims || []).findIndex((c) => c.tripId === tr.id); const c = d.claims?.[ci];
      return `<div class="grid3">${F(tr.stay?.on ? 'วันที่ไป' : 'วันที่เดินทาง', D(`trips.${i}.date`, tr.date))}${c && !tr.stay?.on ? `${F('ออกเดินทาง', I(`claims.${ci}.departTime`, c.departTime, '07.30', NUM))}${F('กลับถึง', I(`claims.${ci}.returnTime`, c.returnTime, '16.30', NUM))}` : ''}</div>
        ${stayFields(tr, i)}<div class="sum-line" data-info="when:${i}"></div>
        ${F('สถานที่ไป (ชื่อเต็ม)', I(`trips.${i}.venue`, tr.venue, 'เช่น โรงเรียน... อำเภอ... จังหวัด...'))}
        ${MORE(`${F('ชื่อรายการแข่งขัน/กิจกรรมของรายการนี้', I(`trips.${i}.title`, tr.title, 'เช่น รายการการแข่งขันอัจฉริยภาพทางคณิตศาสตร์'))}${F('ชื่อย่อในประมาณการ', I(`trips.${i}.label`, tr.label, 'เช่น คณิตศาสตร์'))}`)}
        ${tr.stay?.on ? '' : BTN(`data-nextday="${i}"`, '+ ไปอีกวัน (คัดลอกรายการนี้)', 'small')}`;
    };
    one.tools = true;
    return `<div class="card">${wTrips(d, one)}${BTN('data-addtrip="1"', '+ เพิ่มอีกรายการ (คนละที่หรือคนละกลุ่ม)')}</div>`;
  },
  w4: (d) => `<div class="card">${wTrips(d, (tr, i) => `<h4>ครู</h4>${personList(`trips.${i}.teachers`, tr.teachers, true, '+ เพิ่มครู')}<h4>นักเรียน</h4>${personList(`trips.${i}.students`, tr.students, false, '+ เพิ่มนักเรียน')}`)}
    ${MORE(`<div class="grid2">${F('เบี้ยเลี้ยงครู/คน/วัน', I('rates.teacher', d.rates?.teacher, '', NUM))}${F('เบี้ยเลี้ยงนักเรียน/คน/วัน', I('rates.student', d.rates?.student, '', NUM))}</div>`)}</div>`,
  w5: (d) => `<div class="card">${wTrips(d, (tr, i) => `${carList(d, `trips.${i}`, tr)}
    ${d.parts === 'b' ? '' : `<h4>ภาพแผนที่ระยะทาง</h4>${tr.map?.src ? `<img class="map-thumb" src="${esc(tr.map.src)}" alt="แผนที่ ${i + 1}">` : '<p class="muted small">แคปหน้าจอ Google Maps ที่เห็นระยะทาง (เพิ่มทีหลังได้)</p>'}
    <label class="btn small"><input type="file" accept="image/*" data-map="${i}" hidden>${tr.map?.src ? 'เปลี่ยนภาพ' : 'เลือกภาพแผนที่'}</label>`}`)}</div>`,
};

// only: เลือกแสดงเฉพาะบางการ์ด (หน้าต่างย่อยของหน้าแก้แบบกระดาษ) เช่น ['trips']
export function drawClaimEditor(root, H, only = root._only) {
  root._only = only;
  const d = syncLinks(H.doc());
  const A = d.parts !== 'b'; const B = d.parts !== 'a';
  if (only) {
    const card = { project: projectCard, trips: tripCard, extras: extrasCard, signers: signersCard, claims: claimCard, ...WIZ };
    root.innerHTML = `${only.map((k) => card[k](d)).join('')}<datalist id="cpeople">${H.people.map((p) => `<option value="${esc(p.name)}">`).join('')}</datalist>`;
    bindClaimEditor(root, H); updateInfo(root, d);
    return;
  }
  root.innerHTML = `
    <div class="card"><h3>ชุดเอกสารที่ต้องการ</h3>
      ${F('สร้างส่วนใด', SEL('parts', d.parts, [['all', 'ทั้งชุด (ขออนุมัติใช้เงิน + เบิกค่าเดินทาง)'], ['a', 'เฉพาะขออนุมัติใช้เงิน'], ['b', 'เฉพาะเบิกค่าเดินทาง']]))}
      <details class="order"><summary>ลำดับหน้าในไฟล์</summary><ol data-info="order"></ol></details>
    </div>
    ${A ? memoCard(d, H) : ''}
    ${projectCard(d)}
    ${tripCard(d)}
    ${A ? extrasCard(d) + signersCard(d) : ''}
    ${B ? claimCard(d) : ''}
    <datalist id="cpeople">${H.people.map((p) => `<option value="${esc(p.name)}">`).join('')}</datalist>`;
  bindClaimEditor(root, H);
  updateInfo(root, d);
}

// ข้อมูลคำนวณที่แสดงในตัวแก้ (อัปเดตทุกครั้งที่พิมพ์ โดยไม่วาดตัวแก้ใหม่)
function updateInfo(root, d) {
  const set = (k, html) => { const el = root.querySelector(`[data-info="${k}"]`); if (el) el.innerHTML = html; };
  const rows = estimateRows(d);
  set('estimate', `รวมประมาณการ <b>${fmtNum(estimateTotal(d))}</b> บาท (${rows.length} รายการ)`);
  const rem = remainingAfter(d);
  set('budget', `ใช้ครั้งนี้ <b>${fmtNum(estimateTotal(d))}</b> บาท · คงเหลือหลังใช้ <b class="${rem < 0 ? 'bad' : ''}">${fmtNum(rem)}</b> บาท`);
  if (d.memoAuto && d.parts !== 'b') {
    const a = memoAuto(d);
    set('memo', `<b>เรื่อง</b> ${esc(a.subject)}<br>${a.paras.map((p) => esc(p)).join('<br>')}`);
  }
  set('order', pageOrder(d).map((x) => `<li>${esc(x)}</li>`).join(''));
  (d.trips || []).forEach((tr, i) => {
    set(`cars:trips.${i}`, carSum(d, carsOf(d, tr), d.rates?.perKm));
    const st = stayOf(tr, d);
    const wc = (d.claims || []).find((c) => c.tripId === tr.id); const lim = wc && tr.date && !tr.stay?.on ? mealLimit(wc) : null;
    set(`when:${i}`, lim ? `ไปราชการ ${Math.floor(lim.min / 60)} ชั่วโมง${lim.min % 60 ? ` ${lim.min % 60} นาที` : ''} · ตามเกณฑ์เบิกเบี้ยเลี้ยงได้ <b>${lim.days === 0.5 ? 'ครึ่ง' : lim.days}</b> วัน` : '');
    set(`stay:${i}`, !st ? 'ใส่วันที่ไปและวันที่กลับ (หลังวันที่ไป)' : `พัก ${st.nights} คืน · ${st.dur ? `รวม ${st.dur.days * 24 + st.dur.hours} ชั่วโมง ` : ''}เบี้ยเลี้ยง <b>${fmtNum(st.days)}</b> วัน · ค่าที่พัก <b>${fmtNum(st.total)}</b> บาท`);
  });
  $$('[data-caruser]', root).forEach((el) => { if (el === document.activeElement) return; const x = getPath(d, el.dataset.caruser); const v = getPath(d, el.dataset.p.replace(/\.user$/, '')); if (x && v) el.innerHTML = carUserOptions(x, v); });
  (d.claims || []).forEach((c, i) => {
    const nT = (c.teachers || []).map((x) => cleanText(x.name)).filter(Boolean); const nS = (c.students || []).filter((x) => cleanText(x.name)).length;
    set(`link:${i}`, `ครู ${nT.length} คน${nT.length ? ` (${nT.map(esc).join(', ')})` : ''} · นักเรียน ${nS} คน · รถ ${(c.vehicles || []).filter((v) => num(v.km)).length} คัน`);
    set(`cars:claims.${i}`, carSum(d, carsOf(d, c), c.perKm));
    const k = claimCalc(d, c);
    set(`claim:${i}`, `รวมเบิก <b>${fmtNum(k.total)}</b> บาท · เบี้ยเลี้ยง ${fmtNum(k.meals)} · ค่าพาหนะ ${fmtNum(k.vehicle)}${k.lodging ? ` · ที่พัก ${fmtNum(k.lodging)}` : ''}${k.other ? ` · อื่น ๆ ${fmtNum(k.other)}` : ''}`);
    if (c.notesAuto) set(`notes:${i}`, claimNotes(d, c).map((x) => esc(x)).join('<br>'));
  });
}

function setPath(doc, path, v, asLines) {
  const k = path.split('.');
  let o = doc;
  for (let i = 0; i < k.length - 1; i++) {
    const key = /^\d+$/.test(k[i]) ? +k[i] : k[i];
    if (o[key] === undefined || o[key] === null) o[key] = /^\d+$/.test(k[i + 1]) ? [] : {};
    o = o[key];
  }
  const last = /^\d+$/.test(k[k.length - 1]) ? +k[k.length - 1] : k[k.length - 1];
  o[last] = asLines ? String(v ?? '').split('\n').map((x) => x.trim()).filter(Boolean) : v;
}
const getPath = (doc, path) => path.split('.').reduce((o, x) => (o == null ? o : o[/^\d+$/.test(x) ? +x : x]), doc);

// แก้ชื่อครูที่เป็นผู้ใช้รถ → ชื่อผู้ใช้รถเปลี่ยนตาม
function followName(doc, path, v) {
  const m = /^((?:trips|claims)\.\d+)\.teachers\.\d+\.name$/.exec(path); if (!m) return;
  const was = cleanText(getPath(doc, path)); if (!was) return;
  carsOf(doc, getPath(doc, m[1])).forEach((c) => { if (cleanText(c.user) === was) c.user = v; });
}
// เพิ่ม/ลบรถในชุดเบิก → จำนวนหลักฐานที่แนบ (บก ๑๑๑ คันละใบ) เปลี่ยนตาม
function carDocs(doc, base, before) {
  if (!/^claims\./.test(base)) return;
  const c = getPath(doc, base); c.docs = Math.max(0, num(c.docs) + Math.max(1, c.vehicles.length) - Math.max(1, before));
}

// ย่อภาพแผนที่ให้ด้านยาวไม่เกิน 1400 px (JPEG) เก็บในเอกสาร
export async function mapFromFile(file) {
  if (!/^image\//.test(file.type) || !window.createImageBitmap) throw new Error('เลือกไฟล์รูปภาพ (ภาพหน้าจอแผนที่)');
  const bmp = await createImageBitmap(file);
  const k = Math.min(1, 1400 / Math.max(bmp.width, bmp.height));
  const c = document.createElement('canvas');
  c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k);
  const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
  g.drawImage(bmp, 0, 0, c.width, c.height);
  return { src: c.toDataURL('image/jpeg', 0.8), w: c.width, h: c.height };
}

function bindClaimEditor(root, H) {
  const d = () => H.doc();
  const redraw = () => { H.changed(); drawClaimEditor(root, H); };
  // ช่องที่เปลี่ยนแล้วต้องวาดตัวแก้ใหม่ (แสดง/ซ่อนส่วน)
  const STRUCT = /^(parts|memoAuto|fund|trips\.\d+\.stay\.on|claims\.\d+\.(notesAuto|bkNoteAuto))$/;
  $$('[data-p]', root).forEach((el) => {
    const ev = el.tagName === 'SELECT' || el.type === 'checkbox' || el.type === 'date' ? 'change' : 'input';
    el.addEventListener(ev, () => {
      const p = el.dataset.p; const doc = d();
      const v = el.type === 'checkbox' ? el.checked : el.value;
      if (p === 'memoAuto' && !v) { const a = memoAuto(doc); doc.subject = a.subject; doc.paras = [...a.paras]; }
      const nm = /^claims\.(\d+)\.notesAuto$/.exec(p);
      if (nm && !v) { const c = doc.claims[+nm[1]]; c.notes = claimNotes(doc, { ...c, notesAuto: true }); }
      const bm = /^claims\.(\d+)\.bkNoteAuto$/.exec(p);
      if (bm && !v) { const c = doc.claims[+bm[1]]; c.bkNote = bkNote(doc, { ...c, bkNoteAuto: true }); }
      const sm = /^trips\.(\d+)\.stay\.on$/.exec(p);
      if (sm && v) { const tr = doc.trips[+sm[1]]; tr.stay = { ...blankStay(tr), ...(tr.stay?.endDate ? tr.stay : {}) }; }
      followName(doc, p, v);
      setPath(doc, p, v, !!el.dataset.lines);
      if (STRUCT.test(p)) { redraw(); return; }
      H.changed(); updateInfo(root, doc);
    });
  });
  // เลือกชื่อครูจากรายชื่อ → เติมตำแหน่งให้
  $$('.p-name', root).forEach((el) => {
    el.addEventListener('change', () => {
      const p = H.findPerson(el.value); if (!p) return;
      const pos = el.parentElement.querySelector('.p-pos');
      if (pos && !pos.value.trim()) { pos.value = p.tablePosition || ''; setPath(d(), pos.dataset.p, pos.value); }
      el.value = p.name; followName(d(), el.dataset.p, p.name); setPath(d(), el.dataset.p, p.name); H.changed(); updateInfo(root, d());
    });
  });
  const cs = root.querySelector('#csigner');
  if (cs) cs.onchange = () => {
    const p = H.people[+cs.value]; if (cs.value === '' || !p) return;
    d().signer = { name: p.name, position: [p.signPosition] }; redraw();
  };
  $$('[data-addp]', root).forEach((b) => { b.onclick = () => { const arr = getPath(d(), b.dataset.addp) || []; arr.push(/students$/.test(b.dataset.addp) ? { name: '' } : { name: '', position: '' }); setPath(d(), b.dataset.addp, arr); redraw(); }; });
  $$('[data-addcar]', root).forEach((b) => {
    b.onclick = () => {
      const x = getPath(d(), b.dataset.addcar); const n = (x.vehicles ||= carsOf(d(), x)).length;
      // ผู้ใช้รถคันใหม่: ครูคนถัดไปที่ยังไม่มีรถ
      const first = cleanText(x.requester?.name || x.teachers?.[0]?.name); const used = x.vehicles.map((v) => cleanText(v.user) || first);
      const next = n ? (x.teachers || []).map((t) => cleanText(t.name)).find((s) => s && !used.includes(s)) : '';
      x.vehicles.push({ ...blankCar(), user: next || '' }); carDocs(d(), b.dataset.addcar, n); redraw();
    };
  });
  $$('[data-copykm]', root).forEach((b) => { b.onclick = () => { const v = getPath(d(), b.dataset.copykm).vehicles; v.forEach((x) => { x.km = v[0].km; }); redraw(); }; });
  $$('[data-addline]', root).forEach((b) => { b.onclick = () => { d()[b.dataset.addline].push(''); redraw(); }; });
  $$('[data-addtrip]', root).forEach((b) => { b.onclick = () => { (d().trips ||= []).push(blankTrip(d())); redraw(); }; });
  $$('[data-nextday]', root).forEach((b) => { b.onclick = () => { const i = +b.dataset.nextday; d().trips.splice(i + 1, 0, nextDayTrip(d().trips[i])); redraw(); }; });
  $$('[data-addextra]', root).forEach((b) => { b.onclick = () => { (d().extras ||= []).push({ name: '', qty: '', unit: '', price: '', kind: 'use' }); redraw(); }; });
  $$('[data-addclaim]', root).forEach((b) => {
    b.onclick = () => {
      const id = root.querySelector('#newclaim')?.value; const tr = (d().trips || []).find((x) => x.id === id); if (!tr) return;
      delete tr.claimOff; redraw();          // syncLinks สร้างให้และเชื่อมกับการเดินทาง
    };
  });
  $$('[data-totrips]', root).forEach((b) => { b.onclick = () => (H.go ? H.go('trips') : root.querySelector('.trip')?.scrollIntoView()); });
  $$('[data-unlink]', root).forEach((b) => { b.onclick = () => { H.pushUndo(); unlinkClaim(d().claims[+b.dataset.unlink]); redraw(); }; });
  $$('[data-link]', root).forEach((b) => {
    b.onclick = () => {
      const c = d().claims[+b.dataset.link];
      if (!H.confirm('ใช้ครู นักเรียน รถ สถานที่ วันที่ และอัตราจากการเดินทางแทนค่าในชุดเบิกนี้ และให้เปลี่ยนตามกันต่อไป? (เวลา ค่าที่พัก สัญญายืมเงิน คงไว้)')) return;
      H.pushUndo(); linkClaim(d(), c); redraw();
    };
  });
  $$('[data-mv]', root).forEach((b) => {
    b.onclick = () => {
      const [path, at, dir] = b.dataset.mv.split(':'); const arr = getPath(d(), path); const i = +at; const j = i + Number(dir);
      if (!arr || j < 0 || j >= arr.length) return;
      [arr[i], arr[j]] = [arr[j], arr[i]];
      if (path === 'trips') sortClaims(d());
      redraw();
    };
  });
  $$('[data-rm]', root).forEach((b) => {
    b.onclick = () => {
      const [path, at] = b.dataset.rm.split(':'); const arr = getPath(d(), path); const i = +at; if (!arr) return;
      const v = arr[i];
      const empty = typeof v === 'string' ? !v.trim() : (v && 'plate' in v) ? !cleanText(v.plate) && !cleanText(v.km) : (v && 'name' in v && !('id' in v)) ? !cleanText(v.name) : false;
      const msg = path === 'trips' ? 'ลบการเดินทางนี้? (ชุดเบิกที่เชื่อมอยู่จะถูกลบด้วย)' : path === 'claims' ? 'ลบชุดเบิกนี้ทั้งชุด?' : 'ลบรายการนี้?';
      if (!empty && !H.confirm(msg)) return;
      H.pushUndo(); arr.splice(i, 1);
      if (path === 'claims') { const tr = (d().trips || []).find((x) => x.id === v.tripId); if (tr) tr.claimOff = true; }
      if (path === 'paras' && !arr.length) arr.push('');
      if (/\.vehicles$/.test(path)) carDocs(d(), path.replace(/\.vehicles$/, ''), arr.length + 1);
      redraw();
    };
  });
  $$('[data-map]', root).forEach((el) => {
    el.onchange = H.guard(async () => {
      const f = el.files[0]; if (!f) return;
      const tr = d().trips[+el.dataset.map];
      try { tr.map = await mapFromFile(f); } finally { el.value = ''; }
      redraw();
    });
  });
  $$('[data-unmap]', root).forEach((b) => { b.onclick = () => { if (!H.confirm('เอาภาพแผนที่ออก?')) return; d().trips[+b.dataset.unmap].map = null; redraw(); }; });
}

// เรื่องของชุดเอกสาร (ใช้เป็นชื่อในประวัติและชื่อไฟล์)
export const claimTitle = (d) => {
  const s = d.memoAuto ? memoAuto(d).subject : cleanText(d.subject);
  return s || 'ขออนุมัติใช้เงินและเบิกค่าเดินทาง';
};
