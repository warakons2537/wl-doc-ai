// หน้ากระดาษ A4 ของชุด "ขออนุมัติใช้เงิน + เบิกค่าเดินทาง" (doc.type = 'claim')
// เรียงทุกหน้าตามไฟล์ Word ที่ claim.js สร้าง พิมพ์แก้ตรงช่องบนกระดาษได้ ไฟล์ Word ยังสร้างจาก claim.js เหมือนเดิม
// ช่องพิมพ์: <span class="f" data-p="path"> · ค่าที่ระบบคำนวณ: <span class="cv" data-c> (อัปเดตเองตอนพิมพ์)
// วันที่: data-dt="path" · ช่องเลือก: data-set="path=ค่า" · เปิด/ปิด: data-tg="path" · ปุ่มเครื่องมือ (ไม่พิมพ์): .cp-tool[data-cact]
import { cleanText, toThaiDigits, MONTHS } from './thai.js';
import {
  FUNDS, KINDS, estimateRows, estimateTotal, memoView, memoAuto, claimCalc, claimNotes, bkNote, bkLabel, isLinked, tripDates, roundBaht, claimAdvice, mealDaysPath, fmtNum, bahtText,
  fullDate, shortDate, dateRangeText, num,
} from './claim.js?v=11';
import { memoBody, PLAIN } from './paper.js?v=5';
import { markup } from './nobreak.js?v=3';

const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const nm = (s) => cleanText(s).replace(/\s+/g, ' ');
const TW = 566.93;                       // twip ต่อ ซม.
const cm = (tw) => `calc(var(--cm) * ${(tw / TW).toFixed(3)})`;

export function claimPagesHtml(d, { people = [] } = {}) {
  const thai = d.thaiDigits !== false;
  const T = (s) => (thai ? toThaiDigits(s) : String(s ?? ''));
  // ---------- ช่อง ----------
  const F = (path, val, ph = '', cls = '', extra = '') => `<span class="f dl ${cls}" data-p="${path}" data-ph="${esc(ph)}" contenteditable="${PLAIN}" spellcheck="false"${extra}>${markup(T(val ?? ''), esc)}</span>`;
  const FA = (auto, ...a) => F(a[0], a[1], a[2], a[3], auto ? ' data-c' : '');      // ช่องที่ระบบเขียนให้ (แก้แล้วเลิกเขียนอัตโนมัติ)
  const V = (s, cls = '') => `<span class="cv ${cls}" data-c>${markup(T(s), esc)}</span>`;   // ค่าคำนวณ
  const VD = (s) => V(s, 'dl');
  const NAME = (path, val, posPath, ph = 'ชื่อ-สกุล') => F(path, val, ph, 'cname', ` data-pos="${posPath}"`);
  const dmy = (iso) => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || '')); if (!m) return null; const y = +m[1]; return { d: +m[3], m: +m[2], y: y > 2400 ? y : y + 543 }; };
  const DT = (path, iso, fmt = fullDate, ph = 'เลือกวันที่') => `<span class="f dl dt" data-dt="${path}" data-c data-ph="${esc(ph)}" tabindex="0" role="button">${esc(T(fmt(iso)))}</span>`;
  const DT3 = (path, iso) => {   // วันที่ .. เดือน .. พ.ศ. ..
    const p = dmy(iso) || {};
    return `วันที่ ${DT(path, iso, () => String(p.d || ''), 'วัน')} เดือน ${DT(path, iso, () => (p.m ? MONTHS[p.m - 1] : ''), 'เดือน')} พ.ศ. ${DT(path, iso, () => String(p.y || ''), 'ปี')}`;
  };
  const BOX = (on) => `<span class="ck ro">${on ? '☑' : '☐'}</span>`;
  const RB = (on, path, v, round = false) => `<span class="ck" data-set="${path}=${v}" data-c role="button" tabindex="0" aria-pressed="${on}">${on ? '☑' : round ? '○' : '☐'}</span>`;
  const TOOL = (act, label) => `<button type="button" class="cp-tool" data-cact="${act}" contenteditable="false">${esc(label)}</button>`;
  // จุดที่ควรเปลี่ยน (ไม่พิมพ์) · กรอบว่างมีไว้ให้หน้าเว็บคัดค่าที่เปลี่ยนเข้าได้
  const advice = claimAdvice(d);
  const ADV = (ci, spot) => `<div class="cp-adv" data-c contenteditable="false">${advice.filter((x) => x.spot === spot && x.ci.includes(ci)).map((x) => `<div class="adv"><span>⚠ ${esc(x.msg)}</span>${x.act ? TOOL(`adv:${esc(x.key)}`, 'แก้ให้') : ''}${TOOL(`advok:${esc(x.key)}`, 'คงไว้')}</div>`).join('')}</div>`;
  const ln = (inner, cls = '', style = '') => `<div class="ln ${cls}"${style ? ` style="${style}"` : ''}>${inner}</div>`;
  const dots = (n = 1) => [...Array(n)].map(() => '<div class="ln dots"></div>').join('');
  const dash = (v) => (v ? fmtNum(v) : '-');

  const pages = [];
  const page = (label, inner, { land = false, mt = 2.5 } = {}) => pages.push(`<section class="a4 cl${land ? ' land' : ''}" data-page="${esc(T(label))}" style="--ml:3;--mr:2;--mt:${mt};--mb:2;--tw:${land ? 24.7 : 16}" lang="th">
    <div class="pg-guide" aria-hidden="true"></div><span class="cl-label" aria-hidden="true">${esc(T(`หน้า ${pages.length + 1} · ${label}`))}</span>
    <div class="pg-body">${inner}</div></section>`);

  const A = d.parts !== 'b'; const B = d.parts !== 'a';
  const S = d.signers || {};
  const school = cleanText(d.fromPlace);

  // ================================================================ ก. ขออนุมัติใช้เงิน
  if (A) {
    // ---- บันทึกข้อความ (ใช้หน้ากระดาษเดียวกับบันทึกข้อความทั่วไป)
    const view = { ...memoView(d) };
    if (thai) { view.subject = T(view.subject); view.paras = (view.paras || []).map(T); view.closing = (view.closing || []).map(T); }
    let memo = memoBody({ ...view, type: 'memo' });
    if (d.memoAuto) memo = memo.replace(/data-p="(subject|paras\.\d+)"/g, 'data-c data-p="$1"');
    page('บันทึกข้อความขออนุมัติใช้เงิน', `<span class="mtag ind" id="indtag" hidden>เยื้อง 2.50 ซม.</span>
      <div class="cp-bar" contenteditable="false">${d.memoAuto
    ? `<span>ระบบเขียนเรื่องและเนื้อหาให้ · พิมพ์แก้ได้เลย</span>`
    : `<span>พิมพ์เรื่องและเนื้อหาเอง</span>${TOOL('memoauto', 'ให้ระบบเขียนให้อีกครั้ง')}`}</div>${memo}`, { mt: 1.5 });

    // ---- หน้าความเห็น/อนุมัติ
    const pre = !!d.prefillBudget;
    const fundOn = (k) => pre && d.fund === k;
    const cellSign = (k, { rank = false } = {}) => `<div class="ln"></div><div class="ln"></div>
      ${rank ? ln(F(`signers.${k}.rank`, S[k]?.rank, 'ยศ (ถ้ามี)', 'nodl'), '', `margin-left:${cm(567)}`) : ''}
      ${ln('ลงชื่อ<span class="lead"></span>', 'sg', `margin-left:${cm(567)}`)}
      ${ln(`(${NAME(`signers.${k}.name`, S[k]?.name, `signers.${k}.position`)})`, 'c')}
      ${ln(F(`signers.${k}.position`, S[k]?.position, 'ตำแหน่ง', 'nodl'), 'c')}
      ${ln(T('วันที่..........เดือน....................พ.ศ...............'), 'c')}`;
    const opt = (text, lead = false) => ln(`${BOX(false)} ${esc(text)}${lead ? '<span class="lead"></span>' : ''}`, 'sg', `margin-left:${cm(284)}`);
    const fundRow = (k, text) => ln(`${RB(fundOn(k), 'fund', k)} ${esc(text)}`, '', `margin-left:${cm(284)}`);
    const money = (label, path, v) => ln(`${esc(label)} ${pre ? (path ? F(path, v, '0', 'num') : VD(fmtNum(v))) : '<span class="lead"></span>'} บาท`, 'sg');
    const L1 = `${ln('<b>ความเห็นของหัวหน้าแผนงานโรงเรียน</b>')}
      ${ln(`${BOX(false)} มีในแผน <span class="sp2"></span>${BOX(false)} ไม่มีในแผน`, '', `margin-left:${cm(284)}`)}
      ${opt('งานนโยบาย', true)}
      ${ln(`โดยใช้เงินจาก ${TOOL('tg:prefillBudget', pre ? '✓ เติมยอดเงินให้' : 'เว้นยอดเงินไว้เขียนเอง')}`)}
      ${fundRow('subsidy', FUNDS[0][1])}${fundRow('free15', FUNDS[1][1])}${fundRow('income', FUNDS[2][1])}
      ${ln(`${RB(fundOn('other'), 'fund', 'other')} เงินอื่น ๆ ${d.fund === 'other' ? F('fundOther', d.fundOther, 'ระบุชื่อเงิน') : '<span class="lead"></span>'}`, 'sg', `margin-left:${cm(284)}`)}
      ${money('งบประมาณที่ได้รับการจัดสรร', 'allocated', d.allocated)}
      ${money('ปัจจุบันงบประมาณคงเหลือ', 'remainingBefore', d.remainingBefore)}
      ${money('งบประมาณที่ขอดำเนินการครั้งนี้', '', estimateTotal(d))}
      ${opt('งปม. เหลือพอดำเนินการ')}${opt('งปม. ไม่พอดำเนินการ')}
      ${ln('เห็นควร<span class="lead"></span>', 'sg', `margin-left:${cm(851)}`)}
      ${cellSign('plan')}`;
    const R1 = `${ln('<b>ความเห็นของหัวหน้ากลุ่มงานบริหารงบประมาณ</b>')}
      ${opt('ทราบ เห็นควรอนุมัติ')}${opt('ไม่ควรอนุมัติ')}${ln('เพราะ<span class="lead"></span>', 'sg')}
      ${cellSign('finance')}<div class="ln"></div>
      ${ln('<b>ความเห็นของหัวหน้ากลุ่มงานบริหารงบประมาณ</b>')}
      ${opt('เห็นควรอนุมัติ โดยมอบพัสดุดำเนินการ')}${opt('ไม่ควรอนุมัติ')}${ln('เพราะ<span class="lead"></span>', 'sg')}
      ${cellSign('budgetHead')}`;
    const L2 = `${ln('<b>ความเห็นของเจ้าหน้าที่พัสดุ กลุ่มงานบริหาร<br>งบประมาณ</b>')}
      ${opt('ทราบ เห็นควรอนุมัติ')}${opt('ไม่ควรอนุมัติ')}${ln('เพราะ<span class="lead"></span>', 'sg')}
      ${cellSign('supply')}`;
    const R2 = `${ln('<b>การพิจารณาสั่งการของผู้บริหารโรงเรียน</b>')}
      ${opt('ทราบ')}
      ${ln(`${BOX(false)} อนุมัติ <span class="sp2"></span>${BOX(false)} ไม่อนุมัติ`, '', `margin-left:${cm(284)}`)}
      ${opt('ความเห็นอื่น ๆ', true)}
      ${cellSign('director', { rank: true })}`;
    page('หน้าความเห็น/อนุมัติ', `<table class="cl-tbl appr"><colgroup><col style="width:50%"><col></colgroup>
      <tr style="height:${cm(8650)}"><td>${L1}</td><td>${R1}</td></tr><tr style="height:${cm(5450)}"><td>${L2}</td><td>${R2}</td></tr></table>`);

    // ---- ประมาณการค่าใช้จ่าย
    const rows = estimateRows(d); const total = estimateTotal(d);
    const inPar = [cleanText(d.purpose), cleanText(d.eventName), dateRangeText(tripDates(d))].filter(Boolean).join(' ');
    const EST = [454, 2041, 1077, 850, 1304, 1134, 1077, 1134];
    const rateOf = { teacher: 'rates.teacher', student: 'rates.student', fuel: 'rates.perKm' };
    const tripRows = rows.filter((r) => r.what !== 'extra');
    const cell = (k, kind, amount) => KINDS.map(([kk]) => `<td class="rt">${V(kind === kk && amount ? fmtNum(amount) : '')}</td>`).join('');
    const body = tripRows.map((r, i) => `<tr><td class="c">${V(String(i + 1))}</td><td>${V(r.name)}${r.sub ? `<br>${V(r.sub)}` : ''}</td>
        <td class="c">${V(r.qty)}${r.qty2 ? `<br>${V(r.qty2)}` : ''}</td><td class="c">${r.what === 'lodging' ? F(`trips.${d.trips.findIndex((x) => x.id === r.trip)}.stay.rate`, r.price, '0', 'nodl num') : F(rateOf[r.what], d.rates?.[r.what === 'fuel' ? 'perKm' : r.what], '0', 'nodl num')}</td>${cell(0, r.kind, r.amount)}</tr>`).join('')
      + (d.extras || []).map((ex, xi) => {
        const amount = roundBaht(d, num(ex.qty) * num(ex.price));
        return `<tr><td class="c">${V(cleanText(ex.name) ? String(tripRows.length + (d.extras || []).slice(0, xi + 1).filter((e) => cleanText(e.name)).length) : '')}</td>
          <td>${F(`extras.${xi}.name`, ex.name, 'ชื่อรายการ', 'nodl')}<span class="rowtools" contenteditable="false"><select class="kind" data-p="extras.${xi}.kind" aria-label="หมวด">${KINDS.map(([kk, n]) => `<option value="${kk}" ${(ex.kind || 'use') === kk ? 'selected' : ''}>${n}</option>`).join('')}</select>${TOOL(`rmextra:${xi}`, '✕')}</span></td>
          <td class="c">${F(`extras.${xi}.qty`, ex.qty, '0', 'nodl num')} ${F(`extras.${xi}.unit`, ex.unit, 'หน่วย', 'nodl')}</td><td class="c">${F(`extras.${xi}.price`, ex.price, '0', 'nodl num')}</td>${cell(0, ex.kind || 'use', cleanText(ex.name) ? amount : 0)}</tr>`;
      }).join('');
    page('ประมาณการค่าใช้จ่าย', `${ln('<b>ประมาณการค่าใช้จ่าย</b>', 'c big')}
      ${ln(`<b>ชื่อกิจกรรม</b> ${F('activity', d.activity, 'ชื่อกิจกรรม')} ${V(inPar ? `(${inPar})` : '')}`, 'just')}
      ${ln(`<b>เป็นส่วนหนึ่งของโครงการ</b> ${F('project', d.project, 'ชื่อโครงการ')} ประจำปีการศึกษา ${F('schoolYear', d.schoolYear, 'ปี')}`)}
      ${ln(`<b>งบประมาณที่ได้รับอนุมัติ</b> ${F('allocated', d.allocated, '0', 'num')} บาท`)}
      <table class="cl-tbl est"><colgroup>${EST.map((w) => `<col style="width:${cm(w)}">`).join('')}</colgroup>
        <tr><th rowspan="2">ที่</th><th rowspan="2">รายการ</th><th rowspan="2">จำนวน<br>หน่วย</th><th rowspan="2">ราคา/<br>หน่วย</th><th colspan="4">จำนวนเงิน(บาท)</th></tr>
        <tr>${KINDS.map(([, n]) => `<th>${n}</th>`).join('')}</tr>
        ${body || `<tr><td colspan="8" class="c muted-p">ยังไม่มีรายการ · เพิ่มการเดินทาง (ค่าเบี้ยเลี้ยง/ค่าน้ำมันคำนวณให้) หรือเพิ่มรายการอื่น</td></tr>`}
        <tr><td colspan="4" class="c"><b>รวมทั้งสิ้น</b></td><td colspan="4" class="rt"><b>${V(`${fmtNum(total)} บาท`)}</b></td></tr></table>
      <div class="cp-row" contenteditable="false">${TOOL('addextra', '+ รายการค่าใช้จ่ายอื่น')}${TOOL('dlg:trips', 'แก้การเดินทาง (ครู นักเรียน ระยะทาง)')}</div>
      ${ln(V(`(${bahtText(total)})`), 'rt')}
      <div class="ln"></div><div class="ln"></div>
      <div class="cl-sign" style="margin-left:${cm(2268)}">${ln('ลงชื่อ<span class="lead"></span>ผู้ประมาณการค่าใช้จ่าย', 'sg')}
        ${ln(`(${V(nm(d.signer?.name))})`, 'c')}${ln(V(`ตำแหน่ง ${nm((d.signer?.position || [])[0] || '')}`), 'c')}</div>`);

    // ---- แผนที่ระยะทาง (๒ ภาพต่อหน้า)
    const trips = d.trips || [];
    for (let i = 0; i < trips.length; i += 2) {
      const one = (tr, j) => `<div class="cl-mapbox">
        ${ln(`${F('mapPrefix', d.mapPrefix, 'คำนำหน้าหัวข้อ', 'nodl')} ${F(`trips.${j}.title`, tr.title, 'หัวข้อแผนที่/รายการ', 'nodl')}`, 'c b big')}
        ${ln(`วันที่ ${DT(`trips.${j}.date`, tr.date)}`, 'c b big')}
        ${ln(F(`trips.${j}.venue`, tr.venue, 'สถานที่ (ชื่อเต็ม)', 'nodl'), 'c b big')}
        <div class="cl-map${tr.map?.src ? ' has' : ''}" data-cact="map:${j}" role="button" tabindex="0" contenteditable="false">${tr.map?.src ? `<img src="${esc(tr.map.src)}" alt="แผนที่ระยะทาง ${j + 1}">` : '<span>แตะเพื่อเลือกภาพแผนที่ระยะทาง<br><small>(ไม่มีภาพ ในไฟล์จะเป็นกรอบว่าง)</small></span>'}</div>
        ${tr.map?.src ? `<div class="cp-row" contenteditable="false">${TOOL(`map:${j}`, 'เปลี่ยนภาพ')}${TOOL(`unmap:${j}`, 'เอาภาพออก')}</div>` : ''}</div>`;
      page(`แผนที่ระยะทาง ${trips.slice(i, i + 2).map((x) => shortDate(x.date) || '?').join(', ')}`, one(trips[i], i) + (trips[i + 1] ? one(trips[i + 1], i + 1) : ''));
    }
  }

  // ================================================================ ข. เบิกค่าเดินทาง (ต่อการเดินทาง ๑ ครั้ง)
  if (B) (d.claims || []).forEach((c, ci) => {
    const p = `claims.${ci}`;
    // ชุดเบิกที่เชื่อมกับการเดินทาง: ช่องที่มาจากการเดินทางแก้แล้วเก็บที่การเดินทาง (เปลี่ยนทั้งชุด)
    const ti = isLinked(c) ? (d.trips || []).findIndex((x) => x.id === c.tripId) : -1; const lk = ti >= 0;
    const src = lk ? `trips.${ti}` : p; const perKmPath = lk ? 'rates.perKm' : `${p}.perKm`; const dlg = lk ? 'dlg:trips' : 'dlg:claims';
    const mealPath = mealDaysPath(d, ci);
    const k = claimCalc(d, c);
    const dd = shortDate(c.departDate) || '?';
    const schoolShort = school.replace(/^โรงเรียน/, '');
    // ---- แบบ ๘๗๐๘ หน้า ๑
    const others = k.T.filter((x) => nm(x.name) !== nm(c.requester?.name));
    const comp = [...others.map((x) => `${nm(x.name)} ตำแหน่ง ${nm(x.position)}`), ...k.St.map((x) => nm(x.name))];
    if (comp.length > 1) comp[comp.length - 1] = `และ ${comp[comp.length - 1]}`;
    const dur = k.dur;
    page(`แบบ ๘๗๐๘ ส่วนที่ ๑ หน้า ๑ (${dd})`, `${c.oldDiff ? `<div class="cp-bar" contenteditable="false"><span>ใบเบิกนี้ข้อมูลไม่ตรงกับการเดินทาง และยังไม่อัปเดตตาม</span>${TOOL(`link:${ci}`, 'อัปเดตจากการเดินทาง')}</div>` : ''}
      ${ln(`สัญญาเงินยืมเลขที่ ${F(`${p}.loanNo`, c.loanNo, '-')} วันที่ ${F(`${p}.loanDate`, c.loanDate, '-')}<span class="fr">ส่วนที่ ${T('1')}</span>`)}
      ${ln(`ชื่อผู้ยืม ${F(`${p}.loanName`, c.loanName, '-')} จำนวนเงิน ${F(`${p}.loanAmount`, c.loanAmount, '-')} บาท<span class="fr">แบบ ${T('8708')}</span>`)}
      ${ln('<b>ใบเบิกค่าใช้จ่ายในการเดินทางไปราชการ</b>', 'c big gap')}
      ${ln(`ที่ทำการ ${F('fromPlace', d.fromPlace, 'ชื่อโรงเรียน')}`, '', `margin-left:${cm(4536)}`)}
      ${ln(DT3(`${p}.date`, c.date), '', `margin-left:${cm(4536)}`)}
      ${ln('เรื่อง <span class="tb"></span>ขออนุมัติเบิกค่าใช้จ่ายในการเดินทางไปราชการ', 'gap')}
      ${ln(`เรียน <span class="tb"></span>${F('to', d.to, 'ผู้รับ', 'nodl')}`)}
      ${ln(`ตามคำสั่ง/บันทึก ${F(`${p}.orderText`, c.orderText, 'ชื่อบันทึก/คำสั่ง')} ลงวันที่ ${DT(`${p}.orderDate`, c.orderDate, shortDate)} ได้อนุมัติให้`, 'ind25 gap')}
      ${ln(`ข้าพเจ้า ${NAME(`${p}.requester.name`, c.requester?.name, `${p}.requester.position`, 'ชื่อผู้ขอเบิก')} ตำแหน่ง ${F(`${p}.requester.position`, c.requester?.position, 'ตำแหน่ง')} โรงเรียน ${VD(schoolShort)}`)}
      ${ln(`สังกัด ${F('affiliation', d.affiliation, 'สังกัด')}`)}
      ${ln(`พร้อมด้วย ${VD(comp.length ? comp.join(' ') : '-')} ${TOOL(dlg, 'แก้รายชื่อครู/นักเรียน')}`)}
      ${ln(`เดินทางไปปฏิบัติราชการ ${F(`${p}.mission`, c.mission, 'ไปปฏิบัติราชการเรื่อง')}`)}
      ${ln('โดยออกเดินทางจาก')}
      ${ln(`${RB(c.departFrom === 'home', `${p}.departFrom`, 'home', true)} บ้านพัก <span class="sp2"></span>${RB(c.departFrom !== 'home', `${p}.departFrom`, 'school')} โรงเรียน <span class="sp2"></span>ตั้งแต่วันที่ ${DT(lk ? `${src}.date` : `${p}.departDate`, c.departDate)} เวลา ${F(`${p}.departTime`, c.departTime, '07.30', 'num')} น.`)}
      ${ln(`และกลับถึง ${RB(c.returnTo === 'home', `${p}.returnTo`, 'home', true)} บ้านพัก <span class="sp2"></span>${RB(c.returnTo !== 'home', `${p}.returnTo`, 'school')} โรงเรียน <span class="sp2"></span>วันที่ ${DT(`${p}.returnDate`, c.returnDate)} เวลา ${F(`${p}.returnTime`, c.returnTime, '16.30', 'num')} น.`)}
      ${ln(`รวมเวลาไปราชการครั้งนี้ ${VD(dur ? (dur.days ? String(dur.days) : '-') : '')} วัน ${VD(dur ? String(dur.hours) : '')} ชั่วโมง`)}
      ${ln(`ข้าพเจ้าขอเบิกค่าใช้จ่ายในการเดินทางไปราชการสำหรับ ${RB(c.forWhom !== 'group', `${p}.forWhom`, 'self', true)} ข้าพเจ้า <span class="sp2"></span>${RB(c.forWhom === 'group', `${p}.forWhom`, 'group')} คณะเดินทาง ดังนี้`, 'ind25')}
      ${ln(`ค่าเบี้ยเลี้ยงเดินทางประเภท ${VD(k.mealType || '-')} จำนวน ${F(mealPath, c.mealDays, '-', 'num')} วัน รวม ${VD(dash(k.meals))} บาท`)}${ADV(ci, 'meal')}
      ${ln(`ค่าเช่าที่พักประเภท ${F(`${p}.lodgingType`, c.lodgingType, '-')} จำนวน ${F(`${p}.lodgingDays`, c.lodgingDays, '-', 'num')} วัน รวม ${F(`${p}.lodgingAmount`, c.lodgingAmount, '-', 'num')} บาท`)}${ADV(ci, 'lodging')}
      ${ln(`ค่าพาหนะ จาก ${VD(school)} ถึง ${F(`${p}.toPlace`, c.toPlace, 'สถานที่')}`)}
      ${ln(`ระยะทางไป-กลับ ${(c.vehicles || []).length === 1 ? F(`${src}.vehicles.0.km`, c.vehicles[0].km, '0', 'num') : VD(k.cars.length && k.sameKm ? fmtNum(k.cars[0].km) : '-')} กิโลเมตร จำนวน ${VD(String(k.cars.length || '-'))} คัน คันละ ${VD(dash(k.perCar))} บาท รวม ${VD(dash(k.vehicle))} บาท ${TOOL(dlg, 'แก้รถที่ใช้')}`)}${ADV(ci, 'fuel')}
      ${ln(`ค่าใช้จ่ายอื่น ${F(`${p}.otherText`, c.otherText, '-')} รวม ${F(`${p}.otherAmount`, c.otherAmount, '-', 'num')} บาท`)}
      ${ln(`รวมทั้งสิ้น ${VD(fmtNum(k.total))} บาท`, '', `margin-left:${cm(6100)}`)}
      ${ln(`จำนวนเงิน (ตัวอักษร) ${VD(`(${bahtText(k.total)})`)}`)}
      ${ln(`ข้าพเจ้าขอรับรองว่ารายการที่กล่าวมาข้างต้นเป็นความจริง และหลักฐานการจ่ายที่ส่งมาด้วย จำนวน ${F(`${p}.docs`, c.docs, '0', 'num')} ฉบับ รวมทั้งจำนวนเงินที่ขอเบิกถูกต้องตามกฎหมายทุกประการ`, 'ind25 just gap')}
      <div class="ln"></div>
      <div class="cl-sign" style="margin-left:${cm(3402)}">${ln('ลงชื่อ<span class="lead"></span>ผู้ขอรับเงิน', 'sg')}
        ${ln(`(${V(nm(c.requester?.name))})`, 'c')}${ln(`ตำแหน่ง ${VD(nm(c.requester?.position))}`, 'c')}</div>`);

    // ---- แบบ ๘๗๐๘ หน้า ๒
    const notes = claimNotes(d, c);
    const nLines = Math.max(3, notes.length);
    const noteHtml = [...Array(nLines)].map((_, i) => ln(FA(c.notesAuto, `${p}.notes.${i}`, notes[i] || '', i < notes.length || !c.notesAuto ? 'หมายเหตุ' : '', 'nodl'), 'dots') + dots()).join('');
    const sg = (path, s, tail = '') => `${ln(`ลงชื่อ<span class="lead"></span>${tail}`, 'sg')}
      ${ln(`(${NAME(`${path}.name`, s?.name, `${path}.position`)})`, 'c')}${ln(`ตำแหน่ง ${F(`${path}.position`, s?.position, 'ตำแหน่ง')}`, 'c')}`;
    page(`แบบ ๘๗๐๘ ส่วนที่ ๑ หน้า ๒ (${dd})`, `
      <table class="cl-tbl"><colgroup><col style="width:${cm(4252)}"><col></colgroup><tr>
        <td>${ln('ได้ตรวจสอบหลักฐานการเบิกจ่ายเงินที่แนบ', '', `text-indent:${cm(284)}`)}${ln('ถูกต้องแล้ว เห็นควรอนุมัติให้เบิกจ่าย')}<div class="ln"></div>
          <div style="margin-left:${cm(567)}">${sg('signers.finance', S.finance)}</div><div class="ln"></div>${ln('วันที่<span class="lead"></span>', 'sg')}</td>
        <td>${ln('อนุมัติให้เบิกจ่าย')}<div class="ln"></div><div class="ln"></div>
          <div style="margin-left:${cm(567)}">${sg('signers.director', S.director)}</div><div class="ln"></div>${ln('วันที่<span class="lead"></span>', 'sg')}</td></tr></table>
      ${ln(`ได้รับเงินค่าใช้จ่ายในการเดินทางไปราชการ จำนวน ${VD(fmtNum(k.total))} บาท`, 'gap2', `margin-left:${cm(1417)}`)}
      ${ln(`( ${VD(bahtText(k.total))} ) ไว้เป็นการถูกต้องแล้ว`)}
      <table class="cl-tbl nob"><tr>
        <td><div class="ln"></div>${ln('ลงชื่อ<span class="lead"></span>ผู้รับเงิน', 'sg', `margin-left:${cm(284)}`)}${ln(`(${V(nm(c.requester?.name))})`, 'c')}${ln(`ตำแหน่ง ${VD(nm(c.requester?.position))}`, 'c')}${ln('วันที่<span class="lead"></span>', 'sg')}</td>
        <td><div class="ln"></div>${ln('ลงชื่อ<span class="lead"></span>ผู้จ่ายเงิน', 'sg', `margin-left:${cm(284)}`)}${ln(`(${V(nm(S.finance?.name))})`, 'c')}${ln(`ตำแหน่ง ${VD(nm(S.finance?.position))}`, 'c')}${ln('วันที่<span class="lead"></span>', 'sg')}</td></tr></table>
      ${ln(`จากเงินยืมตามสัญญาเลขที่ ${VD(cleanText(c.loanNo))} วันที่ ${VD(cleanText(c.loanDate))}`, 'bline')}
      ${ln('<b><u>หมายเหตุ</u></b>', 'gap')}
      <div class="cp-bar" contenteditable="false">${c.notesAuto
    ? `<span>ระบบเขียนหมายเหตุให้ · พิมพ์แก้ได้เลย (แก้แล้วระบบจะเลิกเขียนให้)</span>`
    : `<span>พิมพ์หมายเหตุเอง</span>${TOOL(`notesauto:${ci}`, 'ให้ระบบเขียนให้อีกครั้ง')}`}${TOOL(`addnote:${ci}`, '+ บรรทัดหมายเหตุ')}</div>
      ${noteHtml}
      ${ln(`<b><u>คำชี้แจง</u></b> <span class="tb"></span>${esc(T('1. กรณีเดินทางไปเป็นหมู่คณะและจัดทำใบเบิกค่าใช้จ่ายรวมฉบับเดียวกัน หากระยะเวลาในการเริ่มต้นและสิ้นสุดการเดินทางของแต่ละบุคคลแตกต่างกัน ให้แสดงรายละเอียดของวันเวลาที่แตกต่างกันของบุคคลนั้นในช่องหมายเหตุ'))}`, 'just gap')}
      ${ln(esc(T('2. ในกรณียื่นขอเบิกค่าใช้จ่ายรายบุคคล ให้ผู้ขอรับเงินเป็นผู้ลงลายมือชื่อผู้รับเงินและวัน เดือน ปี ที่รับเงิน กรณีที่มีการยืมเงินให้ระบุวันที่ที่ได้รับเงินยืม เลขที่สัญญายืมและวันที่อนุมัติเงินยืมด้วย')), 'ind25 just')}
      ${ln(esc(T('3. กรณีที่ยื่นขอเบิกค่าใช้จ่ายรวมเป็นหมู่คณะ ผู้ขอรับเงินมิต้องลงลายมือชื่อในช่องผู้รับเงิน ทั้งนี้ ให้ผู้มีสิทธิแต่ละคน ลงลายมือชื่อผู้รับเงินในหลักฐานการจ่ายเงิน (ส่วนที่ 2)')), 'ind25 just')}`);

    // ---- บก ๑๑๑ (รถ ๑ คัน = ๑ ใบ)
    k.cars.forEach((car, vi) => {
      const vp = `${p}.vehicles.${car.idx}`; const v = (c.vehicles || [])[car.idx] || {};
      const where = [cleanText(d.district) ? `อำเภอ${cleanText(d.district)}` : '', cleanText(d.province) ? `จังหวัด${cleanText(d.province)}` : ''].filter(Boolean).join(' ');
      const venueF = F(lk ? `${src}.venue` : `${p}.toPlaceFull`, c.toPlaceFull, 'สถานที่ไป (ชื่อเต็ม)', 'nodl');
      const plate = `หมายเลขทะเบียน ${F(`${src}.vehicles.${car.idx}.plate`, v.plate, 'ทะเบียนรถ', 'nodl')} ${F(`${src}.vehicles.${car.idx}.province`, v.province, 'จังหวัด', 'nodl')}`;
      const legDet = (i) => `${ln(V(`${i + 1}. ค่าชดเชยน้ำมันรถยนต์ส่วนตัวในการเดินทางไปราชการ`), 'gap')}
        <div style="margin-left:${cm(284)}">${ln(plate)}
        ${i === 0 ? `${ln(V(`ออกจาก${school}`))}${where ? ln(V(where)) : ''}${ln(`ถึง${venueF}`)}`
    : `${ln(`ออกจาก${venueF}`)}${ln(V(`ถึง${school}`))}${where ? ln(V(where)) : ''}`}
        ${ln(`${V(`ระยะทาง ${fmtNum(car.legKm)} กิโลเมตร`)} กิโลเมตรละ ${F(perKmPath, c.perKm, '0', 'nodl num')} บาท เป็นเงิน`)}</div>`;
      const note = bkNote(d, c, car);
      const noteF = car.idx || v.note !== undefined ? F(`${vp}.note`, note, 'หมายเหตุ', 'nodl', v.note === undefined ? ' data-c' : '') : FA(c.bkNoteAuto, `${p}.bkNote`, note, 'หมายเหตุ', 'nodl');
      const BK = [1417, 5273, 907, 283, 1191];
      page(bkLabel(k, vi, dd), `${ln('<b>แบบ บก ๑๑๑</b>', 'rt')}
        ${ln('<b>ใบรับรองแทนใบเสร็จรับเงิน</b>', 'c big')}
        ${ln(DT3(`${p}.date`, c.date), '', `margin-left:${cm(4536)}`)}
        ${ln(`ส่วนราชการ  ${V(school)}`, 'c gap2')}
        <table class="cl-tbl bk"><colgroup>${BK.map((w) => `<col style="width:${cm(w)}">`).join('')}</colgroup>
          <tr><th>วัน เดือน ปี</th><th>รายละเอียดรายจ่าย</th><th colspan="2">จำนวนเงิน</th><th>หมายเหตุ</th></tr>
          <tr class="nobd"><td>${ln('เที่ยวไป', 'gap')}${ln(V(shortDate(c.departDate)))}</td><td>${legDet(0)}</td><td class="c bot">${V(fmtNum(car.leg))}</td><td></td><td></td></tr>
          <tr class="nobd"><td>${ln('เที่ยวกลับ', 'gap')}${ln(V(shortDate(c.returnDate)))}</td><td>${legDet(1)}</td><td class="c bot">${V(fmtNum(car.legBack))}</td><td></td>
            <td class="c">${ln(noteF, 'gap')}</td></tr>
          <tr class="nobd" style="height:${cm(1400)}"><td></td><td></td><td></td><td></td><td></td></tr>
          <tr><td class="c"><b>รวมเงินทั้งสิ้น</b></td><td>${V(`(ตัวอักษร)${bahtText(car.amount)}`)}</td><td class="c">${V(fmtNum(car.amount))}</td><td></td><td></td></tr></table>
        ${ln(`ข้าพเจ้า ${VD(car.user.name)} ตำแหน่ง ${VD(car.user.position)} ${V(school)}`, 'ind25 gap3')}
        ${ln('ขอรับรองว่ารายจ่ายข้างต้นนี้ ไม่อาจเรียกใบเสร็จรับเงินจากผู้รับได้')}
        ${ln('และข้าพเจ้าได้จ่ายไปในงานของราชการโดยแท้')}
        <div class="ln"></div><div class="ln"></div>
        <div class="cl-sign" style="margin-left:${cm(3402)}">${ln('ลงชื่อ<span class="lead"></span>ผู้ขอรับเงิน', 'sg')}
          ${ln(`(${V(car.user.name)})`, 'c')}${ln(V(`วันที่ ${fullDate(c.date)}`), 'c')}</div>`);
    });

    // ---- หลักฐานการจ่ายเงิน (แนวนอน)
    const EV = [850, 2721, 1418, 1150, 1150, 1150, 1247, 907, 1247, 1191, 972];
    const ev = (students) => {
      const rows = students ? k.sRows : k.tRows;
      const pd = dmy(c.date) || {};
      const v = (n) => (n ? fmtNum(n) : '-');
      const n = Math.max(rows.length, 7);
      const sum = (key) => rows.reduce((a, x) => a + x[key], 0);
      const tot = sum('total');
      const body = [...Array(n)].map((_, i) => {
        const r = rows[i];
        return r ? `<tr class="h42"><td class="c">${V(String(i + 1))}</td><td>${V(r.name)}</td><td class="c">${V(r.position)}</td>${['meal', 'lodging', 'vehicle', 'other', 'total'].map((key) => `<td class="c">${V(v(r[key]))}</td>`).join('')}<td></td><td></td><td></td></tr>`
          : `<tr class="h42">${EV.map(() => '<td></td>').join('')}</tr>`;
      }).join('');
      page(`หลักฐานการจ่ายเงิน ${students ? 'นักเรียน' : 'ครู'} (${dd})`, `
        <div class="ln ev-h"><span></span><b>${esc(`หลักฐานการจ่ายเงินค่าใช้จ่ายในการเดินทางไปราชการ${students ? ' (สำหรับนักเรียน)' : ''}`)}</b><span>แบบ ${T('8708')} ส่วนที่ ${T('2')}</span></div>
        ${ln(`<b>ชื่อส่วนราชการ</b> ${F('fromPlace', d.fromPlace, 'ชื่อโรงเรียน')} <b>อำเภอ</b> ${F('district', d.district, 'อำเภอ')} <b>จังหวัด</b> ${F('province', d.province, 'จังหวัด')}`, 'c')}
        ${ln(`<b>ประกอบใบเบิกค่าใช้จ่ายในการเดินทางของ</b> ${VD(`${nm(c.requester?.name)}${students ? ' และนักเรียน' : ''}`)} <b>ลงวันที่</b> ${VD(String(pd.d || ''))} <b>เดือน</b> ${VD(pd.m ? MONTHS[pd.m - 1] : '')} <b>พ.ศ.</b> ${VD(String(pd.y || ''))}`, 'c')}
        <table class="cl-tbl ev"><colgroup>${EV.map((w) => `<col style="width:${cm(w)}">`).join('')}</colgroup>
          <tr><th rowspan="2">ลำดับที่</th><th rowspan="2">${students ? 'ชื่อ' : 'ชื่อ – สกุล'}</th><th rowspan="2">ตำแหน่ง</th><th colspan="4">ค่าใช้จ่าย</th><th rowspan="2">รวม</th><th rowspan="2">ลายมือชื่อ<br>ผู้รับเงิน</th><th rowspan="2">วันเดือนปี<br>ที่รับเงิน</th><th rowspan="2">หมายเหตุ</th></tr>
          <tr><th>ค่าเบี้ยเลี้ยง</th><th>ค่าเช่าที่พัก</th><th>ค่าพาหนะ</th><th>ค่าใช้จ่ายอื่น</th></tr>
          ${body}
          <tr><td colspan="3" class="c"><b>รวมเงิน</b></td>${['meal', 'lodging', 'vehicle', 'other', 'total'].map((key) => `<td class="c"><b>${V(v(sum(key)))}</b></td>`).join('')}<td></td><td></td><td></td></tr></table>
        <div class="cp-row" contenteditable="false">${TOOL(dlg, lk ? 'แก้รายชื่อ' : 'แก้รายชื่อและอัตราเบี้ยเลี้ยง')}</div>
        ${ln(`จำนวนเงินรวมทั้งสิ้น (ตัวอักษร) ${VD(`(${bahtText(tot)})`)} ตามสัญญายืมเงินเลขที่ ${VD(cleanText(c.loanNo))} วันที่ ${VD(cleanText(c.loanDate))}`)}
        <div class="cl-sign" style="margin-left:${cm(8500)}">${ln('ลงชื่อ<span class="lead"></span>ผู้จ่ายเงิน', 'sg')}
          ${ln(`(${V(nm(S.finance?.name))})`, 'c')}${ln(`ตำแหน่ง ${VD(nm(S.finance?.position))}`, 'c')}${ln('วันที่<span class="lead"></span>', 'sg')}</div>
        ${ln(`<b>ชี้แจง</b> <span class="tb"></span>${esc(T('1. ค่าเบี้ยเลี้ยงและค่าเช่าที่พักให้ระบุอัตราวันละและจำนวนวันที่ขอเบิกของแต่ละบุคคลในช่องหมายเหตุ'))}`, 'gap')}
        ${ln(esc(T('2. ให้ผู้มีสิทธิแต่ละคนเป็นผู้ลงลายมือชื่อผู้รับเงินและวันเดือนปีที่ได้รับเงิน กรณีเป็นการรับจากเงินยืม ให้ระบุวันที่ที่ได้รับเงินจากเงินยืม')), '', `margin-left:${cm(851)}`)}
        ${ln(esc(T('3. ผู้จ่ายเงิน หมายถึง ผู้ที่ขอยืมเงินจากทางราชการ และจ่ายเงินยืมนั้นให้แก่ผู้เดินทางแต่ละคน เป็นผู้ลงลายมือชื่อผู้จ่ายเงิน')), '', `margin-left:${cm(851)}`)}`, { land: true });
    };
    ev(false);
    if (k.sRows.length) ev(true);
  });

  // ---------- ยังไม่มีหน้า / ยังไม่มีชุดเบิก ----------
  const notes = [];
  if (A && !(d.trips || []).length) notes.push(`<div class="cl-empty" contenteditable="false"><b>ยังไม่มีการเดินทาง</b><p>เพิ่มการเดินทาง (วันที่ สถานที่ ระยะทาง ครู นักเรียน) แล้วระบบจะคำนวณประมาณการและสร้างหน้าแผนที่ให้</p>${TOOL('dlg:trips', '+ เพิ่มการเดินทาง')}</div>`);
  if (B && !(d.claims || []).length) notes.push(`<div class="cl-empty" contenteditable="false"><b>ยังไม่มีชุดเบิกค่าเดินทาง</b><p>${(d.trips || []).length ? 'สร้างชุดเบิก (แบบ ๘๗๐๘ · บก ๑๑๑ · หลักฐานการจ่ายเงิน) จากการเดินทางที่เพิ่มไว้' : 'เพิ่มการเดินทางก่อน แล้วจึงสร้างชุดเบิก'}</p>${TOOL((d.trips || []).length ? 'dlg:claims' : 'dlg:trips', (d.trips || []).length ? '+ สร้างชุดเบิก' : '+ เพิ่มการเดินทาง')}</div>`);
  return `<div class="cl-stack" id="paper">${pages.join('')}${notes.join('')}<datalist id="ppl">${people.map((x) => `<option value="${esc(x.name)}">`).join('')}</datalist></div>`;
}

// ช่องที่ระบบเขียนให้: ผู้ใช้เริ่มพิมพ์แก้ → เก็บข้อความที่ระบบเขียนไว้เป็นของผู้ใช้ แล้วเลิกเขียนอัตโนมัติ (คืน true ถ้าเปลี่ยน)
export function takeOverAuto(doc, path) {
  if (doc.memoAuto && /^(subject|paras\.\d+)$/.test(path)) {
    const a = memoAuto(doc); doc.subject = a.subject; doc.paras = [...a.paras]; doc.memoAuto = false; return 'memo';
  }
  let m = /^claims\.(\d+)\.notes\.\d+$/.exec(path);
  if (m) { const c = doc.claims[+m[1]]; if (c?.notesAuto) { c.notes = claimNotes(doc, { ...c, notesAuto: true }); c.notesAuto = false; return 'notes'; } }
  m = /^claims\.(\d+)\.bkNote$/.exec(path);
  if (m) { const c = doc.claims[+m[1]]; if (c?.bkNoteAuto) { c.bkNote = bkNote(doc, { ...c, bkNoteAuto: true }); c.bkNoteAuto = false; return 'bk'; } }
  return '';
}
