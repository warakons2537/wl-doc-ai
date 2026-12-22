// สร้างไฟล์ Word จากแม่แบบจริง (templates/memo.docx, templates/order.docx)
// แม่แบบเก็บขอบกระดาษ สไตล์ ตราครุฑ และเลขหน้าไว้ครบ โค้ดนี้แค่ใส่เนื้อหาแทนย่อหน้า {{BODY}}
// ทุกย่อหน้าอ้างสไตล์ของแม่แบบ จึงแก้ต่อใน Word ได้เหมือนเอกสารที่พิมพ์เอง
// ใช้ได้ทั้งเบราว์เซอร์และ Node: buildDocx(doc, { JSZip, template, output })
import { cleanText, toThaiDigits, toArabicDigits, memoDate, orderDate, beYear, MONTHS } from './thai.js';
import { protectText, setNoBreak } from './nobreak.js?v=5';

export const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

// เว้นวรรคแบบไม่ตัดบรรทัด: กัน "น." "บาท" หลุดจากตัวเลข และกัน "พ.ศ." หลุดจากปี
const NBSP = String.fromCharCode(160);
// ช่วงตัวเลข "๑ - ๓" เขียนเป็น "๑-๓" ด้วยขีดไม่ตัดบรรทัดของ Word (มีช่องว่างแล้วบางโปรแกรมยังตัดบรรทัด) ใช้อักขระชั่วคราว NBH แล้วแปลงตอนสร้าง XML
const NBH = String.fromCharCode(0xE000);
const LABEL_NUM = /(ปีการศึกษา|ปีงบประมาณ|ชั้นปีที่|ปีที่|เขต|มาตรา|ข้อ|ครั้งที่|ฉบับที่|ภาคเรียนที่|ชั้น ป\.|ชั้น ม\.) ([0-9๐-๙])/g;
const glue = (s) => s
  .replace(LABEL_NUM, `$1${NBSP}$2`)
  .replace(/([0-9๐-๙]) (น\.|บาท)/g, `$1${NBSP}$2`)
  .replace(/(พ\.ศ\.|ค\.ศ\.) ([0-9๐-๙])/g, `$1${NBSP}$2`)
  .replace(new RegExp(`([0-9๐-๙]{1,2}) (${MONTHS.join('|')})`, 'g'), `$1${NBSP}$2`)
  .replace(new RegExp(`(${MONTHS.join('|')}) ([0-9๐-๙]{4})`, 'g'), `$1${NBSP}$2`)
  .replace(/([0-9๐-๙]) ?[-–] ?(?=[0-9๐-๙])/g, `$1${NBH}`);

// ลิงก์ อีเมล และรหัสที่มีอักษรอังกฤษติดตัวเลข (A4, COVID-19): คงเลขอารบิก ไม่แปลงเป็นเลขไทย
const LATIN = /((?:https?:\/\/|www\.)[^\s\u0E00-\u0E7F*|]+|[\w.+-]+@[\w-]+(?:\.[\w-]+)+|[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}(?:\/[^\s\u0E00-\u0E7F*|]*)?|(?<![A-Za-z0-9])(?:[A-Za-z]+-?[0-9]|[0-9]+[A-Za-z])[A-Za-z0-9-]*)/;
const mapText = (s, fn) => String(s ?? '').split(LATIN).map((x, i) => (i % 2 ? x : fn(x))).join('');
export const thaiText = (s) => mapText(s, toThaiDigits);

export function makeText(thai) {
  // fix(): ทำความสะอาดข้อความผู้ใช้ · raw(): ข้อความที่ระบบสร้าง (คงช่องว่างไว้)
  const fix = (s) => mapText(cleanText(s), (x) => { const g = glue(x); return thai ? toThaiDigits(g) : toArabicDigits(g); });
  const raw = (s) => (thai ? toThaiDigits(String(s)) : toArabicDigits(String(s)));
  return { fix, raw };
}

export const t = (s) => protectText(String(s)).split(NBH).map((x) => (x === '' ? '' : `<w:t xml:space="preserve">${esc(x)}</w:t>`)).join('<w:noBreakHyphen/>');
// TH SarabunIT๙ วาดเลข 0-9 เป็นรูปเลขไทย ช่วงลิงก์/รหัสที่มีตัวเลขจึงใช้ TH SarabunPSK (หน้าตาเดียวกัน แต่เลขเป็นอารบิก)
const PSK = '<w:rFonts w:ascii="TH SarabunPSK" w:eastAsia="TH SarabunPSK" w:hAnsi="TH SarabunPSK" w:cs="TH SarabunPSK"/>';
const run1 = (s, rpr) => (s === '' ? '' : `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}${t(s)}</w:r>`);
// แยกข้อความเป็น [ข้อความ, เป็นช่วงลิงก์/รหัสที่มีเลขหรือไม่]
export const latinPieces = (s) => String(s).split(LATIN).map((x, i) => [x, i % 2 === 1 && /[0-9]/.test(x)]).filter(([x]) => x !== '');
const run = (s, rpr = '') => latinPieces(s).map(([x, latin]) => run1(x, latin ? PSK + rpr : rpr)).join('');
const label = (s) => run(s, '<w:rStyle w:val="HeadLabel"/>');
const dotted = (s) => run(s, '<w:u w:val="dotted"/>');
const dottedTab = '<w:r><w:rPr><w:u w:val="dotted"/></w:rPr><w:tab/></w:r>';
const para = (style, inner = '', extra = '') => `<w:p><w:pPr><w:pStyle w:val="${style}"/>${extra}</w:pPr>${inner}</w:p>`;
// ---------- ข้อความจัดรูปแบบในย่อหน้า (ริบบอน หน้าแรก/แทรก) ----------
// **ตัวหนา**  __ขีดเส้นใต้__ (ไม่ชนกับเส้น ______ ที่เว้นไว้เขียน) · ย่อหน้า [[ขึ้นหน้าใหม่]] · ย่อหน้าที่ขึ้นต้นด้วย | = ตาราง
export const PAGE_BREAK = '[[ขึ้นหน้าใหม่]]';
const FMT = /(?<!\*)\*\*(?!\*)([^*\n]+?)\*\*(?!\*)|(?<!_)__(?!_)([^_\n]+?)__(?!_)/g;
export function richRuns(s) {
  let out = ''; let at = 0;
  for (const m of s.matchAll(FMT)) {
    out += run(s.slice(at, m.index));
    const bu = m[1] !== undefined && /^__([^_\n]+)__$/.exec(m[1]);   // **__ข้อความ__** = ตัวหนา+ขีดเส้นใต้
    out += bu ? run(bu[1], '<w:b/><w:bCs/><w:u w:val="single"/>') : m[1] !== undefined ? run(m[1], '<w:b/><w:bCs/>') : run(m[2], '<w:u w:val="single"/>');
    at = m.index + m[0].length;
  }
  return out + run(s.slice(at));
}
export const isTable = (p) => /^\s*\|/.test(p);
// บรรทัดที่ไม่ได้ขึ้นต้นด้วย | ยังนับเป็นแถว (ไม่ให้ข้อความหายจากไฟล์)
function tableRows(p) {
  return p.split('\n').map((l) => l.trim()).filter(Boolean)
    .map((l) => l.replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => c.trim()));
}
// คอลัมน์ตัวเลข (จำนวน ราคา) จัดชิดขวา · ยกเว้นลำดับ รหัส ปี และเลขที่ขึ้นต้นด้วย 0 (เบอร์โทร)
const NUM_CELL = /^(?:[1-9][0-9,]*|0)(?:\.[0-9]+)?(?: ?บาท)?$/;
const NOT_AMOUNT = /^(?:ที่|ลำดับ|ข้อ|ปี|พ\.ศ\.|วันที่|ชั้น|ห้อง)|เลข|รหัส|โทร/;
export function numCols(rows) {
  const n = Math.max(0, ...rows.map((r) => r.length));
  const val = (r, k) => toArabicDigits(r[k] ?? '').replace(/\*\*|__/g, '').replace(/\u00A0/g, ' ').trim();
  return [...Array(n)].map((_, k) => {
    const body = rows.slice(1).map((r) => val(r, k)).filter((v) => v && v !== '-');
    return body.length > 0 && !NOT_AMOUNT.test(val(rows[0], k)) && body.every((v) => NUM_CELL.test(v));
  });
}
// ตารางเส้นทึบ กว้างเต็มพื้นที่พิมพ์ แบ่งคอลัมน์ตามความยาวข้อความ
function gridTable(p, textWidth, extra = '') {
  const rows = tableRows(p); if (!rows.length) return '';
  const n = Math.max(...rows.map((r) => r.length));
  rows.forEach((r) => { while (r.length < n) r.push(''); });
  const need = [...Array(n)].map((_, k) => Math.max(600, Math.min(4000, Math.max(...rows.map((r) => textW(r[k].replace(/\*\*|__/g, '')))) + 260)));
  const sum = need.reduce((a, b) => a + b, 0);
  const cols = need.map((w) => Math.floor((w / sum) * textWidth));
  cols[n - 1] += textWidth - cols.reduce((a, b) => a + b, 0);
  const right = numCols(rows);
  const B = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((k) => `<w:${k} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('');
  const trs = rows.map((r) => `<w:tr><w:trPr><w:cantSplit/></w:trPr>${r.map((v, k) => `<w:tc><w:tcPr><w:tcW w:w="${cols[k]}" w:type="dxa"/></w:tcPr>${para('TableText', richRuns(v), right[k] ? '<w:jc w:val="right"/>' : '')}</w:tc>`).join('')}</w:tr>`);
  return `<w:tbl><w:tblPr><w:tblW w:w="${textWidth}" w:type="dxa"/><w:tblBorders>${B}</w:tblBorders><w:tblLayout w:type="fixed"/>`
    + `<w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr>`
    + `<w:tblGrid>${cols.map((c) => `<w:gridCol w:w="${c}"/>`).join('')}</w:tblGrid>${trs.join('')}</w:tbl>${para('TableText', '', extra)}`;
}
// ย่อหน้าเนื้อหา 1 ย่อหน้า: ข้อความจัดรูปแบบ / ขึ้นหน้าใหม่ / ตาราง
function bodyPara(style, p, extra, textWidth) {
  if (p === PAGE_BREAK) return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  if (isTable(p)) return gridTable(p, textWidth, extra);
  return para(style, richRuns(p), extra);
}

// ย่อหน้าที่อยู่ก่อนตาราง: เว้นใต้ย่อหน้า 6 พอยต์ ไม่ให้เส้นตารางชิดข้อความ
const gapIfTable = (next) => (next !== undefined && isTable(next) ? '<w:spacing w:after="120"/>' : '');

// ---------- ระยะขอบกระดาษ (ซม.) ค่าเริ่มต้นตามแม่แบบ: บน 1.5 ล่าง 2 ซ้าย 3 ขวา 2 ----------
export const MARGIN_DEFAULT = { top: 1.5, bottom: 2, left: 3, right: 2 };
export const MARGIN_LR_MAX = 8;            // ซ้าย+ขวา ไม่เกิน 8 ซม. (พื้นที่พิมพ์ยังพอสำหรับตารางรายชื่อ)
const TW = 566.93;                        // twip ต่อ 1 ซม.
export function marginsOf(doc) {
  const m = { ...MARGIN_DEFAULT };
  for (const k of Object.keys(m)) { const v = Number(doc?.margins?.[k]); if (Number.isFinite(v) && v >= 0.5 && v <= 6) m[k] = v; }
  if (m.left + m.right > MARGIN_LR_MAX) { m.left = MARGIN_DEFAULT.left; m.right = MARGIN_DEFAULT.right; }   // กว้างเกินจนตารางรายชื่อพัง: ใช้ค่าเดิม
  return m;
}
const textWidthOf = (doc) => { const m = marginsOf(doc); return Math.round(11906 - (m.left + m.right) * TW); };

const lines = (v) => (Array.isArray(v) ? v : String(v ?? '').split('\n')).map((x) => String(x ?? '')).filter((x) => cleanText(x));

export function signBlock(signer, X) {
  const name = X.fix(signer?.name || '');
  const pos = lines(signer?.position).map(X.fix);
  return [
    para('SignGap'), para('SignGap'), para('SignGap'),
    para('SignName', run(name ? `(${name})` : '(                                        )'), pos.length ? '' : '<w:keepNext w:val="0"/>'),
    ...pos.map((p, i) => para('SignPos', run(p), i === pos.length - 1 ? '<w:keepNext w:val="0"/>' : '')),
  ].join('');
}

function bodyParas(list, X, style = 'Body', keepLast = false, tw = TEXT_W) {
  const ps = lines(list).map(X.fix);
  return ps.map((p, i) => bodyPara(style, p, (keepLast && i === ps.length - 1 ? '<w:keepNext/>' : '') + gapIfTable(ps[i + 1]), tw)).join('');
}

// ---------- บันทึกข้อความ ----------
// ชื่อส่วนราชการยาวเกินบรรทัด: บรรทัดที่สองเริ่มตรงกับข้อความบรรทัดแรก (2.6 ซม. พ้นคำว่า "ส่วนราชการ")
const DEPT_IND = '<w:ind w:left="1474" w:hanging="1474"/>';
export const SALUTES = ['เรียน', 'เสนอ', 'กราบเรียน'];
export function memoXml(d, X, tw = TEXT_W) {
  const date = X.raw(memoDate(d.date, d.dateMode));
  const ps = [...lines(d.paras), ...lines(d.closing)].map(X.fix);
  const out = [
    para('MemoHead', label('ส่วนราชการ') + dottedTab + dotted(X.fix(d.dept)) + dottedTab, DEPT_IND),
    para('MemoHeadNoDate', label('ที่') + dotted(`  ${X.fix(d.no)}`) + dottedTab + label('วันที่') + dotted(`  ${date}`) + dottedTab),
    para('MemoSubject', label('เรื่อง') + dottedTab + dotted(X.fix(d.subject)) + dottedTab),
    para('Salutation', run(`${SALUTES.includes(d.salute) ? d.salute : 'เรียน'} ${X.fix(d.to)}`), gapIfTable(ps[0])),
  ];
  // ย่อหน้าสุดท้ายของเนื้อหา + ย่อหน้าสรุป ให้อยู่หน้าเดียวกับผู้ลงนาม
  const keepFrom = Math.max(0, ps.length - lines(d.closing).length - 1);
  out.push(ps.map((p, i) => bodyPara('Body', p, (i >= keepFrom ? '<w:keepNext/>' : '') + gapIfTable(ps[i + 1]), tw)).join(''));
  out.push(signBlock(d.signer, X));
  return out.join('');
}

// ---------- คำสั่ง ----------
// ความกว้างตัวอักษร TH Sarabun ขนาด 16 (หน่วย twip) ใช้คำนวณความกว้างคอลัมน์ตารางรายชื่อ ไม่ให้ชื่อยาวตกบรรทัด
const WIDTHS = [[38, '\''], [46, 'i'], [47, '!I'], [49, '|'], [50, 'j'], [52, ',.:;'], [61, '()'], [63, '[]'], [64, 'l'], [65, '`เ'], [66, 'fๅ'], [67, '"{}'], [69, ' -r'], [76, 'tโ'], [77, 'ใ'], [78, 'ไ'], [84, 'J\\'], [86, '/'], [90, 's'], [91, '*?'], [94, 'ง'], [100, 'g'], [101, 'kาำ'], [102, 'x'], [103, 'zร'], [106, 'c'], [107, 'ธว'], [108, 'y'], [109, 'v'], [110, 'aฐ'], [112, 'EF'], [113, 'LS_'], [114, 'ะ'], [116, '$0123456789'], [117, 'Yจ'], [119, 'ฮ'], [120, 'Keย'], [121, 'BPRTขฉถฤแ'], [122, 'ฃชผฝลส'], [123, 'ซ'], [124, 'กอ'], [125, 'Vhnuดตฯ'], [126, 'คฅศ'], [127, 'o'], [128, 'Abdpqมๆ'], [129, '#'], [130, 'C'], [131, 'ฆ'], [132, '+<=>^฿'], [133, '~'], [134, 'Xน'], [135, '&'], [136, 'GZฎฏภฦ'], [137, 'บปห'], [138, 'Dท'], [140, 'ษ'], [141, 'HN'], [143, 'พฟ'], [144, '๏๐๑๒๓๔๕๖๗๘๙'], [145, 'ฬ'], [148, 'ฑ'], [149, 'U'], [156, 'OQ'], [162, 'w'], [166, 'ฌญ'], [167, '๚'], [170, 'ฒ'], [172, '@'], [174, 'ณ'], [175, 'M'], [187, '%'], [188, 'W'], [192, 'm'], [223, '๛']];const CHAR_W = new Map();
WIDTHS.forEach(([w, cs]) => { for (const c of cs) CHAR_W.set(c, w); });
const COMBINING = new RegExp(`[${String.fromCharCode(0x0E31)}${String.fromCharCode(0x0E34)}-${String.fromCharCode(0x0E3A)}${String.fromCharCode(0x0E47)}-${String.fromCharCode(0x0E4E)}]`);
export const textW = (s) => [...String(s)].reduce((a, c) => a + (COMBINING.test(c) ? 0 : (CHAR_W.get(c) ?? 130)), 0);

const TEXT_W = 9071;                      // กว้างพื้นที่พิมพ์ A4 ขอบซ้าย 3 ขวา 2 ซม.
const TBL_IND = 1417;                     // เริ่มตารางที่ 2.5 ซม. ตรงย่อหน้า
const PAD = 260;                          // ขอบขวาของเซลล์ 140 + เผื่อ

// คอลัมน์: เลขข้อ | ชื่อ | ตำแหน่ง | หน้าที่ — คำนวณครั้งเดียวต่อเอกสาร ให้ทุกคณะตรงกัน
function tableLayout(rows, TEXT_W) {
  if (!rows.length) return null;
  const need = [0, 1, 2, 3].map((k) => Math.ceil(Math.max(...rows.map((r) => textW(r[k])))) + PAD);
  need[0] = Math.max(need[0], 560);
  let ind = TBL_IND;
  const total = need.reduce((a, b) => a + b, 0);
  const cols = [...need];
  if (total <= TEXT_W - ind) {
    const extra = TEXT_W - ind - total;   // แบ่งที่เหลือให้ ชื่อ ตำแหน่ง หน้าที่ ตามสัดส่วน
    const base = need[1] + need[2] + need[3];
    let given = 0;
    [1, 2].forEach((k) => { const e = Math.floor((extra * need[k]) / base); cols[k] += e; given += e; });
    cols[3] += extra - given;
  } else {
    // เกินพื้นที่: ตารางยังเริ่มตรงย่อหน้า แล้วลดคอลัมน์ตำแหน่ง หน้าที่ และชื่อ ตามลำดับ (ไม่ต่ำกว่าค่าต่ำสุด)
    const MIN = [cols[0], 1800, 1500, 1700];
    let over = total - (TEXT_W - ind);
    for (const k of [2, 3, 1]) {          // ตำแหน่งก่อน แล้วหน้าที่ แล้วชื่อ (ชื่อคนไม่ควรขาดบรรทัด)
      const c = Math.min(over, Math.max(0, cols[k] - MIN[k]));
      cols[k] -= c; over -= c;
    }
    if (over > 0) { const c = Math.min(over, ind); ind -= c; over -= c; }   // ลดระยะเยื้องตารางก่อน
    if (over > 0) cols[2] -= over;        // กรณีสุดโต่ง: ตำแหน่งรับส่วนที่เหลือ
    for (let k = 0; k < 4; k++) cols[k] = Math.max(300, cols[k]);
  }
  return { cols, ind };
}

function cell(w, text) {
  return `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${para('TableText', run(text))}</w:tc>`;
}

function memberRows(members, gi, X) {
  return members.filter((m) => cleanText(m?.name)).map((m, i) => [X.raw(`${gi}.${i + 1}`), X.fix(m.name), X.fix(m.position), X.fix(m.role)]);
}

function memberTable(rows, L) {
  if (!rows.length) return '';
  const { cols, ind } = L;
  const trs = rows.map((r) => `<w:tr><w:trPr><w:cantSplit/></w:trPr>${r.map((v, k) => cell(cols[k], v)).join('')}</w:tr>`);
  return `<w:tbl><w:tblPr><w:tblStyle w:val="PlainTable"/><w:tblW w:w="${cols.reduce((a, b) => a + b, 0)}" w:type="dxa"/>`
    + `<w:tblInd w:w="${ind}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr>`
    + `<w:tblGrid>${cols.map((c) => `<w:gridCol w:w="${c}"/>`).join('')}</w:tblGrid>${trs.join('')}</w:tbl>`;
}

function orderXml(d, X, tw = TEXT_W) {
  const year = beYear(d.date);
  const no = cleanText(d.no) ? X.fix(d.no) : X.raw(`      /${year}`);
  const out = [
    para('OrderTitle', run(`คำสั่ง${X.fix(d.org)}`)),
    para('OrderTitle', run(`ที่ ${no}`)),
    para('OrderTitle', run(`เรื่อง ${X.fix(d.subject)}`)),
    para('OrderRule', run('-------------------------------------------------')),
    bodyParas(d.paras, X, 'Body', false, tw),
  ];
  const groups = (d.groups || []).map((g, i) => ({ g, rows: memberRows(g?.members || [], i + 1, X) }));
  const L = tableLayout(groups.flatMap((x) => x.rows), tw);
  groups.forEach(({ g, rows }, i) => {
    const n = i + 1;
    if (cleanText(g?.title)) out.push(para('ItemHead', run(X.raw(`${n}. `) + X.fix(g.title))));
    out.push(memberTable(rows, L));
    const du = lines(g?.duties).map(X.fix);
    du.forEach((x, j) => out.push(para('Duty', run(j === 0 && !/^มีหน้าที่/.test(x) ? `มีหน้าที่ ${x}` : x))));
  });
  // ย่อหน้าท้ายคำสั่งให้อยู่หน้าเดียวกับวันที่สั่งและผู้ลงนาม
  out.push(lines(d.closing).map(X.fix).map((p, i, a) => bodyPara('Body', p, `<w:keepNext/>${gapIfTable(a[i + 1])}`, tw)).join(''));
  out.push(para('SignDate', run(X.raw(`สั่ง ณ วันที่ ${orderDate(d.date, d.dateMode)}`))));
  out.push(signBlock(d.signer, X));
  return out.join('');
}

export function bodyXml(doc) {
  const X = makeText(doc.thaiDigits !== false);
  const tw = textWidthOf(doc);
  return doc.type === 'order' ? orderXml(doc, X, tw) : memoXml(doc, X, tw);
}

// ---------- หัวกระดาษ ท้ายกระดาษ ลายน้ำ (แทรก/เค้าโครง) ----------
const JC = { left: 'left', center: 'center', right: 'right' };
const hfPara = (o, X) => `<w:p><w:pPr><w:pStyle w:val="Normal"/><w:jc w:val="${JC[o.align] || 'right'}"/></w:pPr>${run(X.fix(o.text))}</w:p>`;
// ลายน้ำแบบเดียวกับที่ Word สร้าง (ข้อความเอียง สีเทาจาง กลางหน้า หลังข้อความ)
const WM_TYPE = '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottom" xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>';
const wmPara = (text, n) => `<w:p><w:pPr><w:pStyle w:val="Normal"/><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:pict>${WM_TYPE}`
  + `<v:shape id="PowerPlusWaterMarkObject${n}" o:spid="_x0000_s${2048 + n}" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:300pt;height:100pt;rotation:315;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="silver" stroked="f">`
  + `<v:fill opacity=".5"/><v:textpath style="font-family:&quot;TH SarabunIT๙&quot;;font-size:1pt" string="${esc(text)}"/><w10:wrap anchorx="margin" anchory="margin"/></v:shape></w:pict></w:r></w:p>`;
async function headerFooter(zip, doc) {
  const X = makeText(doc.thaiDigits !== false);
  const head = cleanText(doc.header?.text) ? { ...doc.header, text: cleanText(doc.header.text) } : null;
  const foot = cleanText(doc.footer?.text) ? { ...doc.footer, text: cleanText(doc.footer.text) } : null;
  const wm = cleanText(doc.watermark);
  if (head || wm) {
    let n = 0;
    for (const f of Object.keys(zip.files).filter((x) => /^word\/header\d+\.xml$/.test(x)).sort()) {
      const h = await zip.file(f).async('string');
      zip.file(f, h.replace('</w:hdr>', () => `${head ? hfPara(head, X) : ''}${wm ? wmPara(wm, ++n) : ''}</w:hdr>`));
    }
  }
  if (foot) {
    const ns = (await zip.file('word/header1.xml').async('string')).match(/<w:hdr ([^>]*)>/)[1];
    zip.file('word/footer1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr ${ns}>${hfPara(foot, X)}</w:ftr>`);
    const rels = await zip.file('word/_rels/document.xml.rels').async('string');
    zip.file('word/_rels/document.xml.rels', rels.replace('</Relationships>', '<Relationship Id="rIdFtr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>'));
    const ct = await zip.file('[Content_Types].xml').async('string');
    zip.file('[Content_Types].xml', ct.replace('</Types>', '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'));
    const d = await zip.file('word/document.xml').async('string');
    zip.file('word/document.xml', d.replace('<w:pgSz ', '<w:footerReference w:type="default" r:id="rIdFtr1"/><w:footerReference w:type="first" r:id="rIdFtr1"/><w:pgSz '));
  }
}

// โหมดเลขอารบิก: ใช้ TH SarabunPSK ทั้งไฟล์ เพราะ TH SarabunIT๙ วาดเลข 0-9 เป็นรูปเลขไทยเสมอ
export async function arabicFont(zip) {
  for (const f of Object.keys(zip.files).filter((n) => /^word\/(styles|fontTable|document|header\d+|footer\d+)\.xml$/.test(n))) {
    const x = await zip.file(f).async('string');
    if (x.includes('TH SarabunIT๙')) zip.file(f, x.replaceAll('TH SarabunIT๙', 'TH SarabunPSK'));
  }
}

// template: ArrayBuffer/Uint8Array ของแม่แบบที่ตรงกับ doc.type · output: 'blob' (เบราว์เซอร์) หรือ 'uint8array' (Node)
export async function buildDocx(doc, { JSZip, template, output = 'blob' }) {
  setNoBreak(doc.noBreak);              // กลุ่มคำห้ามตัดบรรทัด (nobreak.js)
  const zip = await JSZip.loadAsync(template);
  const xml = await zip.file('word/document.xml').async('string');
  const mark = '<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:t>{{BODY}}</w:t></w:r></w:p>';
  if (!xml.includes(mark)) throw new Error('แม่แบบเอกสารไม่ถูกต้อง');
  let out = xml.replace(mark, () => bodyXml(doc));
  if (doc.garuda === false) {             // ไม่แสดงตราครุฑ (หนังสือราชการ > ครุฑ)
    out = doc.type === 'order' ? out.replace(/<w:p><w:pPr><w:pStyle w:val="OrderGaruda"\/><\/w:pPr>[\s\S]*?<\/w:p>/, '')
      : out.replace(/<w:r><w:rPr><w:noProof\/><\/w:rPr><w:drawing>[\s\S]*?<\/w:drawing><\/w:r>/, '');
  }
  if (doc.margins) {                      // ระยะขอบที่ผู้ใช้ตั้งเอง (ริบบอน เค้าโครง)
    const m = marginsOf(doc); const tw = (v) => Math.round(v * TW);
    out = out.replace(/<w:pgMar [^>]*\/>/, `<w:pgMar w:top="${tw(m.top)}" w:right="${tw(m.right)}" w:bottom="${tw(m.bottom)}" w:left="${tw(m.left)}" w:header="567" w:footer="567" w:gutter="0"/>`);
  }
  if (doc.thaiDigits !== false) {         // เลขหน้าเป็นเลขไทย (เหมือนชุดเบิก) ไม่ขึ้นกับฟอนต์ในเครื่อง
    out = out.replace(/<w:pgMar [^>]*\/>/, (m) => `${m}<w:pgNumType w:fmt="thaiNumbers"/>`);
  }
  zip.file('word/document.xml', out);
  if (doc.margins) {                      // จุดแท็บของหัวบันทึกและผู้ลงนามตามความกว้างพื้นที่พิมพ์ใหม่
    const tw = textWidthOf(doc);
    const st = await zip.file('word/styles.xml').async('string');
    zip.file('word/styles.xml', st.replace(/w:pos="9071"/g, `w:pos="${tw}"`).replace(/w:pos="4535"/g, `w:pos="${Math.round(tw / 2)}"`));
  }
  if (doc.thaiDigits === false) {         // เลขหน้าแบบอารบิกเมื่อไม่ใช้เลขไทย
    for (const f of Object.keys(zip.files).filter((n) => /^word\/header\d+\.xml$/.test(n))) {
      const h = await zip.file(f).async('string');
      zip.file(f, h.replace(/ \\\* ThaiArabic/g, '').replace(/<w:t>๒<\/w:t>/g, '<w:t>2</w:t>'));
    }
  }
  await headerFooter(zip, doc);
  if (doc.thaiDigits === false) await arabicFont(zip);
  const core = await zip.file('docProps/core.xml').async('string');
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('docProps/core.xml', core.replace('{{TITLE}}', () => esc(cleanText(doc.subject))).replaceAll('{{NOW}}', () => now));
  return zip.generateAsync({
    type: output, compression: 'DEFLATE',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}
