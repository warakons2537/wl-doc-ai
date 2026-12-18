// สร้างไฟล์ Word จากแม่แบบจริง (templates/memo.docx, templates/order.docx)
// แม่แบบเก็บขอบกระดาษ สไตล์ ตราครุฑ และเลขหน้าไว้ครบ โค้ดนี้แค่ใส่เนื้อหาแทนย่อหน้า {{BODY}}
// ทุกย่อหน้าอ้างสไตล์ของแม่แบบ จึงแก้ต่อใน Word ได้เหมือนเอกสารที่พิมพ์เอง
// ใช้ได้ทั้งเบราว์เซอร์และ Node: buildDocx(doc, { JSZip, template, output })
import { cleanText, toThaiDigits, toArabicDigits, memoDate, orderDate, beYear, MONTHS } from './thai.js';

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

export function makeText(thai) {
  // fix(): ทำความสะอาดข้อความผู้ใช้ · raw(): ข้อความที่ระบบสร้าง (คงช่องว่างไว้)
  const fix = (s) => { const t = glue(cleanText(s)); return thai ? toThaiDigits(t) : toArabicDigits(t); };
  const raw = (s) => (thai ? toThaiDigits(String(s)) : toArabicDigits(String(s)));
  return { fix, raw };
}

export const t = (s) => String(s).split(NBH).map((x) => (x === '' ? '' : `<w:t xml:space="preserve">${esc(x)}</w:t>`)).join('<w:noBreakHyphen/>');
const run = (s, rpr = '') => (s === '' ? '' : `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}${t(s)}</w:r>`);
const label = (s) => run(s, '<w:rStyle w:val="HeadLabel"/>');
const dotted = (s) => run(s, '<w:u w:val="dotted"/>');
const dottedTab = '<w:r><w:rPr><w:u w:val="dotted"/></w:rPr><w:tab/></w:r>';
const para = (style, inner = '', extra = '') => `<w:p><w:pPr><w:pStyle w:val="${style}"/>${extra}</w:pPr>${inner}</w:p>`;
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

function bodyParas(list, X, style = 'Body', keepLast = false) {
  const ps = lines(list).map(X.fix);
  return ps.map((p, i) => para(style, run(p), keepLast && i === ps.length - 1 ? '<w:keepNext/>' : '')).join('');
}

// ---------- บันทึกข้อความ ----------
export function memoXml(d, X) {
  const date = X.raw(memoDate(d.date, d.dateMode));
  const out = [
    para('MemoHead', label('ส่วนราชการ') + dotted(`  ${X.fix(d.dept)}`) + dottedTab),
    para('MemoHeadNoDate', label('ที่') + dotted(`  ${X.fix(d.no)}`) + dottedTab + label('วันที่') + dotted(`  ${date}`) + dottedTab),
    para('MemoSubject', label('เรื่อง') + dottedTab + dotted(X.fix(d.subject)) + dottedTab),
    para('Salutation', run(`เรียน ${X.fix(d.to)}`)),
  ];
  // ย่อหน้าสุดท้ายของเนื้อหา + ย่อหน้าสรุป ให้อยู่หน้าเดียวกับผู้ลงนาม
  const ps = [...lines(d.paras), ...lines(d.closing)].map(X.fix);
  const keepFrom = Math.max(0, ps.length - lines(d.closing).length - 1);
  out.push(ps.map((p, i) => para('Body', run(p), i >= keepFrom ? '<w:keepNext/>' : '')).join(''));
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
function tableLayout(rows) {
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
    if (over > 0) cols[2] -= over;        // กรณีสุดโต่ง: ตำแหน่งรับส่วนที่เหลือ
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

function orderXml(d, X) {
  const year = beYear(d.date);
  const no = cleanText(d.no) ? X.fix(d.no) : X.raw(`      /${year}`);
  const out = [
    para('OrderTitle', run(`คำสั่ง${X.fix(d.org)}`)),
    para('OrderTitle', run(`ที่ ${no}`)),
    para('OrderTitle', run(`เรื่อง ${X.fix(d.subject)}`)),
    para('OrderRule', run('-------------------------------------------------')),
    bodyParas(d.paras, X),
  ];
  const groups = (d.groups || []).map((g, i) => ({ g, rows: memberRows(g?.members || [], i + 1, X) }));
  const L = tableLayout(groups.flatMap((x) => x.rows));
  groups.forEach(({ g, rows }, i) => {
    const n = i + 1;
    if (cleanText(g?.title)) out.push(para('ItemHead', run(X.raw(`${n}. `) + X.fix(g.title))));
    out.push(memberTable(rows, L));
    const du = lines(g?.duties).map(X.fix);
    du.forEach((x, j) => out.push(para('Duty', run(j === 0 && !/^มีหน้าที่/.test(x) ? `มีหน้าที่ ${x}` : x))));
  });
  // ย่อหน้าท้ายคำสั่งให้อยู่หน้าเดียวกับวันที่สั่งและผู้ลงนาม
  out.push(lines(d.closing).map(X.fix).map((p) => para('Body', run(p), '<w:keepNext/>')).join(''));
  out.push(para('SignDate', run(X.raw(`สั่ง ณ วันที่ ${orderDate(d.date, d.dateMode)}`))));
  out.push(signBlock(d.signer, X));
  return out.join('');
}

export function bodyXml(doc) {
  const X = makeText(doc.thaiDigits !== false);
  return doc.type === 'order' ? orderXml(doc, X) : memoXml(doc, X);
}

// template: ArrayBuffer/Uint8Array ของแม่แบบที่ตรงกับ doc.type · output: 'blob' (เบราว์เซอร์) หรือ 'uint8array' (Node)
export async function buildDocx(doc, { JSZip, template, output = 'blob' }) {
  const zip = await JSZip.loadAsync(template);
  const xml = await zip.file('word/document.xml').async('string');
  const mark = '<w:p><w:pPr><w:pStyle w:val="Body"/></w:pPr><w:r><w:t>{{BODY}}</w:t></w:r></w:p>';
  if (!xml.includes(mark)) throw new Error('แม่แบบเอกสารไม่ถูกต้อง');
  zip.file('word/document.xml', xml.replace(mark, () => bodyXml(doc)));
  if (doc.thaiDigits === false) {         // เลขหน้าแบบอารบิกเมื่อไม่ใช้เลขไทย
    for (const f of Object.keys(zip.files).filter((n) => /^word\/header\d+\.xml$/.test(n))) {
      const h = await zip.file(f).async('string');
      zip.file(f, h.replace(/ \\\* ThaiArabic/g, '').replace(/<w:t>๒<\/w:t>/g, '<w:t>2</w:t>'));
    }
  }
  const core = await zip.file('docProps/core.xml').async('string');
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('docProps/core.xml', core.replace('{{TITLE}}', () => esc(cleanText(doc.subject))).replaceAll('{{NOW}}', () => now));
  return zip.generateAsync({
    type: output, compression: 'DEFLATE',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
}
