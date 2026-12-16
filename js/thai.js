// เลขไทย วันที่ไทย และการทำความสะอาดข้อความก่อนลงเอกสาร (ใช้ได้ทั้งในเบราว์เซอร์และ Node)
const TH_DIGITS = '๐๑๒๓๔๕๖๗๘๙';
export const MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
  'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];

export const toThaiDigits = (s) => String(s ?? '').replace(/[0-9]/g, (d) => TH_DIGITS[d]);
export const toArabicDigits = (s) => String(s ?? '').replace(/[๐-๙]/g, (d) => String(TH_DIGITS.indexOf(d)));

// อักขระล่องหนที่มักติดมาจากการคัดลอก (zero-width, ตัวควบคุมทิศทาง, soft hyphen)
const C = String.fromCharCode;
export const INVISIBLE = new RegExp(`[${C(0x200B)}-${C(0x200F)}${C(0x2028)}${C(0x2029)}${C(0x202A)}-${C(0x202E)}${C(0x2060)}-${C(0x2064)}${C(0xFEFF)}${C(0xAD)}]`, 'g');
const NBSP = new RegExp(C(0xA0), 'g');
const BAD_AM = new RegExp(`${C(0x0E4D)}${C(0x0E32)}|${C(0x0E32)}${C(0x0E4D)}`, 'g');
const SARA_AM = C(0x0E33);

// ตัดอักขระล่องหน แก้ "ํา" ที่มักติดมาจากการคัดลอก PDF และเว้นวรรคซ้อน
// อักขระควบคุมที่ XML ไม่ยอมรับ (มักติดมากับข้อความที่คัดลอกจาก PDF/Word) ทำให้ Word เปิดไฟล์ไม่ได้
const CTRL = new RegExp(`[${C(0)}-${C(8)}${C(11)}${C(12)}${C(14)}-${C(31)}${C(0xFFFE)}${C(0xFFFF)}]`, 'g');

export function cleanText(s) {
  return String(s ?? '')
    .replace(/\r\n?/g, '\n')
    .replace(CTRL, '')
    .replace(INVISIBLE, '')
    .replace(NBSP, ' ')
    .replace(BAD_AM, SARA_AM)
    .replace(/[ \t]+/g, ' ')
    .replace(/ *\n */g, '\n')
    .trim();
}

// วันนี้ตามเวลาประเทศไทย (YYYY-MM-DD)
export function todayISO() {
  return new Date(Date.now() + 7 * 3600 * 1000).toISOString().slice(0, 10);
}

function parts(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  if (!m) return null;
  const Y = Number(m[1]);
  return { y: Y > 2400 ? Y : Y + 543, mo: MONTHS[Number(m[2]) - 1], d: Number(m[3]) };
}

// mode: 'full' = ๑๖ ธันวาคม ๒๕๖๙ · 'month' = เว้นวันที่ไว้เติมเอง
export function memoDate(iso, mode = 'full') {
  const p = parts(iso) || parts(todayISO());
  return mode === 'month' ? `      ${p.mo} ${p.y}` : `${p.d} ${p.mo} ${p.y}`;
}

export function orderDate(iso, mode = 'full') {
  const p = parts(iso) || parts(todayISO());
  return mode === 'month' ? `      ${p.mo} พ.ศ. ${p.y}` : `${p.d} ${p.mo} พ.ศ. ${p.y}`;
}

export const beYear = (iso) => (parts(iso) || parts(todayISO())).y;
