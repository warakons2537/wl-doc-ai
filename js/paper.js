// หน้ากระดาษ A4 ที่พิมพ์ได้ (บันทึกข้อความ/คำสั่ง): วางแต่ละส่วนของหนังสือตามตำแหน่งจริงของแม่แบบ Word
// ตัวเลขระยะทั้งหมดตรงกับ templates/*.docx (ขอบ เยื้อง แท็บ ลงนาม) ไฟล์ Word ยังสร้างจาก docx.js เหมือนเดิม
// ข้อความในเนื้อหาเก็บเป็นข้อความธรรมดา + **ตัวหนา** __ขีดเส้นใต้__ (รูปแบบเดียวกับ docx.js)
import { PAGE_BREAK, isTable, marginsOf, numCols, thaiText } from './docx.js?v=10';
import { cleanText, toThaiDigits, memoDate, orderDate, beYear } from './thai.js';
import { markup } from './nobreak.js?v=5';

const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
export const HOLE = /\.{3,}|…+/g;
const FMT = /(?<!\*)\*\*(?!\*)([^*\n]+?)\*\*(?!\*)|(?<!_)__(?!_)([^_\n]+?)__(?!_)/g;
export const RICH_LIST = /^(paras|closing)$/;
export const GARUDA_CM = { memo: 1.5, order: 3 };
export const SIGN_CM = 6;                 // SignName/SignPos เยื้องซ้าย 3402 twip
export const INDENT_CM = 2.5;             // Body เยื้องบรรทัดแรก 1417 twip

// contenteditable="plaintext-only" (Safari/Chrome) กันการวางข้อความพร้อมรูปแบบในช่องธรรมดา
export const PLAIN = (() => { try { const d = document.createElement('div'); d.contentEditable = 'plaintext-only'; return d.contentEditable === 'plaintext-only' ? 'plaintext-only' : 'true'; } catch { return 'true'; } })();

const holes0 = (s) => esc(s).replace(/\.{3,}|…+/g, (m) => `<mark class="hole">${m}</mark>`);
// ช่วงห้ามตัดคำ/ช่วงเสี่ยงตัดคำ (nobreak.js) แล้วทำเครื่องหมาย "..."
const holes = (s) => markup(s, holes0);
// ข้อความรูปแบบ → HTML ในกระดาษ
export function mdToHtml(s) {
  let out = ''; let at = 0; s = String(s ?? '');
  for (const m of s.matchAll(FMT)) {
    out += holes(s.slice(at, m.index));
    if (m[1] !== undefined) {
      const bu = /^__([^_\n]+)__$/.exec(m[1]);
      out += bu ? `<b><u>${holes(bu[1])}</u></b>` : `<b>${holes(m[1])}</b>`;
    } else out += `<u>${holes(m[2])}</u>`;
    at = m.index + m[0].length;
  }
  return out + holes(s.slice(at));
}
// HTML ในกระดาษ → ข้อความรูปแบบ (ไม่ซ้อนรูปแบบเกินตัวหนา+ขีดเส้นใต้)
export function domToMd(root) {
  const runs = [];
  const walk = (n, b, u) => {
    if (n.nodeType === 3) { runs.push([n.nodeValue.replace(/\u00A0/g, ' ').replace(/\n/g, ' '), b, u]); return; }
    if (n.nodeType !== 1) return;
    const tag = n.tagName;
    if (tag === 'BR') { runs.push([' ', b, u]); return; }
    let nb = b; let nu = u;
    if (tag === 'B' || tag === 'STRONG') nb = true;
    if (tag === 'U') nu = true;
    const st = n.style;
    if (st) {
      if (st.fontWeight === 'bold' || Number(st.fontWeight) >= 600) nb = true;
      if (st.fontWeight === 'normal' || st.fontWeight === '400') nb = false;
      if (/underline/.test(st.textDecoration || st.textDecorationLine || '')) nu = true;
    }
    if ((tag === 'DIV' || tag === 'P') && runs.length) runs.push([' ', b, u]);
    n.childNodes.forEach((c) => walk(c, nb, nu));
  };
  root.childNodes.forEach((c) => walk(c, false, false));
  const merged = [];
  for (const r of runs) {
    if (!r[0]) continue;
    const last = merged[merged.length - 1];
    if (last && last[1] === r[1] && last[2] === r[2]) last[0] += r[0]; else merged.push([...r]);
  }
  return merged.map(([t, b, u]) => {
    if ((!b && !u) || !t.trim()) return t;
    const pre = t.match(/^\s*/)[0]; const post = t.match(/\s*$/)[0]; const core = t.trim().replace(/\*\*|__/g, '');
    if (!core) return t;
    return pre + (b && u ? `**__${core}__**` : b ? `**${core}**` : `__${core}__`) + post;
  }).join('');
}
// ข้อความรูปแบบ → ข้อความล้วน (นับตำแหน่งเคอร์เซอร์)
export function plainOf(md) { const d = document.createElement('div'); d.innerHTML = mdToHtml(md); return d.textContent; }
// รวมสองย่อหน้าโดยรวมรูปแบบที่ติดกันให้เป็นช่วงเดียว
export function joinMd(a, b) { const d = document.createElement('div'); d.innerHTML = mdToHtml(a) + mdToHtml(b); return domToMd(d); }

// ---------- ตาราง (ย่อหน้าที่ขึ้นต้นด้วย |) ----------
function tableHtml(p) {
  const rows = p.split('\n').map((l) => l.trim()).filter(Boolean).map((l) => l.replace(/^\|/, '').replace(/\|$/, '').split('|').map((c) => c.trim()));
  const n = Math.max(...rows.map((r) => r.length));
  const right = numCols(rows);
  return `<table class="p-grid">${rows.map((r) => `<tr>${[...Array(n)].map((_, k) => `<td${right[k] ? ' class="num"' : ''}>${mdToHtml(r[k] || '')}</td>`).join('')}</tr>`).join('')}</table>`;
}

// ---------- ช่องพิมพ์ ----------
// f(): ช่องข้อความธรรมดา · ph = ข้อความใน [ ] ตอนว่าง · req = ช่องจำเป็น (นับเป็นช่องรอกรอกเมื่อว่าง)
function f(path, val, ph, { req = false, multi = false, cls = '' } = {}) {
  const v = multi ? (Array.isArray(val) ? val.join('\n') : String(val ?? '')) : String(val ?? '');
  return `<span class="f ${cls}${multi ? ' multi' : ''}" data-p="${path}" data-ph="${esc(ph)}"${req ? ' data-req' : ''} contenteditable="${PLAIN}" spellcheck="false">${holes(v)}</span>`;
}
function listHtml(list, arr, ph, { rich = true, cls = 'p-para', dutyPre = false, reqFirst = false } = {}) {
  return arr.map((p, i) => {
    if (p === PAGE_BREAK) return `<div class="p-block p-pb" data-list="${list}" data-i="${i}" tabindex="0" contenteditable="false"><span>ขึ้นหน้าใหม่</span></div>`;
    if (rich && isTable(p)) return `<div class="p-block p-tbl" data-list="${list}" data-i="${i}" tabindex="0" contenteditable="false" title="แตะเพื่อแก้ตาราง">${tableHtml(p)}</div>`;
    const pre = dutyPre && i === 0 && !/^มีหน้าที่/.test(cleanText(p)) ? ' pre' : '';
    return `<div class="${cls}${pre}" data-p="${list}.${i}" data-list="${list}" data-i="${i}" data-ph="${esc(ph)}"${reqFirst && i === 0 ? ' data-req' : ''} contenteditable="${rich ? 'true' : PLAIN}" spellcheck="false">${rich ? mdToHtml(p) : holes(p)}</div>`;
  }).join('');
}

function sign(d) {
  return `<div class="p-sign"><span class="mtag sign">ลงนาม ${SIGN_CM.toFixed(2)} ซม.</span>
    <div class="p-sn">(${f('signer.name', d.signer?.name, 'ระบุชื่อผู้ลงนาม', { req: true, cls: 'sname' })})</div>
    <div class="p-sp">${f('signer.position', d.signer?.position || [], 'ระบุตำแหน่ง', { req: true, multi: true })}</div></div>`;
}
const garuda = (d) => d.garuda !== false;
export const dateText = (d) => { const s = d.type === 'order' ? orderDate(d.date, d.dateMode) : memoDate(d.date, d.dateMode); return d.thaiDigits === false ? s : toThaiDigits(s); };

export function memoBody(d) {
  const noBody = !(d.paras || []).some((p) => cleanText(p) && p !== PAGE_BREAK);
  return `${garuda(d) ? '<img class="p-garuda memo" src="templates/garuda.png" alt="ตราครุฑ">' : ''}
    <div class="p-title">บันทึกข้อความ</div>
    <div class="p-head"><b class="lb">ส่วนราชการ</b>${f('dept', d.dept, 'ระบุส่วนราชการ', { req: true, cls: 'dot' })}</div>
    <div class="p-head two"><span class="half"><b class="lb">ที่</b>${f('no', d.no, 'ระบุเลขที่หนังสือ', { cls: 'dot' })}</span><span class="half2"><b class="lb">วันที่</b><span class="f dot date" data-date tabindex="0" role="button" aria-label="เลือกวันที่">${esc(dateText(d))}</span></span></div>
    <div class="p-head subj"><b class="lb">เรื่อง</b>${f('subject', d.subject, 'ระบุเรื่อง', { req: true, cls: 'dot' })}</div>
    <div class="p-sal"><span class="salute" data-salute tabindex="0" role="button" title="เปลี่ยนคำขึ้นต้น">${esc(d.salute || 'เรียน')}</span> ${f('to', d.to, 'ระบุผู้รับ', { req: true })}</div>
    <div class="p-list">${listHtml('paras', d.paras || [], 'ระบุเนื้อหา', { reqFirst: noBody })}</div>
    <div class="p-list">${listHtml('closing', d.closing || [], 'ระบุย่อหน้าท้าย')}</div>
    ${(d.closing || []).length ? '' : '<button class="p-add" data-addlist="closing" contenteditable="false">+ ย่อหน้าท้าย</button>'}
    ${sign(d)}`;
}

function orderBody(d, roles, people) {
  const year = beYear(d.date);
  const noBody = !(d.paras || []).some((p) => cleanText(p) && p !== PAGE_BREAK);
  const groups = (d.groups || []).map((g, gi) => {
    const n = gi + 1; const num = (s) => (d.thaiDigits === false ? s : toThaiDigits(s));
    const ms = (g.members || []).map((m, mi) => `<tr data-g="${gi}" data-m="${mi}">
      <td class="mn">${num(`${n}.${mi + 1}`)}</td>
      <td>${f(`groups.${gi}.members.${mi}.name`, m.name, 'ชื่อ-สกุล', { cls: 'mname' })}</td>
      <td>${f(`groups.${gi}.members.${mi}.position`, m.position, 'ตำแหน่ง')}</td>
      <td><select class="mrole" data-p="groups.${gi}.members.${mi}.role" aria-label="หน้าที่"><option value="">—</option>${[...new Set([...roles, m.role].filter(Boolean))].map((r) => `<option ${r === m.role ? 'selected' : ''}>${esc(r)}</option>`).join('')}</select></td>
      <td class="rowtools" contenteditable="false"><button data-mrm="${gi}.${mi}" title="ลบรายชื่อนี้" aria-label="ลบรายชื่อ">✕</button></td></tr>`).join('');
    return `<div class="p-group" data-g="${gi}">
      <div class="p-item"><span class="inum">${num(`${n}.`)}</span> ${f(`groups.${gi}.title`, g.title, 'ชื่อคณะ เช่น คณะกรรมการอำนวยการ')}
        <span class="gtools" contenteditable="false"><button data-gmv="${gi}:-1" ${gi === 0 ? 'disabled' : ''} title="ย้ายคณะขึ้น">↑</button><button data-gmv="${gi}:1" ${gi === d.groups.length - 1 ? 'disabled' : ''} title="ย้ายคณะลง">↓</button><button data-grm="${gi}" title="ลบคณะ">✕</button></span></div>
      <table class="p-mem"><tbody>${ms}</tbody></table>
      <button class="p-add" data-madd="${gi}" contenteditable="false">+ รายชื่อ</button>
      <div class="p-list">${listHtml(`groups.${gi}.duties`, g.duties?.length ? g.duties : [''], 'ระบุหน้าที่', { rich: false, cls: 'p-duty', dutyPre: true })}</div>
    </div>`;
  }).join('');
  return `${garuda(d) ? '<div class="p-ogaruda"><img src="templates/garuda.png" alt="ตราครุฑ"></div>' : ''}
    <div class="p-otitle">คำสั่ง${f('org', d.org, 'ระบุหน่วยงาน', { req: true })}</div>
    <div class="p-otitle">ที่ ${f('no', d.no, `เลขที่/${d.thaiDigits === false ? year : toThaiDigits(year)}`)}</div>
    <div class="p-otitle">เรื่อง ${f('subject', d.subject, 'ระบุเรื่อง', { req: true })}</div>
    <div class="p-orule">-------------------------------------------------</div>
    <div class="p-list">${listHtml('paras', d.paras || [], 'ระบุเนื้อหา', { reqFirst: noBody })}</div>
    ${groups}
    <button class="p-add" data-gadd="1" contenteditable="false">+ คณะ/กลุ่มรายชื่อ</button>
    <datalist id="ppl">${people.map((p) => `<option value="${esc(p.name)}">`).join('')}</datalist>
    <div class="p-list">${listHtml('closing', d.closing || [], 'ระบุย่อหน้าท้าย')}</div>
    ${(d.closing || []).length ? '' : '<button class="p-add" data-addlist="closing" contenteditable="false">+ ย่อหน้าท้าย</button>'}
    <div class="p-sdate">สั่ง ณ วันที่ <span class="date" data-date tabindex="0" role="button" aria-label="เลือกวันที่">${esc(dateText(d).replace(/^\s+/, '\u00A0'.repeat(6)))}</span></div>
    ${sign(d)}`;
}

// ไม้บรรทัดแนวนอน (ซม.) แสดงขอบซ้าย/ขวาและตำแหน่งเยื้องย่อหน้า
function rulerH(m) {
  const ticks = [...Array(22)].map((_, i) => `<i style="left:calc(var(--cm)*${i})"><b>${i % 1 === 0 && i > 0 && i < 21 ? i : ''}</b></i>`).join('')
    + [...Array(21)].map((_, i) => `<s style="left:calc(var(--cm)*${i + 0.5})"></s>`).join('');
  return `<div class="ruler-h" aria-hidden="true"><span class="rm" style="width:calc(var(--cm)*${m.left})"></span><span class="rm r" style="width:calc(var(--cm)*${m.right})"></span>${ticks}
    <em class="ind" style="left:calc(var(--cm)*${m.left + INDENT_CM})" title="เยื้องย่อหน้า ${INDENT_CM} ซม."></em><em class="ind l" style="left:calc(var(--cm)*${m.left})"></em><em class="ind r" style="left:calc(var(--cm)*${21 - m.right})"></em></div>`;
}
function rulerV(pages) {
  const n = Math.ceil(29.7 * pages);
  return `<div class="ruler-v" aria-hidden="true">${[...Array(n + 1)].map((_, i) => `<i style="top:calc(var(--cm)*${i})"><b>${i || ''}</b></i>`).join('')}</div>`;
}

// HTML ทั้งหน้า: ไม้บรรทัด + กระดาษ (ขอบ ป้ายระยะ หัว/ท้ายกระดาษ ลายน้ำ เนื้อหา)
export function paperHtml(d, { roles = [], people = [] } = {}) {
  const m = marginsOf(d);
  const tw = 21 - m.left - m.right;
  const hd = d.header?.text ? `<div class="pg-hf head ${esc(d.header.align || 'right')}">${esc(d.thaiDigits === false ? d.header.text : thaiText(d.header.text))}</div>` : '';
  const ft = d.footer?.text ? `<div class="pg-hf foot ${esc(d.footer.align || 'center')}">${esc(d.thaiDigits === false ? d.footer.text : thaiText(d.footer.text))}</div>` : '';
  const wm = cleanText(d.watermark) ? `<div class="pg-wm" aria-hidden="true"><span>${esc(d.watermark)}</span></div>` : '';
  const style = `--ml:${m.left};--mr:${m.right};--mt:${m.top};--mb:${m.bottom};--tw:${tw}`;
  return `${rulerH(m)}<div class="paper-row">${rulerV(4)}
    <div class="a4 ${d.type}" id="paper" style="${style}" lang="th">
      <div class="pg-guide" aria-hidden="true"></div>
      <button class="mtag ml" data-mg-open contenteditable="false">ขอบซ้าย ${m.left.toFixed(2)} ซม.</button>
      <button class="mtag mr" data-mg-open contenteditable="false">ขอบขวา ${m.right.toFixed(2)} ซม.</button>
      <button class="mtag mt" data-mg-open contenteditable="false">ขอบบน ${m.top.toFixed(2)} ซม.</button>
      <span class="mtag ind" id="indtag" hidden>เยื้อง ${INDENT_CM.toFixed(2)} ซม.</span>
      ${hd}${ft}${wm}
      <div class="pg-body" id="pgbody">${d.type === 'order' ? orderBody(d, roles, people) : memoBody(d)}</div>
      <div class="pg-breaks" id="pgbreaks" aria-hidden="true"></div>
    </div></div>`;
}

// ---------- เคอร์เซอร์ ----------
// ตำแหน่งข้อความ (นับอักษร) ของจุดเริ่มเลือกภายในช่อง
export function caretOffset(el) {
  const sel = getSelection(); if (!sel.rangeCount) return -1;
  const r = sel.getRangeAt(0); if (!el.contains(r.startContainer)) return -1;
  const pre = document.createRange(); pre.selectNodeContents(el); pre.setEnd(r.startContainer, r.startOffset);
  return pre.toString().length;
}
export function atEnd(el) {
  const sel = getSelection(); if (!sel.rangeCount) return false;
  const r = sel.getRangeAt(0); if (!r.collapsed || !el.contains(r.endContainer)) return false;
  const post = document.createRange(); post.selectNodeContents(el); post.setStart(r.endContainer, r.endOffset);
  return post.toString().length === 0;
}
// วางเคอร์เซอร์ที่ตำแหน่งข้อความ a (ถึง b ถ้าให้มา)
export function setCaret(el, a, b = a) {
  el.focus({ preventScroll: true });
  const r = textRange(el, a, b);
  const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
}
export function textRange(el, a, b = a) {
  const pos = (off) => {
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); let n; let acc = 0;
    while ((n = w.nextNode())) { const L = n.nodeValue.length; if (acc + L >= off) return [n, off - acc]; acc += L; }
    return [el, el.childNodes.length];
  };
  const r = document.createRange(); const [sn, so] = pos(a); const [en, eo] = pos(b);
  r.setStart(sn, so); r.setEnd(en, eo);
  return r;
}
// ตัดข้อความในช่องที่ตำแหน่งเคอร์เซอร์: คืน [ก่อน, หลัง] เป็นข้อความรูปแบบ (ไม่แก้ DOM)
export function splitAtCaret(el, rich) {
  const sel = getSelection(); const r = sel.getRangeAt(0);
  const a = document.createRange(); a.selectNodeContents(el); a.setEnd(r.startContainer, r.startOffset);
  const b = document.createRange(); b.selectNodeContents(el); b.setStart(r.endContainer, r.endOffset);
  const box = (rg) => { const d = document.createElement('div'); d.appendChild(rg.cloneContents()); return rich ? domToMd(d) : d.textContent; };
  return [box(a), box(b)];
}
// ค่าในช่อง (ใช้ตอนผู้ใช้พิมพ์)
export function fieldValue(el) {
  if (el.matches('.p-para')) return domToMd(el);
  if (el.classList.contains('multi')) return el.innerText.replace(/\u00A0/g, ' ').replace(/\n{2,}/g, '\n').replace(/\n$/, '');
  return el.textContent.replace(/\u00A0/g, ' ').replace(/\n/g, ' ');
}
// เอา <mark> ช่องรอกรอกออก เมื่อข้อความข้างในไม่ใช่ "..." แล้ว
export function unmarkStale(el) {
  el.querySelectorAll('mark.hole').forEach((mk) => { if (!/^(\.{3,}|…+)$/.test(mk.textContent)) mk.replaceWith(...mk.childNodes); });
}
// จุดรอกรอกทั้งหมดในกระดาษ ตามลำดับในหน้า: { el, node, a, b } (node = null คือช่องว่าง)
export function holeSpots(root) {
  const spots = [];
  root.querySelectorAll('[data-p][contenteditable]').forEach((el) => {
    if (el.tagName === 'SELECT') return;
    const p = el.dataset.p;
    if (p === 'no' || /\.members\.\d+\.name$/.test(p)) return;
    const txt = el.textContent;
    if (!txt.trim()) { if (el.hasAttribute('data-req')) spots.push({ el, node: null, a: 0, b: 0 }); return; }
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); let n;
    while ((n = w.nextNode())) for (const m of n.nodeValue.matchAll(HOLE)) spots.push({ el, node: n, a: m.index, b: m.index + m[0].length });
  });
  return spots;
}
// นับคำภาษาไทย (ตัดคำด้วย Intl.Segmenter ถ้ามี)
export function countWords(text) {
  const t = String(text || '').replace(/\*\*|__/g, ' ');
  if (window.Intl?.Segmenter) { let n = 0; for (const s of new Intl.Segmenter('th', { granularity: 'word' }).segment(t)) if (s.isWordLike) n++; return n; }
  return t.split(/\s+/).filter(Boolean).length;
}
