// กระจายแบบไทยบนจอ (เทียบ thaiDistribute ของ Word): เฉลี่ยที่ว่างท้ายบรรทัดให้ทุกตัวอักษร ไม่ถ่างเฉพาะช่องว่าง
// เบราว์เซอร์มีแต่ justify แบบอังกฤษ จึงวัดแต่ละบรรทัดแล้วใส่ letter-spacing ผ่าน <span class="tl"> · บรรทัดสุดท้ายชิดซ้าย
// ใช้กับพรีวิวเท่านั้น ไม่มีผลต่อข้อความที่บันทึกหรือไฟล์ Word
const SKIP = /[\u0E31\u0E34-\u0E3A\u0E47-\u0E4E\u200B]/;      // สระบน/ล่าง วรรณยุกต์ จุดตัดล่องหน: ไม่มีความกว้างของตัวเอง

export function unjustify(el) {
  const old = el.querySelectorAll('span.tl'); if (!old.length) return;
  old.forEach((s) => s.replaceWith(...s.childNodes));
  el.normalize();
}

function measure(el) {
  const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT); const r = document.createRange();
  const lines = []; let cur = null; let node;
  while ((node = w.nextNode())) {
    const s = node.nodeValue;
    for (let i = 0; i < s.length; i++) {
      const vis = !SKIP.test(s[i]) && s[i] !== ' ' && s[i] !== '\n';
      if (vis) {
        r.setStart(node, i); r.setEnd(node, i + 1);
        const b = r.getClientRects()[0];
        if (b && b.width) {
          if (!cur || b.left < cur.left - 1) { cur = { parts: [], n: 0, pend: 0, left: 0, right: 0 }; lines.push(cur); }
          cur.n += cur.pend + 1; cur.pend = 0; cur.left = b.left; cur.right = b.right;
        }
      } else if (s[i] === ' ' && cur) cur.pend++;                 // นับช่องว่างเฉพาะที่อยู่กลางบรรทัด
      if (!cur) { cur = { parts: [], n: 0, pend: 0, left: -Infinity, right: 0 }; lines.push(cur); }
      const p = cur.parts[cur.parts.length - 1];
      if (p && p.node === node) p.b = i + 1; else cur.parts.push({ node, a: i, b: i + 1 });
    }
  }
  return lines;
}

export function thaiJustify(el) {
  unjustify(el);
  if (!el.offsetWidth || !/[\u0E01-\u0E4E]/.test(el.textContent)) return;
  const old = el.style.textAlign; el.style.textAlign = 'left';
  const h = el.offsetHeight; const box = el.getBoundingClientRect(); const z = box.width / el.offsetWidth; const cs = getComputedStyle(el);
  const right = box.right - (parseFloat(cs.paddingRight) + parseFloat(cs.borderRightWidth)) * z;
  const lines = measure(el);
  const byNode = new Map();
  lines.slice(0, -1).forEach((l) => {
    const x = l.n > 1 ? ((right - l.right) / z / l.n) * 0.98 : 0;    // เผื่อ 2% กันตกบรรทัด ส่วนที่เหลือ justify เติมให้
    if (x > 0.01) l.parts.forEach((p) => { if (!byNode.has(p.node)) byNode.set(p.node, []); byNode.get(p.node).push({ ...p, x }); });
  });
  for (const [node, ps] of byNode) {
    const s = node.nodeValue; const f = document.createDocumentFragment(); let at = 0;
    for (const p of ps) {
      if (p.a > at) f.append(s.slice(at, p.a));
      const sp = document.createElement('span'); sp.className = 'tl'; sp.style.letterSpacing = `${p.x.toFixed(3)}px`; sp.textContent = s.slice(p.a, p.b);
      f.append(sp); at = p.b;
    }
    if (at < s.length) f.append(s.slice(at));
    node.replaceWith(f);
  }
  if (el.offsetHeight > h) unjustify(el);                         // บรรทัดเพิ่ม (เบราว์เซอร์คิดระยะต่างไป): กลับไปใช้ justify เดิม
  el.style.textAlign = old;
}
