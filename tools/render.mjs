// ทดสอบตัวสร้างไฟล์: สร้าง .docx จากตัวอย่างใน tools/samples.json แล้วแปลงเป็น PDF/PNG ด้วย LibreOffice
// ใช้: JSZIP_DIR=/path/to/dir-with-node_modules node tools/render.mjs <outdir>
import { createRequire } from 'node:module';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildDocx } from '../js/docx.js';
import { buildClaimDocx, claimFromTrip } from '../js/claim.js';

const root = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
const JSZip = createRequire(path.join(process.env.JSZIP_DIR || root, 'x.js'))('jszip');
const out = process.argv[2] || '/tmp/wl-doc-ai-render';
mkdirSync(out, { recursive: true });
const samples = JSON.parse(readFileSync(path.join(root, 'tools/samples.json'), 'utf8'));

for (const [name, doc] of Object.entries(samples)) {
  const template = readFileSync(path.join(root, 'templates', `${doc.type === 'order' ? 'order' : 'memo'}.docx`));
  let bytes;
  if (doc.type === 'claim') {
    // ทดสอบ: map.file = ไฟล์ภาพในเครื่อง · claims "FROM_TRIP:<tripId>:<วันที่เบิก>" = สร้างชุดเบิกจากการเดินทาง
    for (const tr of doc.trips) if (tr.map?.file) tr.map = { src: `data:image/jpeg;base64,${readFileSync(tr.map.file).toString('base64')}`, w: tr.map.w, h: tr.map.h };
    if (typeof doc.claims === 'string') {
      const [, id, date] = doc.claims.split(':');
      doc.claims = [{ ...claimFromTrip(doc, doc.trips.find((x) => x.id === id)), date }];
    }
    bytes = await buildClaimDocx(doc, { JSZip, template, output: 'uint8array' });
  } else bytes = await buildDocx(doc, { JSZip, template, output: 'uint8array' });
  const f = path.join(out, `${name}.docx`);
  writeFileSync(f, bytes);
  // LibreOffice แสดงสัญลักษณ์ Wingdings (w:sym) ที่อยู่หลังอักษรไทยไม่ได้ (Word แสดงได้) → ทำสำเนาสำหรับ PDF ทดสอบเท่านั้น
  let pdfSrc = f;
  if (doc.type === 'claim') {
    const z = await JSZip.loadAsync(bytes);
    const map = { F0FE: '☑', F0A8: '☐', F0A1: '○' };
    const x = (await z.file('word/document.xml').async('string')).replace(/<w:rPr>(<w:sz w:val="28"\/><w:szCs w:val="28"\/>)<\/w:rPr><w:sym w:font="Wingdings" w:char="(F0..)"\/>/g,
      (m, sz, c) => `<w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans" w:cs="DejaVu Sans" w:eastAsia="DejaVu Sans"/>${sz}</w:rPr><w:t>${map[c]}</w:t>`);
    z.file('word/document.xml', x);
    // เลขหน้า: LibreOffice ไม่รองรับ fmt thaiNumbers → ให้แสดงเลขไทยตามภาษาไทยของ run (ต้องตั้ง CTLTextNumerals=3 ในโปรไฟล์ LibreOffice)
    for (const hf of Object.keys(z.files).filter((n) => /^word\/header\d+\.xml$/.test(n))) {
      z.file(hf, (await z.file(hf).async('string')).replace(/<w:r>/g, '<w:r><w:rPr><w:lang w:val="th-TH" w:bidi="th-TH"/></w:rPr>'));
    }
    mkdirSync(path.join(out, 'pdf'), { recursive: true });
    pdfSrc = path.join(out, 'pdf', `${name}.docx`);
    writeFileSync(pdfSrc, await z.generateAsync({ type: 'nodebuffer' }));
  }
  execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', out, pdfSrc], { stdio: 'ignore' });
  execFileSync('pdftoppm', ['-r', '80', '-png', path.join(out, `${name}.pdf`), path.join(out, name)]);
  console.log('ok', name);
}
