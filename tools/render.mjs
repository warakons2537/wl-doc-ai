// ทดสอบตัวสร้างไฟล์: สร้าง .docx จากตัวอย่างใน tools/samples.json แล้วแปลงเป็น PDF/PNG ด้วย LibreOffice
// ใช้: JSZIP_DIR=/path/to/dir-with-node_modules node tools/render.mjs <outdir>
import { createRequire } from 'node:module';
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { execFileSync } from 'node:child_process';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { buildDocx } from '../js/docx.js';

const root = path.dirname(path.dirname(fileURLToPath(import.meta.url)));
const JSZip = createRequire(path.join(process.env.JSZIP_DIR || root, 'x.js'))('jszip');
const out = process.argv[2] || '/tmp/wl-doc-ai-render';
mkdirSync(out, { recursive: true });
const samples = JSON.parse(readFileSync(path.join(root, 'tools/samples.json'), 'utf8'));

for (const [name, doc] of Object.entries(samples)) {
  const template = readFileSync(path.join(root, 'templates', `${doc.type === 'order' ? 'order' : 'memo'}.docx`));
  const bytes = await buildDocx(doc, { JSZip, template, output: 'uint8array' });
  const f = path.join(out, `${name}.docx`);
  writeFileSync(f, bytes);
  execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', out, f], { stdio: 'ignore' });
  execFileSync('pdftoppm', ['-r', '80', '-png', path.join(out, `${name}.pdf`), path.join(out, name)]);
  console.log('ok', name);
}
