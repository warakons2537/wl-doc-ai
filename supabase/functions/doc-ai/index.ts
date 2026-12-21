// Supabase Edge Function: doc-ai — สมองของ "WL เอกสาร AI"
// ร่าง / แก้ตามสั่ง / ตรวจคำผิดและรูปแบบ / สรุปหนังสือรับ / อ่านหนังสือเชิญเติมตัวช่วยกรอก / รายชื่อบุคลากร
// key ของ Gemini อยู่ใน Edge Functions → Secrets → GEMINI_API_KEY เท่านั้น (ห้ามใส่ในไฟล์หรือ repo)
// ใช้ได้เฉพาะผู้ที่ล็อกอินและบทบาทเป็น teacher หรือ admin ใน WL Admin

const MODELS_DEFAULT = ['gemini-3.5-flash', 'gemini-3.5-flash-lite', 'gemini-2.5-flash', 'gemini-2.5-flash-lite'];
const MAX_FILE_B64 = 7_000_000; // ราว 5 MB
const MAX_FILES = 4;
const MAX_TOTAL_B64 = 12_000_000; // รวมทุกหน้า ราว 9 MB
const CORS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Headers': 'authorization, x-client-info, apikey, content-type',
  'Access-Control-Allow-Methods': 'POST, OPTIONS',
};
const json = (obj: unknown, status = 200) =>
  new Response(JSON.stringify(obj), { status, headers: { ...CORS, 'Content-Type': 'application/json' } });

type Env = Record<string, string | undefined>;
type Part = { text?: string; inline_data?: { mime_type: string; data: string } };

// ---------- กติกาภาษาราชการ (ใช้ทุกงานร่าง/แก้) ----------
const STYLE = `คุณคือผู้เชี่ยวชาญงานสารบรรณของโรงเรียนสังกัด สพฐ. เขียนตามระเบียบสำนักนายกรัฐมนตรีว่าด้วยงานสารบรรณ
หลักภาษา:
- ภาษาไทยแบบทางการ สุภาพ กระชับ ชัดเจน ใช้ประโยคสมบูรณ์ ไม่ใช้ภาษาพูดหรือคำย่อ เช่น เยอะ, โอเค, ครับ, ค่ะ, นะ, จ้า, ได้มั้ย, ตอนนี้, ผอ., รร. (ยกเว้นคำย่อที่ใช้ตามแบบหนังสือราชการ เช่น พ.ศ. น. ศธ)
- บันทึกข้อความที่เขียนในนามตนเองใช้สรรพนาม "ข้าพเจ้า" ไม่ใช้ ผม ดิฉัน กระผม ส่วนคำสั่งและบันทึกในนามหน่วยงานไม่ใช้สรรพนามบุรุษที่หนึ่ง
- ใช้คำราชการ เช่น ด้วย, เนื่องด้วย, ตามที่, บัดนี้, ในการนี้, จึง, ดังนั้น, ทั้งนี้, เพื่อให้การดำเนินงานเป็นไปด้วยความเรียบร้อย
- ห้ามแต่งข้อเท็จจริงขึ้นเอง: ชื่อคน วันที่ เวลา สถานที่ จำนวนเงิน เลขที่หนังสือ ชื่อโครงการ มาตรา กฎหมาย ระเบียบ ถ้าผู้ใช้ไม่ได้ให้มา ให้ใส่ "..." ไว้ตรงนั้น
- ห้ามใส่ชื่อวันในสัปดาห์ (วันจันทร์ วันศุกร์ ฯลฯ) เอง ถ้าผู้ใช้ไม่ได้ระบุ ให้เขียนเฉพาะวันที่
- เขียนตัวเลขเป็นเลขอารบิกได้ ระบบจะแปลงเป็นเลขไทยให้เอง
- ไม่ใช้ markdown ไม่ใส่ดอกจันเพิ่มเอง (ยกเว้นเครื่องหมาย ** และ __ ที่มีอยู่แล้วในเอกสารเดิม ให้คงไว้) ไม่ใช้หัวข้อย่อยแบบสัญลักษณ์ ไม่เว้นวรรคสองช่อง ไม่ขึ้นต้นย่อหน้าด้วยการเว้นวรรค เว้นวรรคหน้าและหลังไม้ยมก เช่น อื่น ๆ
- แต่ละย่อหน้าเป็นข้อความต่อเนื่องหนึ่งสตริง ไม่ขึ้นบรรทัดใหม่กลางย่อหน้า`;

const MEMO_RULE = `บันทึกข้อความ (หนังสือภายในเสนอผู้บริหาร):
- subject: เรื่อง สั้น ขึ้นต้นด้วยคำกริยา เช่น ขออนุญาต..., ขออนุมัติ..., รายงาน..., ขอส่ง... ไม่ต้องมีคำว่า "เรื่อง"
- paras: ย่อหน้าเนื้อหา 1-3 ย่อหน้า ย่อหน้าแรกเป็นเหตุ (ขึ้นต้นด้วย ด้วย / เนื่องด้วย / ตามที่) ย่อหน้าถัดไปเป็นความประสงค์ (ในการนี้... จึง...) ถ้ามีรายการย่อยให้เขียนเป็นย่อหน้า "1. ..." แยกทีละข้อ
- ถ้าย่อหน้าแรกขึ้นต้นด้วย "ตามที่" ให้จบย่อหน้านั้นด้วย "นั้น" และย่อหน้าถัดไปขึ้นต้นด้วย "บัดนี้"
- closing: ย่อหน้าสรุปหนึ่งย่อหน้า ขึ้นต้นด้วย "จึงเรียนมาเพื่อโปรด" เลือกให้ตรงเรื่อง: ขออนุญาต → จึงเรียนมาเพื่อโปรดพิจารณาอนุญาต / ขออนุมัติ ขอเบิกเงิน จัดซื้อ → จึงเรียนมาเพื่อโปรดพิจารณาอนุมัติ / รายงาน → จึงเรียนมาเพื่อโปรดทราบ / ขอความเห็นชอบ → จึงเรียนมาเพื่อโปรดพิจารณาให้ความเห็นชอบ / เสนอร่างคำสั่ง → จึงเรียนมาเพื่อโปรดพิจารณาลงนาม / อื่น ๆ → จึงเรียนมาเพื่อโปรดพิจารณา หรือ ...ทราบและพิจารณา
- ไม่ต้องใส่คำว่า เรียน ชื่อผู้ลงนาม ตำแหน่ง หรือวันที่ ระบบใส่ให้`;

const ORDER_RULE = `คำสั่งโรงเรียน (ส่วนใหญ่เป็นการแต่งตั้งคณะกรรมการ):
- subject: เช่น แต่งตั้งคณะกรรมการดำเนินงาน... ไม่ต้องมีคำว่า "เรื่อง"
- paras: ย่อหน้าแรกเป็นเหตุผล ใช้ชื่อโรงเรียนเต็มตามที่ระบบให้ เช่น "ด้วยโรงเรียน(ชื่อเต็ม) กำหนดจัด... ในวันที่... ณ... เพื่อ... และเพื่อให้การดำเนินงานเป็นไปด้วยความเรียบร้อย" ย่อหน้าที่สองขึ้นต้นด้วย "อาศัยอำนาจตาม" ตามด้วยข้อความอำนาจที่ระบบให้มาแบบคำต่อคำ แล้วต่อด้วย "จึงแต่งตั้งคณะกรรมการ...ดังนี้" ถ้าระบบไม่ได้ให้ข้อความอำนาจ ให้เขียน "อาศัยอำนาจตาม ..." ห้ามแต่งมาตราเอง
- groups: คณะกรรมการแต่ละชุด title เช่น "คณะกรรมการอำนวยการ" members คือรายชื่อเฉพาะที่ผู้ใช้ให้มาเท่านั้น (name, position, role) role ใช้ ที่ปรึกษา / ประธานกรรมการ / รองประธานกรรมการ / กรรมการ / กรรมการและเลขานุการ / กรรมการและผู้ช่วยเลขานุการ สำหรับคำสั่งเวรหรือมอบหมายงานที่ไม่ใช่คณะกรรมการ ใช้ หัวหน้า / รองหัวหน้า / ผู้ช่วย / หัวหน้าเวร / ครูเวร หรือเว้นว่าง title ไม่ต้องต่อท้ายด้วยคำว่า "ประกอบด้วย" ถ้าไม่มีรายชื่อให้ members เป็นรายการว่าง duties คือหน้าที่ของชุดนั้น เป็นประโยคต่อเนื่อง ไม่ต้องขึ้นต้นด้วย "มีหน้าที่"
- closing: ย่อหน้าท้าย เช่น "ให้ผู้ที่ได้รับการแต่งตั้งปฏิบัติหน้าที่ที่ได้รับมอบหมายด้วยความรับผิดชอบ เพื่อให้เกิดผลดีแก่ทางราชการ" และ "ทั้งนี้ ตั้งแต่บัดนี้เป็นต้นไป" (ถ้าผู้ใช้ระบุวันที่ให้ใช้ตามนั้น)`;

// ---------- โครง JSON ที่บังคับให้ AI ตอบ ----------
const S = (type: string, extra: Record<string, unknown> = {}) => ({ type, ...extra });
const STR = S('STRING');
const STRS = S('ARRAY', { items: STR });
const MEMO_SCHEMA = S('OBJECT', {
  properties: { subject: STR, to: STR, paras: STRS, closing: STRS },
  required: ['subject', 'paras', 'closing'],
});
const ORDER_SCHEMA = S('OBJECT', {
  properties: {
    subject: STR, paras: STRS, closing: STRS,
    groups: S('ARRAY', { items: S('OBJECT', {
      properties: {
        title: STR, duties: STRS,
        members: S('ARRAY', { items: S('OBJECT', { properties: { name: STR, position: STR, role: STR }, required: ['name', 'role'] }) }),
      },
      required: ['title', 'members', 'duties'],
    }) }),
  },
  required: ['subject', 'paras', 'groups', 'closing'],
});
const PROOF_SCHEMA = S('OBJECT', {
  properties: {
    issues: S('ARRAY', { items: S('OBJECT', {
      properties: { find: STR, replace: STR, reason: STR, kind: S('STRING', { enum: ['spelling', 'wording', 'format', 'content'] }) },
      required: ['find', 'replace', 'reason', 'kind'],
    }) }),
  },
  required: ['issues'],
});
const SUM_SCHEMA = S('OBJECT', {
  properties: {
    from: STR, doc_no: STR, doc_date: STR, subject: STR,
    summary: STRS, actions: STRS, deadline: STR,
    memo_subject: STR, memo_paras: STRS, memo_closing: STR,
  },
  required: ['subject', 'summary', 'actions', 'memo_subject', 'memo_paras', 'memo_closing'],
});
const INVITE_SCHEMA = S('OBJECT', {
  properties: { org: STR, org_short: STR, doc_no: STR, doc_date: STR, subject: STR, event: STR, date_from: STR, date_to: STR, place: STR, brief: STR },
  required: ['org', 'org_short', 'doc_no', 'doc_date', 'subject', 'event', 'date_from', 'date_to', 'place', 'brief'],
});

// ---------- เรียก Gemini (ลองรุ่นถัดไปเมื่อรุ่นแรกไม่มี/โควตาเต็ม/ตอบไม่ครบ) ----------
const PER_CALL_MS = 50_000;   // ต่อรุ่น
const TOTAL_MS = 120_000;     // รวมทั้งคำขอ (Edge Function มีเวลาจำกัด)
const parse = (text: string) => JSON.parse(text.replace(/^```(?:json)?\s*|\s*```$/g, ''));

async function gemini(env: Env, fetchFn: typeof fetch, body: Record<string, unknown>, asJson = false, deadline = Date.now() + TOTAL_MS) {
  const key = env.GEMINI_API_KEY!;
  const first = env.DOC_AI_MODEL ? [env.DOC_AI_MODEL] : [];
  const models = [...new Set([...first, ...MODELS_DEFAULT])];
  let last = '';
  for (const m of models) {
    const left = deadline - Date.now();
    if (left < 5_000) { last = 'timeout'; break; }
    let r: Response;
    try {
      r = await fetchFn(`https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(m)}:generateContent`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'x-goog-api-key': key },
        body: JSON.stringify(body),
        signal: AbortSignal.timeout(Math.min(PER_CALL_MS, left)),
      });
    } catch { last = 'timeout'; continue; }
    if (r.ok) {
      let data;
      try { data = await r.json(); } catch { last = 'timeout'; continue; }
      const cand = data?.candidates?.[0];
      const text = cand?.content?.parts?.map((p: Part) => p.text || '').join('') || '';
      if (!text) { last = 'empty'; continue; }
      if (!asJson) return { text, model: m, data: null };
      try { return { text, model: m, data: parse(text) }; } catch { last = 'badjson'; continue; }  // ตอบไม่ครบ/ขาดกลาง: ลองรุ่นถัดไป
    }
    let t = '';
    try { t = (await r.text()).slice(0, 300); } catch { /* อ่านไม่ได้ */ }
    if (r.status === 404 || r.status === 429 || r.status >= 500 || /not found|not supported/i.test(t)) { last = `${r.status}`; continue; }
    if (r.status === 400 || r.status === 403) {
      console.error('Gemini', r.status, t);
      const hasFile = JSON.stringify(body).includes('inline_data');
      throw new Error(hasFile ? 'อ่านไฟล์ที่แนบไม่ได้ ลองถ่ายใหม่ให้ชัด หรือแนบเป็น PDF' : 'AI ไม่รับคำขอนี้ ลองปรับข้อความแล้วลองใหม่');
    }
    last = `${r.status}`;
  }
  if (last === '429') throw new Error('ใช้โควตาฟรีของ Gemini เต็มชั่วคราว ลองใหม่อีกครั้งในอีกสักครู่');
  if (last === 'timeout') throw new Error('AI ใช้เวลานานเกินไป ลองใหม่อีกครั้ง หรือย่อใจความให้สั้นลง');
  if (last === 'badjson') throw new Error('AI ตอบกลับในรูปแบบที่อ่านไม่ได้ ลองอีกครั้ง');
  throw new Error('เรียก AI ไม่สำเร็จ ลองใหม่อีกครั้ง');
}

const clip = (s: unknown, n: number) => String(s ?? '').slice(0, n);

function filePart(file: unknown): Part | null {
  const f = file as { mime?: string; data?: string } | null;
  if (!f?.data) return null;
  const mime = String(f.mime || '');
  if (!/^(application\/pdf|image\/(png|jpeg|webp|heic|heif))$/.test(mime)) throw new Error('รองรับไฟล์ PDF หรือรูปภาพเท่านั้น');
  if (f.data.length > MAX_FILE_B64) throw new Error('ไฟล์ใหญ่เกิน 5 MB');
  return { inline_data: { mime_type: mime, data: f.data } };
}

// ค้นตัวอย่างหนังสือจากเว็บ (ขั้นแยก เพราะโหมด JSON ใช้ร่วมกับการค้นไม่ได้)
async function webExample(env: Env, fetchFn: typeof fetch, type: string, brief: string, deadline: number) {
  const kind = type === 'order' ? 'คำสั่งโรงเรียน' : 'บันทึกข้อความ';
  const q = `ค้นตัวอย่าง${kind}ของโรงเรียนหรือหน่วยงานราชการไทยที่ตรงกับเรื่องนี้: ${brief}
สรุปเป็นข้อความสั้นไม่เกิน 12 บรรทัด: โครงเรื่อง ลำดับย่อหน้า สำนวนที่นิยมใช้ และอ้างระเบียบหรือหนังสือสั่งการใดบ้าง (ระบุตามที่พบเท่านั้น)
ไม่ต้องคัดลอกชื่อบุคคลหรือชื่อหน่วยงานในตัวอย่าง`;
  try {
    const { text } = await gemini(env, fetchFn, {
      contents: [{ role: 'user', parts: [{ text: q }] }],
      tools: [{ google_search: {} }],
      generationConfig: { temperature: 0.2, maxOutputTokens: 4000 },
    }, false, deadline);
    return text.slice(0, 3000);
  } catch { return ''; }
}

// ---------- งานแต่ละแบบ ----------
async function doDraft(env: Env, f: typeof fetch, input: Record<string, unknown>) {
  const type = input.type === 'order' ? 'order' : 'memo';
  const brief = clip(input.brief, 3000).trim();
  const formText = clip(input.formText, 12000).trim();
  const file = filePart(input.file);
  if (brief.length < 5 && !formText && !file) throw new Error('กรุณาพิมพ์ใจความที่ต้องการอย่างน้อย 1 ประโยค');
  const deadline = Date.now() + TOTAL_MS;
  const web = input.web ? await webExample(env, f, type, brief || formText.slice(0, 500), Math.min(Date.now() + 45_000, deadline - 60_000)) : '';
  const ctx = [
    `ประเภท: ${type === 'order' ? 'คำสั่งโรงเรียน' : 'บันทึกข้อความ'}`,
    `โรงเรียน: ${clip(input.school, 150)}`,
    input.to ? `เรียน: ${clip(input.to, 200)}` : '',
    type === 'order' ? `ข้อความอำนาจ (ใช้คำต่อคำ): ${clip(input.authority, 600) || '(ไม่มี ใช้ ...)'}` : '',
    `ใจความที่ผู้ใช้ต้องการ: ${brief || '(ดูจากแบบฟอร์ม)'}`,
    formText ? `แบบฟอร์มหรือหนังสือต้นแบบที่ผู้ใช้แนบ (ใช้เป็นโครงและสำนวน เติมข้อมูลตามใจความ ห้ามคัดลอกชื่อคนในต้นแบบมาใช้ถ้าผู้ใช้ไม่ได้สั่ง):\n${formText}` : '',
    file ? 'ผู้ใช้แนบไฟล์ต้นแบบมาด้วย ใช้เป็นโครงและสำนวน' : '',
    web ? `ข้อมูลตัวอย่างจากเว็บ (ใช้เป็นแนวทางเท่านั้น):\n${web}` : '',
  ].filter(Boolean).join('\n');
  const parts: Part[] = [{ text: ctx }];
  if (file) parts.push(file);
  const { data, model } = await gemini(env, f, {
    systemInstruction: { parts: [{ text: `${STYLE}\n\n${type === 'order' ? ORDER_RULE : MEMO_RULE}\nตอบเป็น JSON ตามโครงที่กำหนดเท่านั้น` }] },
    contents: [{ role: 'user', parts }],
    generationConfig: { temperature: 0.3, maxOutputTokens: 8192, responseMimeType: 'application/json', responseSchema: type === 'order' ? ORDER_SCHEMA : MEMO_SCHEMA },
  }, true, deadline);
  return { doc: data, model, web: !!web };
}

const docOf = (v: unknown) => {
  if (!v || typeof v !== 'object' || Array.isArray(v)) throw new Error('ข้อมูลเอกสารไม่ถูกต้อง');
  return v as Record<string, unknown>;
};

async function doRevise(env: Env, f: typeof fetch, input: Record<string, unknown>) {
  const doc = docOf(input.doc);
  const type = doc?.type === 'order' ? 'order' : 'memo';
  const instruction = clip(input.instruction, 1500).trim();
  if (!instruction) throw new Error('กรุณาพิมพ์สิ่งที่ต้องการให้แก้');
  const slim = type === 'order'
    ? { subject: doc.subject, paras: doc.paras, groups: doc.groups, closing: doc.closing }
    : { subject: doc.subject, to: doc.to, paras: doc.paras, closing: doc.closing };
  const { data, model } = await gemini(env, f, {
    systemInstruction: { parts: [{ text: `${STYLE}\n\n${type === 'order' ? ORDER_RULE : MEMO_RULE}\nงานนี้คือแก้เอกสารเดิมตามคำสั่งของผู้ใช้ แก้เฉพาะที่สั่ง ส่วนอื่นคงเดิมทุกตัวอักษร คงชื่อคนและตัวเลขเดิมไว้ ในเอกสารเดิม **ข้อความ** คือตัวหนา และ __ข้อความ__ คือขีดเส้นใต้ (เครื่องหมายจัดรูปแบบของระบบ ไม่ใช่ markdown) ให้คงเครื่องหมายเหล่านี้ครอบข้อความเดิมไว้ครบทุกคู่ ถ้าแก้ถ้อยคำข้างในให้คงเครื่องหมายครอบไว้ ห้ามลบเครื่องหมายเอง เว้นแต่ผู้ใช้สั่งให้เอาตัวหนาหรือขีดเส้นใต้ออก ตอบเป็น JSON ตามโครงที่กำหนดเท่านั้น` }] },
    contents: [{ role: 'user', parts: [{ text: `เอกสารเดิม (JSON):\n${JSON.stringify(slim).slice(0, 15000)}\n\nคำสั่งแก้: ${instruction}` }] }],
    generationConfig: { temperature: 0.2, maxOutputTokens: 8192, responseMimeType: 'application/json', responseSchema: type === 'order' ? ORDER_SCHEMA : MEMO_SCHEMA },
  }, true);
  return { doc: data, model };
}

async function doProofread(env: Env, f: typeof fetch, input: Record<string, unknown>) {
  const doc = docOf(input.doc);
  const type = doc?.type === 'order' ? 'คำสั่ง' : 'บันทึกข้อความ';
  const { data, model } = await gemini(env, f, {
    systemInstruction: { parts: [{ text: `${STYLE}\n\nงานนี้คือตรวจ${type}ที่ผู้ใช้ส่งมา หา: คำสะกดผิด, คำภาษาพูดหรือไม่เป็นทางการ, ประโยคกำกวมหรือไม่สมบูรณ์, การใช้คำราชการผิด, ย่อหน้าสรุปไม่ตรงกับความประสงค์, ข้อมูลที่ยังเป็น "..." ที่ต้องเติม
แต่ละข้อ: find คือข้อความที่มีอยู่จริงในเอกสารแบบคำต่อคำ (สั้นที่สุดที่ยังไม่ซ้ำ), replace คือข้อความที่ควรแทน, reason อธิบายสั้นๆ, kind เป็น spelling/wording/format/content
ถ้าเป็นข้อมูลที่ผู้ใช้ต้องเติมเอง ให้ replace เท่ากับ find และบอกใน reason ว่าต้องเติมอะไร
ห้ามเสนอเปลี่ยนชื่อคน ชื่อหน่วยงาน ชื่อสถานที่ ตัวเลข หรือข้อเท็จจริง แต่ถ้าพบชื่อวันในสัปดาห์ไม่ตรงกับวันที่ หรือจำนวนเงินตัวเลขไม่ตรงกับตัวอักษรในวงเล็บ ให้ replace เท่ากับ find และระบุใน reason ว่าไม่ตรงกันอย่างไร ถ้าไม่พบปัญหาให้ issues เป็นรายการว่าง ตอบเป็น JSON เท่านั้น` }] },
    contents: [{ role: 'user', parts: [{ text: JSON.stringify(doc).slice(0, 15000) }] }],
    generationConfig: { temperature: 0.1, maxOutputTokens: 8192, responseMimeType: 'application/json', responseSchema: PROOF_SCHEMA },
  }, true);
  return { ...data, model };
}

async function doSummarize(env: Env, f: typeof fetch, input: Record<string, unknown>) {
  const file = filePart(input.file);
  const t = clip(input.text, 20000).trim();
  if (!file && t.length < 20) throw new Error('กรุณาแนบหนังสือ (PDF หรือรูป) หรือวางข้อความ');
  const parts: Part[] = [{ text: `หนังสือที่โรงเรียน${clip(input.school, 150)}ได้รับ${t ? `:\n${t}` : ' (ดูไฟล์แนบ)'}` }];
  if (file) parts.push(file);
  const { data, model } = await gemini(env, f, {
    systemInstruction: { parts: [{ text: `${STYLE}\n\nงานนี้คือสรุปหนังสือราชการที่โรงเรียนได้รับ ให้ผู้บริหารอ่านเข้าใจในไม่กี่วินาที
- from หน่วยงานผู้ส่ง, doc_no เลขที่หนังสือ, doc_date วันที่หนังสือ, subject เรื่อง (ตามที่ปรากฏในหนังสือ ถ้าไม่พบใส่ "")
- summary ใจความสำคัญ 2-5 ข้อ ข้อละประโยค
- actions สิ่งที่โรงเรียนต้องทำ ข้อละประโยค ถ้าแจ้งเพื่อทราบอย่างเดียวให้เป็นรายการว่าง
- deadline กำหนดส่งหรือกำหนดดำเนินการ ถ้าไม่มีใส่ ""
- memo_subject, memo_paras, memo_closing: ร่างบันทึกข้อความเสนอผู้อำนวยการเพื่อทราบ/พิจารณาหนังสือฉบับนี้ ย่อหน้าแรกขึ้นต้นด้วย "ด้วย" อ้างผู้ส่ง เลขที่ และวันที่ของหนังสือ memo_closing ขึ้นต้นด้วย "จึงเรียนมาเพื่อโปรด"
คัดลอกตัวเลข วันที่ และชื่อจากหนังสือให้ตรงทุกตัว ห้ามเดา ตอบเป็น JSON เท่านั้น` }] },
    contents: [{ role: 'user', parts }],
    generationConfig: { temperature: 0.1, maxOutputTokens: 8192, responseMimeType: 'application/json', responseSchema: SUM_SCHEMA },
  }, true);
  return { ...data, model };
}

// อ่านหนังสือเชิญ (หลายหน้าได้) คืนเฉพาะค่าที่ปรากฏ หน้าเว็บให้ผู้ใช้ตรวจก่อนเติม
async function doInvite(env: Env, f: typeof fetch, input: Record<string, unknown>) {
  const list = Array.isArray(input.files) ? input.files : [];
  if (list.length > MAX_FILES) throw new Error(`แนบได้ครั้งละไม่เกิน ${MAX_FILES} รูป`);
  const files = list.map(filePart).filter((p): p is Part => !!p);
  if (files.reduce((n, p) => n + (p.inline_data?.data.length || 0), 0) > MAX_TOTAL_B64) throw new Error('ไฟล์รวมกันใหญ่เกินไป ลองลดจำนวนรูป');
  const t = clip(input.text, 20000).trim();
  if (!files.length && t.length < 20) throw new Error('กรุณาแนบหนังสือ (รูป PDF หรือ Word)');
  const { data, model } = await gemini(env, f, {
    systemInstruction: { parts: [{ text: `งานนี้คือคัดข้อมูลจากหนังสือราชการหรือหนังสือเชิญที่โรงเรียนได้รับ ไฟล์ที่แนบทั้งหมดเป็นหนังสือฉบับเดียวกัน เรียงหน้าหรือเป็นกำหนดการแนบท้าย
- org ชื่อเต็มหน่วยงานผู้ส่ง (จากหัวหนังสือหรือท้ายหนังสือ), org_short ชื่อย่อหน่วยงาน เฉพาะเมื่อมีเขียนไว้ในหนังสือ
- doc_no เลขที่หนังสือหลังคำว่า "ที่" ไม่รวมคำว่า "ที่", doc_date วันที่ของหนังสือ
- subject ข้อความหลังคำว่า "เรื่อง" ไม่รวมคำว่า "เรื่อง"
- event ชื่องาน การอบรม การประชุม หรือการแข่งขันที่เชิญให้เข้าร่วม ใช้ชื่อเต็มตามหนังสือ ไม่รวมวันที่และสถานที่
- date_from, date_to วันแรกและวันสุดท้ายที่จัดงาน ถ้าวันเดียวให้ date_to เป็น "" ไม่ใช่กำหนดส่งใบสมัครหรือวันตอบรับ
- place สถานที่จัดงาน พร้อมอำเภอและจังหวัดถ้ามีเขียนไว้ ไม่รวมคำว่า "ณ"
- brief ใจความสำคัญ 1-2 ประโยค ภาษาราชการ เขียนให้ต่อท้ายคำว่า "แจ้งว่า" ได้พอดี ไม่ขึ้นต้นด้วย "แจ้งว่า" ไม่มีข้อมูลส่วนตัวของนักเรียน ไม่ขึ้นบรรทัดใหม่
วันที่ทุกช่องตอบเป็น YYYY-MM-DD ปีคริสต์ศักราช (พ.ศ. ลบ 543) ถ้าไม่มีวัน เดือน หรือปีครบ ให้ตอบ ""
คัดลอกตัวเลขและชื่อให้ตรงทุกตัวอักษร ช่องที่ไม่พบหรืออ่านไม่ชัดให้ตอบ "" ห้ามเดาและห้ามเติมจากความรู้ของตนเอง ตอบเป็น JSON เท่านั้น` }] },
    contents: [{ role: 'user', parts: [{ text: t ? `หนังสือที่ได้รับ:\n${t}` : 'หนังสือที่ได้รับ (ดูไฟล์แนบ)' }, ...files] }],
    generationConfig: { temperature: 0, maxOutputTokens: 4096, responseMimeType: 'application/json', responseSchema: INVITE_SCHEMA },
  }, true);
  return { ...data, model };
}

// รายชื่อบุคลากร (ตาราง staff ไม่เปิดให้อ่านจากหน้าเว็บ จึงอ่านฝั่งเซิร์ฟเวอร์หลังตรวจสิทธิ์แล้ว)
async function doStaff(env: Env, f: typeof fetch) {
  const base = env.SUPABASE_URL!, sk = env.SUPABASE_SERVICE_ROLE_KEY;
  if (!sk) throw new Error('ยังอ่านรายชื่อบุคลากรไม่ได้');
  const h = { apikey: sk, Authorization: `Bearer ${sk}` };
  const [st, ss] = await Promise.all([
    f(`${base}/rest/v1/staff?select=prefix,first_name,last_name,position,academic_rank,sort_order&active=eq.true&order=sort_order.asc`, { headers: h }),
    f(`${base}/rest/v1/school_settings?select=school_name,director_name,director_title,area_office,subdistrict,district,province&limit=1`, { headers: h }),
  ]);
  if (!st.ok || !ss.ok) throw new Error('อ่านรายชื่อบุคลากรไม่สำเร็จ');
  const rows = await st.json() as Record<string, string | null>[];
  const school = (await ss.json())?.[0] || {};
  const one = (s: unknown) => String(s ?? '').replace(/\s+/g, ' ').trim();
  const seen = new Set<string>();
  const staff = rows.filter((r) => one(r.prefix) && one(r.first_name)).map((r) => {
    const rank = one(r.academic_rank);
    const pos = one(r.position).replace(/\s*คศ\.?\s*\d+\s*$/, '').trim();
    return {
      name: `${one(r.prefix)}${one(r.first_name)} ${one(r.last_name)}`.trim(),
      signPosition: rank ? `ครู วิทยฐานะ${rank.startsWith('ครู') ? rank : `ครู${rank}`}` : pos,
      tablePosition: rank || pos,
    };
  }).filter((s) => !seen.has(s.name) && seen.add(s.name));
  return { staff, school };
}

// ---------- ทางเข้า ----------
export async function handle(req: Request, env: Env, fetchFn: typeof fetch = fetch) {
  if (req.method === 'OPTIONS') return new Response('ok', { headers: CORS });
  if (req.method !== 'POST') return json({ error: 'ใช้ได้เฉพาะ POST' }, 405);

  const auth = req.headers.get('Authorization') || '';
  const base = env.SUPABASE_URL, anon = env.SUPABASE_ANON_KEY;
  if (!auth.startsWith('Bearer ') || !base || !anon) return json({ error: 'กรุณาเข้าสู่ระบบก่อน' }, 401);
  const me = await fetchFn(`${base}/auth/v1/user`, { headers: { Authorization: auth, apikey: anon } });
  if (!me.ok) return json({ error: 'เซสชันหมดอายุ กรุณาเข้าสู่ระบบใหม่' }, 401);
  const uid = (await me.json()).id;
  const pr = await fetchFn(`${base}/rest/v1/profiles?id=eq.${encodeURIComponent(uid)}&select=role`, { headers: { Authorization: auth, apikey: anon } });
  const role = pr.ok ? (await pr.json())?.[0]?.role : null;
  if (role !== 'teacher' && role !== 'admin') return json({ error: 'บัญชีนี้ยังไม่ได้รับอนุมัติให้ใช้งาน' }, 403);

  let input: Record<string, unknown>;
  try { input = await req.json(); } catch { return json({ error: 'ข้อมูลไม่ถูกต้อง' }, 400); }
  const action = String(input.action || '');
  if (action !== 'staff' && !env.GEMINI_API_KEY) return json({ error: 'ยังไม่ได้ตั้งค่า GEMINI_API_KEY ใน Supabase' }, 500);
  try {
    if (action === 'draft') return json(await doDraft(env, fetchFn, input));
    if (action === 'revise') return json(await doRevise(env, fetchFn, input));
    if (action === 'proofread') return json(await doProofread(env, fetchFn, input));
    if (action === 'summarize') return json(await doSummarize(env, fetchFn, input));
    if (action === 'invite') return json(await doInvite(env, fetchFn, input));
    if (action === 'staff') return json(await doStaff(env, fetchFn));
    return json({ error: 'คำสั่งไม่ถูกต้อง' }, 400);
  } catch (e) {
    const msg = e instanceof SyntaxError ? 'AI ตอบกลับในรูปแบบที่อ่านไม่ได้ ลองอีกครั้ง'
      : e instanceof TypeError ? 'ข้อมูลไม่ครบ ลองใหม่อีกครั้ง' : (e as Error).message;
    return json({ error: msg }, 502);
  }
}

// deno-lint-ignore no-explicit-any
const D = (globalThis as any).Deno;
if (D?.serve) D.serve((req: Request) => handle(req, D.env.toObject()));
