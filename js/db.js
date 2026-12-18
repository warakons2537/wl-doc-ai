// ชั้นข้อมูล: ล็อกอิน, ประวัติเอกสาร (ตาราง docai_documents), เรียก AI ผ่าน Edge Function doc-ai
import { SUPABASE_URL, SUPABASE_KEY } from './config.js';

const thaiError = (e) => {
  const m = String(e?.message || e);
  if (/row-level security|permission denied/i.test(m)) return new Error('ไม่มีสิทธิ์บันทึกข้อมูลส่วนนี้');
  if (/Invalid login credentials/i.test(m)) return new Error('อีเมลหรือรหัสผ่านไม่ถูกต้อง');
  if (/Email not confirmed/i.test(m)) return new Error('ยังไม่ได้ยืนยันอีเมล กรุณาเปิดลิงก์ในอีเมลก่อน');
  if (/Failed to fetch|NetworkError|Load failed/i.test(m)) return new Error('เชื่อมต่ออินเทอร์เน็ตไม่ได้ ลองใหม่อีกครั้ง');
  if (/JWT expired|invalid JWT|refresh token/i.test(m)) return new Error('เซสชันหมดอายุ กรุณาออกจากระบบแล้วเข้าใหม่');
  return e instanceof Error ? e : new Error(m);
};

export const client = window.supabase?.createClient(SUPABASE_URL, SUPABASE_KEY) || null;

const run = async (p) => { const { data, error } = await p; if (error) throw thaiError(error); return data; };

export async function session() { return (await client.auth.getSession()).data.session; }
export async function signIn(email, password) {
  const { error } = await client.auth.signInWithPassword({ email, password });
  if (error) throw thaiError(error);
}
export const signOut = () => client.auth.signOut();
export async function myProfile(uid) {
  return (await run(client.from('profiles').select('id,full_name,role').eq('id', uid).limit(1)))[0] || null;
}

// ---------- ประวัติเอกสาร ----------
// เฉพาะเอกสารของผู้ใช้เอง (ผู้ดูแลระบบอ่านของทุกคนได้ตามสิทธิ์ในฐานข้อมูล แต่หน้านี้แสดงเฉพาะของตนเอง)
export const listDocs = (uid) => run(client.from('docai_documents').select('id,doc_type,subject,updated_at,kind:data->>type').eq('created_by', uid).order('updated_at', { ascending: false }).limit(200));
export async function getDoc(id) { return (await run(client.from('docai_documents').select('*').eq('id', id).limit(1)))[0] || null; }
// ชุดขออนุมัติใช้เงิน (type 'claim') เก็บเป็น doc_type 'memo' (ตารางรับเฉพาะ memo/order) แยกด้วย data.type
export async function saveDoc(id, doc, subject = doc.subject) {
  const row = { doc_type: doc.type === 'order' ? 'order' : 'memo', subject: String(subject || '').slice(0, 300), data: doc };
  if (id) {
    const got = (await run(client.from('docai_documents').update(row).eq('id', id).select('id')))[0]?.id;
    if (got) return got;              // แถวถูกลบจากเครื่องอื่น: บันทึกเป็นเอกสารใหม่แทน ไม่ให้งานหาย
  }
  return (await run(client.from('docai_documents').insert(row).select('id')))[0].id;
}
export const deleteDoc = (id) => run(client.from('docai_documents').delete().eq('id', id));

// ---------- AI ----------
export async function ai(action, payload = {}) {
  const { data, error } = await client.functions.invoke('doc-ai', { body: { action, ...payload } });
  if (error) {
    let msg = '';
    try { msg = (await error.context?.json?.())?.error || ''; } catch { /* อ่านข้อความผิดพลาดไม่ได้ */ }
    if (!msg && (error.name === 'FunctionsFetchError' || !navigator.onLine || /Failed to fetch|NetworkError|Load failed|Failed to send/i.test(error.message))) msg = 'เชื่อมต่ออินเทอร์เน็ตไม่ได้ ลองใหม่อีกครั้ง';
    if (!msg && /JWT expired|invalid JWT/i.test(error.message)) msg = 'เซสชันหมดอายุ กรุณาออกจากระบบแล้วเข้าใหม่';
    throw new Error(msg || 'เรียก AI ไม่สำเร็จ ลองใหม่อีกครั้ง');
  }
  if (data?.error) throw new Error(data.error);
  return data;
}
