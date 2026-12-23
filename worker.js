import * as XLSX from "xlsx";

let ENV = {};
const enc = new TextEncoder();
const PASS = () => ENV.ADMIN_PASSWORD;
const hex = (b) => [...new Uint8Array(b)].map((x) => x.toString(16).padStart(2, "0")).join("");
const sign = async (t) => {
  const k = await crypto.subtle.importKey("raw", enc.encode(ENV.SESSION_SECRET || "s:" + PASS()), { name: "HMAC", hash: "SHA-256" }, false, ["sign"]);
  return hex(await crypto.subtle.sign("HMAC", k, enc.encode(t)));
};
const same = (a, b) => { if (a.length !== b.length) return false; let d = 0; for (let i = 0; i < a.length; i++) d |= a.charCodeAt(i) ^ b.charCodeAt(i); return d === 0; };
const mkToken = async () => { const e = String(Date.now() + 7 * 864e5); return e + "." + (await sign(e)); };
const okToken = async (t) => {
  const [e, s] = (t || "").split(".");
  if (!PASS() || !e || !s || Date.now() > +e) return false;
  return same(s, await sign(e));
};
const json = (d, status = 200) =>
  new Response(JSON.stringify(d), { status, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const uid = () => crypto.randomUUID().replace(/-/g, "").slice(0, 12);
const IMG = /^[a-f0-9]{12}$/;

// ---- قراءة ملف Excel: رمز السلعة + المستودعات + كمية الرصيد ----
const nz = (s) => String(s).replace(/\s+/g, " ").trim().replace(/ة/g, "ه").replace(/[أإآ]/g, "ا");
function parseXlsx(buf) {
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets["Query Report"] || wb.Sheets[wb.SheetNames[0]];
  if (!ws) throw new Error("الملف لا يحتوي على ورقة عمل");
  return parseRows(XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" }));
}
export function parseRows(rows) {
  const hi = rows.findIndex((r) => r.some((c) => nz(c) === nz("رمز السلعة")));
  if (hi < 0) throw new Error("لم يتم العثور على عمود «رمز السلعة»");
  const h = rows[hi].map(nz);
  const ci = h.indexOf(nz("رمز السلعة"));
  const wi = h.findIndex((x) => x.includes(nz("المستودع")));
  const bi = h.findIndex((x) => x.includes(nz("كمية الرصيد")));
  if (wi < 0) throw new Error("لم يتم العثور على عمود «المستودعات»");
  if (bi < 0) throw new Error("لم يتم العثور على عمود «كمية الرصيد»");
  const map = new Map(), seen = new Set(), errors = [];
  let total = 0, ignored = 0;
  rows.slice(hi + 1).forEach((r, i) => {
    const code = String(r[ci]).trim();
    if (!code) return;
    total++;
    const w = String(r[wi]).trim();
    const st = w.includes("جديد") ? "n" : w.includes("نظيف") ? "c" : w.includes("مستعمل") ? "u" : null;
    if (!st) { ignored++; return; }
    const line = hi + i + 2, raw = String(r[bi]).replace(/,/g, "").trim();
    const q = Number(raw);
    if (raw === "" || !isFinite(q)) { errors.push(`سطر ${line}: كمية الرصيد غير صحيحة للكود ${code}`); return; }
    const k = code.toUpperCase(), dk = k + "|" + st + "|" + w;
    if (seen.has(dk)) { errors.push(`سطر ${line}: الكود ${code} مكرر في نفس المستودع «${w}»`); return; }
    seen.add(dk);
    const o = map.get(k) || { n: 0, c: 0, u: 0 };
    o[st] += q;
    map.set(k, o);
  });
  return { map, total, ignored, errors };
}

async function handle(req, env) {
  ENV = env;
  const url = new URL(req.url);
  const path = url.pathname.replace(/^\/api\/?/, "").split("/");
  const r = path[0];
  if (!env.WH) return json({ error: "لم يتم ربط مخزن KV باسم WH في إعدادات المشروع" }, 500);
  const kv = env.WH;
  const s = {
    get: (k) => kv.get(k, "json"),
    setJSON: (k, v) => kv.put(k, JSON.stringify(v)),
    set: (k, v, o) => kv.put(k, v, { metadata: o?.metadata }),
    delete: (k) => kv.delete(k),
    getWithMetadata: async (k) => { const x = await kv.getWithMetadata(k, "arrayBuffer"); return x.value ? { data: x.value, metadata: x.metadata } : null; },
  };
  const load = async () => (await s.get("db", { type: "json" })) || { site: "المستودعات", whs: [], log: [] };
  try {
    // ---- عام ----
    if (req.method === "GET" && r === "db") {
      const db = await load();
      return json({ site: db.site, whs: db.whs });
    }
    if (req.method === "GET" && r === "img") {
      if (!IMG.test(path[1] || "")) return new Response("", { status: 404 });
      const x = await s.getWithMetadata("img:" + path[1], { type: "arrayBuffer" });
      if (!x) return new Response("", { status: 404 });
      return new Response(x.data, {
        headers: { "content-type": x.metadata?.type || "image/jpeg", "cache-control": "public, max-age=31536000, immutable" },
      });
    }
    if (r === "login" && req.method === "POST") {
      const b = await req.json();
      if (PASS() && b.password === PASS()) return json({ token: await mkToken() });
      return json({ error: PASS() ? "كلمة المرور غير صحيحة" : "لم يتم ضبط ADMIN_PASSWORD في Netlify" }, 401);
    }

    // ---- المدير فقط ----
    const tok = (req.headers.get("authorization") || "").replace("Bearer ", "");
    if (!(await okToken(tok))) return json({ error: "غير مصرح — سجّل الدخول" }, 401);
    const db = await load();
    const save = () => s.setJSON("db", db);

    if (r === "log") return json(db.log);

    if (r === "upload" && req.method === "POST") {
      const type = req.headers.get("content-type") || "";
      if (!/^image\/(jpeg|png|webp)$/.test(type)) throw new Error("نوع الصورة غير مسموح");
      const buf = await req.arrayBuffer();
      if (!buf.byteLength || buf.byteLength > 5 * 1024 * 1024) throw new Error("حجم الصورة غير مقبول (الحد 5MB)");
      const id = uid();
      await s.set("img:" + id, buf, { metadata: { type } });
      return json({ id });
    }

    if (r === "excel" && req.method === "POST") {
      const all = url.searchParams.get("wh") === "all";
      const targets = all ? db.whs : db.whs.filter((w) => w.id === url.searchParams.get("wh"));
      if (!targets.length) throw new Error(all ? "لا توجد مستودعات للتحديث" : "المستودع غير موجود");
      const name = url.searchParams.get("name") || "file.xlsx";
      const commit = url.searchParams.get("commit") === "1";
      if (!/\.xlsx?$/i.test(name)) throw new Error("يُسمح بملفات Excel فقط (xlsx / xls)");
      const buf = new Uint8Array(await req.arrayBuffer());
      if (!buf.length || buf.length > 5 * 1024 * 1024) throw new Error("حجم الملف غير مقبول (الحد 5MB)");
      const sig = hex(buf.subarray(0, 2));
      if (sig !== "504b" && sig !== "d0cf") throw new Error("الملف ليس بصيغة Excel صالحة");
      const P = parseXlsx(buf);
      const log = { id: uid(), wh: all ? "كل المستودعات" : targets[0].name, file: name, rows: P.total, at: new Date().toISOString() };
      if (P.errors.length) {
        db.log = [{ ...log, matched: 0, updated: 0, unknown: 0, status: "فشل" }, ...db.log].slice(0, 100);
        await save();
        return json({ ok: false, errors: P.errors.slice(0, 50) });
      }
      const codes = new Set(targets.flatMap((w) => w.prods.map((p) => p.code.toUpperCase())));
      let matched = 0, updated = 0, absent = 0;
      const plan = targets.map((w) => {
        let m = 0, u = 0;
        const next = w.prods.map((p) => {
          const o = P.map.get(p.code.toUpperCase());
          o ? m++ : absent++;
          const n = o || { n: 0, c: 0, u: 0 };
          if (n.n !== p.inv.n || n.c !== p.inv.c || n.u !== p.inv.u) u++;
          return n;
        });
        matched += m; updated += u;
        return { w, next, name: w.name, matched: m, updated: u, total: w.prods.length };
      });
      const unknown = [...P.map.keys()].filter((k) => !codes.has(k));
      if (commit) {
        const now = new Date().toISOString();
        plan.forEach(({ w, next }) => { w.prods.forEach((p, i) => (p.inv = next[i])); w.updated = now; });
        db.log = [{ ...log, matched, updated, unknown: unknown.length, status: "نجح" }, ...db.log].slice(0, 100);
        await save();
      }
      return json({
        ok: true, rows: P.total, ignored: P.ignored, matched, updated, absent,
        unknownCount: unknown.length, unknown: unknown.slice(0, 300),
        perWh: plan.map(({ name, matched, updated, total }) => ({ name, matched, updated, total })),
      });
    }

    if (r === "admin" && req.method === "POST") {
      const b = await req.json();
      const wh = db.whs.find((w) => w.id === b.wh);
      const need = () => { if (!wh) throw new Error("المستودع غير موجود"); };
      const nm = () => { const v = String(b.name || "").trim(); if (!v) throw new Error("الاسم مطلوب"); return v.slice(0, 100); };
      const delImgs = async (p) => { for (const i of p.imgs) await s.delete("img:" + i); };
      switch (b.op) {
        case "site": db.site = nm(); break;
        case "whAdd": db.whs.push({ id: uid(), name: nm(), cats: [], prods: [], updated: null }); break;
        case "whRename": need(); wh.name = nm(); break;
        case "whDel": need(); for (const p of wh.prods) await delImgs(p); db.whs = db.whs.filter((w) => w !== wh); break;
        case "catAdd": need(); wh.cats.push({ id: uid(), name: nm() }); break;
        case "catRename": { need(); const c = wh.cats.find((x) => x.id === b.id); if (!c) throw new Error("المجموعة غير موجودة"); c.name = nm(); break; }
        case "catDel": need(); wh.prods.forEach((p) => { if (p.cat === b.id) p.cat = null; }); wh.cats = wh.cats.filter((c) => c.id !== b.id); break;
        case "prodSave": {
          need();
          const code = String(b.code || "").trim(), name = String(b.name || "").trim();
          if (!code || !name) throw new Error("اسم الصنف وكوده مطلوبان");
          if (wh.prods.some((p) => p.id !== b.id && p.code.toUpperCase() === code.toUpperCase())) throw new Error("كود الصنف مستخدم مسبقاً في هذا المستودع");
          const desc = String(b.desc || "").trim().slice(0, 500);
          const imgs = (b.images || []).filter((x) => IMG.test(x));
          const cat = wh.cats.some((c) => c.id === b.cat) ? b.cat : null;
          const p = b.id && wh.prods.find((x) => x.id === b.id);
          if (p) {
            for (const i of p.imgs) if (!imgs.includes(i)) await s.delete("img:" + i);
            Object.assign(p, { code, name, cat, imgs, desc });
          } else wh.prods.push({ id: uid(), code, name, cat, imgs, desc, inv: { n: 0, c: 0, u: 0 } });
          break;
        }
        case "prodDel": { need(); const p = wh.prods.find((x) => x.id === b.id); if (p) { await delImgs(p); wh.prods = wh.prods.filter((x) => x !== p); } break; }
        default: throw new Error("عملية غير معروفة");
      }
      await save();
      return json({ ok: true });
    }
    return json({ error: "غير موجود" }, 404);
  } catch (e) {
    return json({ error: e.message || "خطأ غير متوقع" }, 400);
  }
}

export default { fetch: handle };
