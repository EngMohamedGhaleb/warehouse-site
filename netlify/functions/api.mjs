import { getStore } from "@netlify/blobs";
import XLSX from "xlsx";
import crypto from "node:crypto";

export const config = { path: "/api/*" };

const PASS = () => process.env.ADMIN_PASSWORD;
const SECRET = () => process.env.SESSION_SECRET || "s:" + PASS();
const sign = (t) => crypto.createHmac("sha256", SECRET()).update(t).digest("hex");
const mkToken = () => { const e = String(Date.now() + 7 * 864e5); return e + "." + sign(e); };
const okToken = (t) => {
  const [e, s] = (t || "").split(".");
  if (!PASS() || !e || !s || Date.now() > +e) return false;
  const a = Buffer.from(s), b = Buffer.from(sign(e));
  return a.length === b.length && crypto.timingSafeEqual(a, b);
};
const json = (d, status = 200) =>
  new Response(JSON.stringify(d), { status, headers: { "content-type": "application/json", "cache-control": "no-store" } });
const uid = () => crypto.randomUUID().replace(/-/g, "").slice(0, 12);
const IMG = /^[a-f0-9]{12}$/;

// ---- قراءة ملف Excel: رمز السلعة + المستودعات + كمية الرصيد ----
const nz = (s) => String(s).replace(/\s+/g, " ").trim().replace(/ة/g, "ه").replace(/[أإآ]/g, "ا");
function parseXlsx(buf) {
  const wb = XLSX.read(buf, { type: "buffer" });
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

export default async (req) => {
  const url = new URL(req.url);
  const path = url.pathname.replace(/^\/api\/?/, "").split("/");
  const r = path[0];
  const s = getStore({ name: "wh", consistency: "strong" });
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
      if (PASS() && b.password === PASS()) return json({ token: mkToken() });
      return json({ error: PASS() ? "كلمة المرور غير صحيحة" : "لم يتم ضبط ADMIN_PASSWORD في Netlify" }, 401);
    }

    // ---- المدير فقط ----
    const tok = (req.headers.get("authorization") || "").replace("Bearer ", "");
    if (!okToken(tok)) return json({ error: "غير مصرح — سجّل الدخول" }, 401);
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
      const wh = db.whs.find((w) => w.id === url.searchParams.get("wh"));
      if (!wh) throw new Error("المستودع غير موجود");
      const name = url.searchParams.get("name") || "file.xlsx";
      const commit = url.searchParams.get("commit") === "1";
      if (!/\.xlsx?$/i.test(name)) throw new Error("يُسمح بملفات Excel فقط (xlsx / xls)");
      const buf = Buffer.from(await req.arrayBuffer());
      if (!buf.length || buf.length > 5 * 1024 * 1024) throw new Error("حجم الملف غير مقبول (الحد 5MB)");
      const sig = buf.subarray(0, 2).toString("hex");
      if (sig !== "504b" && sig !== "d0cf") throw new Error("الملف ليس بصيغة Excel صالحة");
      const P = parseXlsx(buf);
      const log = { id: uid(), wh: wh.name, file: name, rows: P.total, at: new Date().toISOString() };
      if (P.errors.length) {
        db.log = [{ ...log, matched: 0, updated: 0, unknown: 0, status: "فشل" }, ...db.log].slice(0, 100);
        await save();
        return json({ ok: false, errors: P.errors.slice(0, 50) });
      }
      const codes = new Set(wh.prods.map((p) => p.code.toUpperCase()));
      let matched = 0, updated = 0, absent = 0;
      const next = wh.prods.map((p) => {
        const o = P.map.get(p.code.toUpperCase());
        o ? matched++ : absent++;
        const n = o || { n: 0, c: 0, u: 0 };
        if (n.n !== p.inv.n || n.c !== p.inv.c || n.u !== p.inv.u) updated++;
        return n;
      });
      const unknown = [...P.map.keys()].filter((k) => !codes.has(k));
      if (commit) {
        wh.prods.forEach((p, i) => (p.inv = next[i]));
        wh.updated = new Date().toISOString();
        db.log = [{ ...log, matched, updated, unknown: unknown.length, status: "نجح" }, ...db.log].slice(0, 100);
        await save();
      }
      return json({ ok: true, rows: P.total, ignored: P.ignored, matched, updated, absent, unknownCount: unknown.length, unknown: unknown.slice(0, 300) });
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
};
