/**
 * خادم طلبات الكتالوج — إدارة أعمالي
 * يحفظ طلبات الزبائن فور إرسالها في Google Sheets، ويقدّم الكتالوج المنشور من التطبيق.
 * تصميم وبرمجة: م. ماجد الرميمي
 * لا تغيّر السطر التالي: مفتاح المالك الذي يربط هذا الخادم بتطبيقك.
 */
const OWNER_KEY = "__KEY__";
const SHEET_NAME = "الطلبات";

function _json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function _props() { return PropertiesService.getScriptProperties(); }
function _r3(n) { return Math.round((+n || 0) * 1000) / 1000; }
function _clean(s, n) { return String(s == null ? "" : s).replace(/[\u0000-\u001f\u007f]/g, " ").trim().slice(0, n || 200); }

function _catFile(biz) {
  const pk = biz ? "CAT_FILE_" + biz : "CAT_FILE"; const id = _props().getProperty(pk);
  if (id) { try { return DriveApp.getFileById(id); } catch (e) {} }
  const f = DriveApp.createFile(biz ? "idarat-catalog-" + biz + ".json" : "idarat-catalog.json", "{}", MimeType.PLAIN_TEXT);
  _props().setProperty(pk, f.getId());
  return f;
}
function _catalog(biz) {
  let c = {}; try { c = JSON.parse(_catFile(biz || "").getBlob().getDataAsString() || "{}"); } catch (e) { c = {}; }
  if (biz && !c.products) { const m = _catalog(""); if (m.biz === biz) return m; }
  return c;
}

function _sheet() {
  const pr = _props(); let ss = null; const ssId = pr.getProperty("SS");
  if (ssId) { try { ss = SpreadsheetApp.openById(ssId); } catch (e) {} }
  if (!ss) { ss = SpreadsheetApp.create("طلبات الكتالوج — إدارة أعمالي"); pr.setProperty("SS", ss.getId()); }
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["رقم الطلب", "التاريخ", "المحل", "المستلم", "الهاتف", "المنطقة", "العنوان", "الدفع", "المجموع", "التوصيل", "الإجمالي", "الأصناف", "ملاحظات", "id", "json"]);
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ---------- كتالوج مستقل لكل شركة + الزوار الآن + إحصاءات يومية (الإصدار 3 من الخادم) ---------- */
function _day(ts) { return Utilities.formatDate(new Date(ts || Date.now()), "Asia/Muscat", "yyyy-MM-dd"); }
function _sk(biz, d) { return "st_" + (biz || "_") + "_" + d; }
function _stats(biz, d) { try { return JSON.parse(_props().getProperty(_sk(biz, d)) || "{}"); } catch (e) { return {}; } }
function _trim(m, n) { const k = Object.keys(m || {}); if (k.length <= n) return m || {}; k.sort(function (a, b) { return m[b] - m[a]; }); const o = {}; k.slice(0, n).forEach(function (x) { o[x] = m[x]; }); return o; }
function _statsSave(biz, d, s) { s.a = _trim(s.a, 100); s.k = _trim(s.k, 40); _props().setProperty(_sk(biz, d), JSON.stringify(s)); }
function _statsClean() {
  try { const lim = _day(Date.now() - 40 * 864e5); const pr = _props(); pr.getKeys().forEach(function (k) { if (k.indexOf("st_") === 0 && k.slice(-10) < lim) pr.deleteProperty(k); }); } catch (e) {}
}
function _statBump(biz, f, amt) { const d = _day(); const s = _stats(biz, d); s[f] = (s[f] || 0) + 1; if (amt) s[f + "v"] = _r3((s[f + "v"] || 0) + amt); _statsSave(biz, d, s); }
function _statsFor(bizs, d) {
  if (bizs.length === 1) return _stats(bizs[0], d);
  const o = { u: 0, s: 0, r: 0, c: 0, o: 0, ov: 0, p: 0, a: {}, k: {} };
  bizs.forEach(function (b) { const s = _stats(b, d); ["u", "s", "r", "c", "o", "p"].forEach(function (f) { o[f] += s[f] || 0; }); o.ov = _r3(o.ov + (s.ov || 0));
    ["a", "k"].forEach(function (f) { Object.keys(s[f] || {}).forEach(function (x) { o[f][x] = (o[f][x] || 0) + s[f][x]; }); }); });
  return o;
}
function _liveMap(cache, now) {
  let live = {}; try { live = JSON.parse(cache.get("live") || "{}"); } catch (e) {}
  Object.keys(live).forEach(function (k) { if (now - live[k].at > 120000) delete live[k]; });
  return live;
}
function _hb(b) {
  const sid = _clean(b.sid, 40); if (!sid) return _json({ ok: false, error: "sid" });
  const lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return _json({ ok: true, busy: true });
  try {
    const now = Date.now(); const cache = CacheService.getScriptCache(); const live = _liveMap(cache, now); const biz = _clean(b.biz, 40);
    if (b.ev === "leave") delete live[sid];
    else {
      const prev = live[sid] || { start: now };
      live[sid] = { start: prev.start, at: now, biz: biz, shop: _clean(b.shop, 60), lang: b.lang === "en" ? "en" : "ar", dev: _clean(b.dev, 16), os: _clean(b.os, 16),
        cat: _clean(b.cat, 60), q: _clean(b.q, 60), step: _clean(b.step, 16), n: Math.max(0, Math.min(9999, +b.n || 0)), items: Math.max(0, Math.min(999, +b.items || 0)), tot: _r3(b.tot), ret: !!b.ret, src: _clean(b.src, 16) };
    }
    const ks = Object.keys(live);
    if (ks.length > 250) { ks.sort(function (x, y) { return live[y].at - live[x].at; }); ks.slice(250).forEach(function (k) { delete live[k]; }); }
    cache.put("live", JSON.stringify(live), 900);
    const d = _day(now); const st = _stats(biz, d); let ch = false;
    if (b.ev === "open") { st.s = (st.s || 0) + 1; if (b.first) st.u = (st.u || 0) + 1; if (b.ret && b.first) st.r = (st.r || 0) + 1; ch = true; if (Math.random() < 0.03) _statsClean(); }
    const n = Object.keys(live).filter(function (k) { return live[k].biz === biz; }).length; if (n > (st.p || 0)) { st.p = n; ch = true; }
    (b.adds || []).slice(0, 60).forEach(function (id) { id = _clean(id, 40); if (id) { st.a = st.a || {}; st.a[id] = (st.a[id] || 0) + 1; ch = true; } });
    const q = _clean(b.qd, 40); if (q) { st.k = st.k || {}; st.k[q] = (st.k[q] || 0) + 1; ch = true; }
    if (b.cartStart) { st.c = (st.c || 0) + 1; ch = true; }
    if (ch) _statsSave(biz, d, st);
    return _json({ ok: true });
  } finally { lock.releaseLock(); }
}
function _live(p) {
  if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const one = _clean(p.b, 40); let bizs = one ? [one] : String(p.bs || "").split(",").map(function (x) { return _clean(x, 40); }).filter(function (x) { return x; }).slice(0, 40);
  if (!one) bizs.push("");
  const now = Date.now(); const live = _liveMap(CacheService.getScriptCache(), now); const out = [];
  Object.keys(live).forEach(function (k) { const x = live[k]; if (now - x.at <= 75000 && (!one || x.biz === one)) { x.sid = k.slice(-6); out.push(x); } });
  out.sort(function (a, b) { return (b.items > 0) - (a.items > 0) || a.start - b.start; });
  const days = []; for (let i = 6; i >= 0; i--) { const d = _day(now - i * 864e5); const s = _statsFor(bizs, d); days.push({ d: d, u: s.u || 0, s: s.s || 0, o: s.o || 0, ov: s.ov || 0, c: s.c || 0, p: s.p || 0 }); }
  return _json({ ok: true, v: 3, now: now, live: out, today: _statsFor(bizs, _day(now)), days: days });
}

/* ---------- منصة الشركاء: طلبات الانضمام، بوابة التاجر، منتجات التجار (الإصدار 4 من الخادم) ---------- */
function _shN(name, head) {
  const pr = _props(); let ss = null; const ssId = pr.getProperty("SS");
  if (ssId) { try { ss = SpreadsheetApp.openById(ssId); } catch (e) {} }
  if (!ss) { _sheet(); ss = SpreadsheetApp.openById(pr.getProperty("SS")); }
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); }
  return sh;
}
function _rows(sh, col, since, lim) {
  const n = sh.getLastRow(); if (n < 2) return [];
  const from = Math.max(2, n - (lim || 800) + 1); const out = [];
  sh.getRange(from, col, n - from + 1, 1).getValues().forEach(function (r) { try { const o = JSON.parse(r[0]); if ((o.ts || 0) > since) out.push(o); } catch (x) {} });
  return out;
}
function _rate(key, max, sec) { const c = CacheService.getScriptCache(); const n = +(c.get(key) || 0); if (n >= max) return false; c.put(key, String(n + 1), sec); return true; }
function _apply(a) {
  const type = a.type === "investor" ? "investor" : "merchant";
  const name = _clean(a.name, 80), phone = _clean(a.phone, 30).replace(/[^\d+]/g, "").slice(0, 20);
  if (!name || phone.replace(/\D/g, "").length < 7) return _json({ ok: false, error: "contact" });
  if (!_rate("ap_" + phone, 3, 3600)) return _json({ ok: false, error: "rate" });
  const rec = { id: Utilities.getUuid(), ts: Date.now(), type: type, biz: _clean(a.biz, 40), name: name, phone: phone, email: _clean(a.email, 80), city: _clean(a.city, 60),
    brand: _clean(a.brand, 80), category: _clean(a.category, 80), about: _clean(a.about, 600), link: _clean(a.link, 200), amount: Math.max(0, Math.min(1e9, +a.amount || 0)), lang: a.lang === "en" ? "en" : "ar" };
  _shN("طلبات الشراكة", ["التاريخ", "النوع", "الاسم", "الهاتف", "البريد", "المدينة", "العلامة/النشاط", "المبلغ", "نبذة", "id", "json"])
    .appendRow([new Date(), type === "investor" ? "مستثمر" : "تاجر", name, "'" + phone, rec.email, rec.city, rec.brand || rec.category, rec.amount || "", rec.about, rec.id, JSON.stringify(rec)]);
  try { const cat = _catalog(rec.biz); if (cat.notify) { const to = cat.notifyTo || Session.getEffectiveUser().getEmail();
    if (to) MailApp.sendEmail(to, (type === "investor" ? "💼 طلب استثمار جديد — " : "🛍️ طلب انضمام تاجر — ") + name, [ "الاسم: " + name, "الهاتف: " + phone, rec.city ? "المدينة: " + rec.city : "", rec.brand ? "العلامة/النشاط: " + rec.brand : "", rec.amount ? "المبلغ المقترح: " + rec.amount + " ر.ع" : "", rec.about ? "نبذة: " + rec.about : "", "", "افتح «إدارة أعمالي» ← المبيعات ← الشركاء والتجار للموافقة." ].filter(String).join("\n")); } } catch (e) {}
  return _json({ ok: true });
}
function _mget(token) { token = _clean(token, 40); if (!token) return null; try { return JSON.parse(_props().getProperty("M_" + token) || "null"); } catch (e) { return null; } }
function _mreg(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const pr = _props(); let old = []; try { old = JSON.parse(pr.getProperty("MLIST") || "[]"); } catch (e) {}
  const now = []; (b.merchants || []).slice(0, 300).forEach(function (m) {
    const t = _clean(m.token, 40); if (t.length < 16) return; now.push(t);
    const prev = _mget(t) || {}; const s = JSON.stringify({ name: _clean(m.name, 80), brand: _clean(m.brand, 80), biz: _clean(m.biz, 40), active: m.active !== false, model: m.model === "price" ? "price" : "commission", rate: +m.rate || 0,
      st: m.st || {}, items: (m.items || []).slice(0, 80), pays: (m.pays || []).slice(0, 12), pend: (prev.pend || []).filter(function (x) { return (m.seen || 0) < x.ts; }).slice(-30), at: Date.now() });
    pr.setProperty("M_" + t, s.length > 8800 ? JSON.stringify({ name: _clean(m.name, 80), brand: _clean(m.brand, 80), biz: _clean(m.biz, 40), active: m.active !== false, model: m.model, rate: +m.rate || 0, st: m.st || {}, items: (m.items || []).slice(0, 25), pays: [], pend: [], at: Date.now() }) : s);
  });
  old.forEach(function (t) { if (now.indexOf(t) < 0) pr.deleteProperty("M_" + t); });
  pr.setProperty("MLIST", JSON.stringify(now));
  return _json({ ok: true, n: now.length });
}
function _msub(b) {
  const t = _clean(b.token, 40); const m = _mget(t); if (!m || m.active === false) return _json({ ok: false, error: "token" });
  if (!_rate("ms_" + t, 40, 3600)) return _json({ ok: false, error: "rate" });
  const p = b.prod || {}; const name = _clean(p.name, 100); if (!name) return _json({ ok: false, error: "name" });
  const img = String(p.img || ""); let imgId = "";
  if (img) { if (img.length > 420000 || img.indexOf("data:image/") !== 0) return _json({ ok: false, error: "img" }); imgId = DriveApp.createFile("idarat-msub-" + Date.now() + ".txt", img, MimeType.PLAIN_TEXT).getId(); }
  const rec = { id: Utilities.getUuid(), ts: Date.now(), token: t, biz: m.biz || "", name: name, nameEn: _clean(p.nameEn, 100), price: Math.max(0, +p.price || 0), qty: Math.max(0, Math.floor(+p.qty || 0)),
    unit: _clean(p.unit, 30), category: _clean(p.category, 60), desc: _clean(p.desc, 600), sku: _clean(p.sku, 40), imgId: imgId };
  _shN("منتجات التجار", ["التاريخ", "التاجر", "المنتج", "السعر", "الكمية", "القسم", "id", "json"]).appendRow([new Date(), m.brand || m.name, name, rec.price, rec.qty, rec.category, rec.id, JSON.stringify(rec)]);
  const pr = _props(); const cur = _mget(t); cur.pend = (cur.pend || []).concat([{ ts: rec.ts, name: name, price: rec.price, qty: rec.qty }]).slice(-30); const s = JSON.stringify(cur); if (s.length < 8800) pr.setProperty("M_" + t, s);
  return _json({ ok: true, id: rec.id });
}
function _msubs(p) {
  if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const out = _rows(_shN("منتجات التجار", ["التاريخ", "التاجر", "المنتج", "السعر", "الكمية", "القسم", "id", "json"]), 8, +p.since || 0, 400).slice(0, 30);
  out.forEach(function (r) { if (r.imgId) { try { r.img = DriveApp.getFileById(r.imgId).getBlob().getDataAsString(); } catch (e) {} } });
  return _json({ ok: true, subs: out });
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === "catalog") return _json({ ok: true, catalog: _catalog(_clean(p.b, 40)) });
    if (p.action === "live") return _live(p);
    if (p.action === "partners") { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); return _json({ ok: true, apps: _rows(_shN("طلبات الشراكة", ["التاريخ"]), 11, +p.since || 0, 600) }); }
    if (p.action === "msubs") return _msubs(p);
    if (p.action === "mme") { const m = _mget(p.m); if (!m) return _json({ ok: false, error: "token" }); return _json({ ok: true, m: m }); }
    if (p.action === "ping") return _json({ ok: true, v: 4, auth: p.key === OWNER_KEY, hasCatalog: !!(_catalog("").products) });
    if (p.action === "orders") {
      if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
      const since = +p.since || 0; const sh = _sheet(); const n = sh.getLastRow();
      if (n < 2) return _json({ ok: true, orders: [] });
      const from = Math.max(2, n - 1500 + 1);
      const rows = sh.getRange(from, 15, n - from + 1, 1).getValues(); const out = [];
      rows.forEach(function (r) { try { const o = JSON.parse(r[0]); if (o.ts > since) out.push(o); } catch (x) {} });
      return _json({ ok: true, orders: out });
    }
    return _json({ ok: false, error: "action" });
  } catch (err) { return _json({ ok: false, error: String(err) }); }
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || "{}"); } catch (x) { return _json({ ok: false, error: "json" }); }
  try {
    if (b.action === "publish") {
      if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
      const s = JSON.stringify(b.catalog || {});
      if (s.length > 8000000) return _json({ ok: false, error: "size" });
      const biz = _clean((b.catalog || {}).biz, 40); const main = _catalog("");
      if (biz) _catFile(biz).setContent(s);
      if (!biz || !main.products || main.biz === biz) _catFile("").setContent(s);
      return _json({ ok: true, at: Date.now(), v: 4 });
    }
    if (b.action === "hb") return _hb(b);
    if (b.action === "apply") return _apply(b.app || {});
    if (b.action === "msub") return _msub(b);
    if (b.action === "mreg") return _mreg(b);
    if (b.action === "order") return _order(b.order || {});
    return _json({ ok: false, error: "action" });
  } catch (err) { return _json({ ok: false, error: String(err) }); }
}

function _order(o) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const cid = _clean(o.cid, 60); const cache = CacheService.getScriptCache();
    if (cid) { const prev = cache.get("cid_" + cid); if (prev) return ContentService.createTextOutput(prev).setMimeType(ContentService.MimeType.JSON); }
    const cat = _catalog(_clean(o.biz, 40));
    if (!cat.products) return _json({ ok: false, error: "nocatalog" });
    const name = _clean(o.name, 80), phone = _clean(o.phone, 30).replace(/[^\d+]/g, "").slice(0, 20);
    if (!name || phone.replace(/\D/g, "").length < 7) return _json({ ok: false, error: "contact" });
    const byId = {}; cat.products.forEach(function (p) { byId[p.id] = p; });
    const items = []; const skipped = [];
    (o.items || []).slice(0, 200).forEach(function (it) {
      const p = byId[it.id]; const q = Math.floor(+it.qty || 0);
      if (q < 1 || q > 100000) return;
      if (!p || p.out) { skipped.push(_clean(p ? p.name : it.id, 80)); return; }
      const piece = it.mode === "piece" && +p.piecePrice > 0;
      items.push({ id: p.id, name: p.name, unit: piece ? (p.pieceUnit || "حبة") : (p.unit || ""), mode: piece ? "piece" : "pack", qty: q, price: piece ? +p.piecePrice : +p.price, f: piece ? (1 / (+p.packQty || 1)) : 1 });
    });
    if (!items.length) return _json({ ok: false, error: "items", skipped: skipped });
    const sub = _r3(items.reduce(function (a, i) { return a + i.qty * i.price; }, 0));
    if (+cat.minOrder && sub < +cat.minOrder) return _json({ ok: false, error: "min", min: +cat.minOrder });
    let fee = 0; const area = _clean(o.area, 60);
    if (cat.areas && cat.areas.length) {
      const a = cat.areas.filter(function (x) { return x.name === area; })[0];
      if (!a && cat.areasOnly) return _json({ ok: false, error: "area" });
      if (a) { fee = +a.fee || 0; if (+a.freeOver && sub >= +a.freeOver) fee = 0; }
    }
    const pays = cat.pay && cat.pay.length ? cat.pay : ["cash"];
    const pay = pays.indexOf(o.pay) >= 0 ? o.pay : pays[0];
    const now = new Date(); const day = Utilities.formatDate(now, cat.tz || "Asia/Muscat", "yyMMdd");
    const pr = _props(); const cnt = (+pr.getProperty("C_" + day) || 0) + 1; pr.setProperty("C_" + day, String(cnt));
    const ord = { id: Utilities.getUuid(), number: "ORD-" + day + "-" + ("00" + cnt).slice(-3), ts: now.getTime(), biz: cat.biz || "",
      shop: _clean(o.shop, 80), name: name, phone: phone, area: area, address: _clean(o.address, 200), notes: _clean(o.notes, 500), pay: pay,
      items: items, skipped: skipped, subtotal: sub, fee: _r3(fee), total: _r3(sub + fee), lang: o.lang === "en" ? "en" : "ar" };
    _sheet().appendRow([ord.number, now, ord.shop, ord.name, "'" + ord.phone, ord.area, ord.address, ord.pay, ord.subtotal, ord.fee, ord.total,
      items.map(function (i) { return i.name + " × " + i.qty + " " + i.unit; }).join("\n"), ord.notes, ord.id, JSON.stringify(ord)]);
    const res = JSON.stringify({ ok: true, number: ord.number, subtotal: sub, fee: ord.fee, total: ord.total, items: items, skipped: skipped, ts: ord.ts });
    if (cid) cache.put("cid_" + cid, res, 21600);
    try { _statBump(ord.biz, "o", ord.total); } catch (x) {}
    if (cat.notify) _notify(cat, ord);
    return ContentService.createTextOutput(res).setMimeType(ContentService.MimeType.JSON);
  } finally { lock.releaseLock(); }
}

function _notify(cat, o) {
  try {
    const to = cat.notifyTo || Session.getEffectiveUser().getEmail(); if (!to) return;
    const L = ["طلب جديد من الكتالوج: " + o.number, "", (o.shop ? "المحل: " + o.shop + "\n" : "") + "المستلم: " + o.name, "الهاتف: " + o.phone];
    if (o.area) L.push("المنطقة: " + o.area); if (o.address) L.push("العنوان: " + o.address);
    L.push("", o.items.map(function (i, n) { return (n + 1) + ") " + i.name + " × " + i.qty + " " + i.unit + " = " + _r3(i.qty * i.price).toFixed(3); }).join("\n"), "");
    if (o.fee) L.push("التوصيل: " + o.fee.toFixed(3)); L.push("الإجمالي: " + o.total.toFixed(3) + " ر.ع", "الدفع: " + o.pay);
    if (o.notes) L.push("ملاحظات: " + o.notes); if (o.skipped.length) L.push("أصناف لم تُضف لنفاد المخزون: " + o.skipped.join("، "));
    L.push("", "افتح «إدارة أعمالي» ← المبيعات ← طلبات الكتالوج لتأكيده.");
    MailApp.sendEmail(to, "🛒 طلب جديد " + o.number + " — " + (o.shop || o.name) + " — " + o.total.toFixed(3) + " ر.ع", L.join("\n"));
  } catch (e) {}
}
