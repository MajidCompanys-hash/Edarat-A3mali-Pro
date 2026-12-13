/**
 * خادم طلبات الكتالوج — إدارة أعمالي — الإصدار 33 (Server v33)
 * يحفظ طلبات الزبائن فور إرسالها في Google Sheets، ويقدّم الكتالوج المنشور من التطبيق.
 * تصميم وبرمجة: م. ماجد الرميمي
 * لا تغيّر السطر التالي: مفتاح المالك الذي يربط هذا الخادم بتطبيقك.
 */
const OWNER_KEY = "__KEY__";
const SRV_V = 33; // server version — every reply reports this one number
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
/* the catalog is read from Drive once, then kept in the fast cache (in pieces) until the next publish — every visitor,
   order and comment reads it in milliseconds instead of reopening the Drive file */
const _CATM = {};
function _catRaw(biz) { biz = biz || ""; if (_CATM[biz] != null) return _CATM[biz]; const c = CacheService.getScriptCache(); const k = "CATC_" + biz;
  try { const n = +c.get(k + "_n"); if (n > 0) { const keys = []; for (let i = 0; i < n; i++) keys.push(k + "_" + i); const got = c.getAll(keys); if (keys.every(function (x) { return got[x] != null; })) { _CATM[biz] = keys.map(function (x) { return got[x]; }).join(""); return _CATM[biz]; } } } catch (e) {}
  let s = "{}"; try { s = _catFile(biz).getBlob().getDataAsString() || "{}"; } catch (e) { s = "{}"; } _CATM[biz] = s;
  try { const parts = {}; let n = 0; for (let i = 0; i < s.length; i += 90000) parts[k + "_" + (n++)] = s.slice(i, i + 90000); if (n <= 120) { c.putAll(parts, 21600); c.put(k + "_n", String(n), 21600); } } catch (e) {}
  return s; }
function _catDrop(biz) { const c = CacheService.getScriptCache(); [biz || "", ""].forEach(function (b) { const k = "CATC_" + b; try { c.remove(k + "_n"); } catch (e) {} delete _CATM[b]; }); }
function _catalog(biz) {
  let c = {}; try { c = JSON.parse(_catRaw(biz || "")); } catch (e) { c = {}; }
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
  return _json({ ok: true, v: SRV_V, now: now, live: out, today: _statsFor(bizs, _day(now)), days: days });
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
  const type = a.type === "investor" ? "investor" : a.type === "driver" ? "driver" : "merchant";
  const name = _clean(a.name, 80), phone = _clean(a.phone, 30).replace(/[^\d+]/g, "").slice(0, 20);
  if (!name || phone.replace(/\D/g, "").length < 7) return _json({ ok: false, error: "contact" });
  if (!_rate("ap_" + phone, 3, 3600) || !_rate("g_apply", 80, 3600)) return _json({ ok: false, error: "rate" });
  const rec = { id: Utilities.getUuid(), ts: Date.now(), type: type, biz: _clean(a.biz, 40), name: name, phone: phone, email: _clean(a.email, 80), city: _clean(a.city, 60),
    brand: _clean(a.brand, 80), opp: _clean(a.opp, 60), category: _clean(a.category, 80), about: _clean(a.about, 600), link: _clean(a.link, 200), amount: Math.max(0, Math.min(1e9, +a.amount || 0)), lang: a.lang === "en" ? "en" : "ar", plan: _clean(a.plan, 20), wil: _clean(a.wil, 40), route: _clean(a.route, 300), veh: _clean(a.veh, 40) };
  let auto = null; rec.ref = _pqRef();
  if (type === "merchant") { try { const c0 = _catalog(rec.biz); const aj = c0 && c0.autoJoin;
    const codeOk = !(aj && aj.code) || _ajNorm(a.code) === _ajNorm(aj.code); if (!codeOk && a.code) rec.codeBad = true;
    if (aj && aj.on && codeOk && aj.tpl && typeof aj.tpl === "object") {
      const tok = Utilities.getUuid().replace(/-/g, "").slice(0, 24); const o = JSON.parse(JSON.stringify(aj.tpl));
      o.name = name; o.brand = rec.brand || name; o.biz = rec.biz; o.active = true; o.acc = false; o.auto = true; o.at = Date.now();
      o.link = String(aj.base || "").slice(0, 280) + tok; try { const pl = (c0.plans || []).filter(function (x) { return x.k === rec.plan; })[0] || (c0.plans || []).filter(function (x) { return x.def; })[0]; if (pl) { o.plan = pl.k; o.lim = +pl.lim || 0; o.feats = (pl.feats || []).slice(0, 12); } } catch (e) {} o.items = []; o.pays = []; o.intakes = []; o.pend = []; o.st = {};
      _jput("M_", tok, o); _props().setProperty("MAU_" + tok, "1"); rec.auto = tok; rec.link = o.link; auto = { link: o.link };
    } } catch (e) {} }
  _shN("طلبات الشراكة", ["التاريخ", "النوع", "الاسم", "الهاتف", "البريد", "المدينة", "العلامة/النشاط", "المبلغ", "نبذة", "id", "json"])
    .appendRow([new Date(), type === "investor" ? "مستثمر" : type === "driver" ? "مندوب" : "تاجر", name, "'" + phone, rec.email, rec.city, rec.brand || rec.category, rec.amount || "", rec.about, rec.id, JSON.stringify(rec)]);
  try { _jput("PQ_", rec.ref, { ph: _ph8(phone), ts: rec.ts, st: auto ? "approved" : "new", link: auto ? auto.link : "", name: name, type: type }); } catch (e) {}
  try { const cat = _catalog(rec.biz); if (cat.notify) { const to = cat.notifyTo || Session.getEffectiveUser().getEmail();
    if (to) MailApp.sendEmail(to, (type === "investor" ? "💼 طلب استثمار جديد — " : type === "driver" ? "🚗 طلب انضمام مندوب — " : "🛍️ طلب انضمام شريك — ") + name, [ "الاسم: " + name, "الهاتف: " + phone, rec.city ? "المدينة: " + rec.city : "", rec.brand ? "العلامة/النشاط: " + rec.brand : "", rec.amount ? "المبلغ المقترح: " + rec.amount + " ر.ع" : "", rec.about ? "نبذة: " + rec.about : "", "", "افتح «إدارة أعمالي» ← المنصة العائلية ← طلبات الانضمام للموافقة.", _appLink(rec.biz, "s-preq", rec.id) ? "👉 افتح الطلب مباشرة: " + _appLink(rec.biz, "s-preq", rec.id) : "" ].filter(String).join("\n")); } } catch (e) {}
  return _json(auto ? { ok: true, auto: true, link: auto.link, ref: rec.ref } : { ok: true, ref: rec.ref, codeBad: !!rec.codeBad });
}
function _mget(token) { return _jget("M_", token); }
function _mreg(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  try { _sbQ("bridge_sync_sellers", _sbSellers(b.merchants), "sellers"); } catch (x) {}
  const old = _jlist("M_"); const PA = _props().getProperties();
  const now = []; (b.merchants || []).slice(0, 3000).forEach(function (m) {
    const t = _clean(m.token, 40); if (t.length < 16) return; now.push(t);
    const meta = _jmeta("M_", t); const prev = (!meta || meta.p) ? (_mget(t) || {}) : {};
    const o = { name: _clean(m.name, 80), brand: _clean(m.brand, 80), biz: _clean(m.biz, 40), active: m.active !== false, model: m.model === "price" ? "price" : "commission", rate: +m.rate || 0,
      direct: !!m.direct, trial: m.trial ? String(m.trial).slice(0, 10) : "", mid: _clean(m.mid, 40), beta: _clean(m.beta, 140), famMsg: _clean(m.famMsg, 220), tier: _clean(m.tier, 20), payreq: (Array.isArray(m.payreq) ? m.payreq : []).slice(0, 5).map(function (x) { return { a: +x.a || 0, s: _clean(x.s, 10), ts: +x.ts || 0 }; }),
      acc: !!m.acc || (!!PA["MA_" + t] && PA["MA_" + t] === _clean(m.ver, 20)), ver: _clean(m.ver, 20), accAt: _clean(m.accAt, 30) || (PA["MA_" + t] === _clean(m.ver, 20) ? String(PA["MAT_" + t] || "") : ""), accBy: _clean(m.accBy, 80) || (PA["MA_" + t] === _clean(m.ver, 20) ? String(PA["MAB_" + t] || "") : ""), link: _clean(m.link, 300),
      terms: (m.terms || []).slice(0, 20).map(function (x) { return _clean(x, 320); }), susp: m.susp ? { r: _clean(m.susp.r, 80), n: _clean(m.susp.n, 300), at: _clean(m.susp.at, 20) } : null, fee: m.fee ? { a: +m.fee.a || 0, day: +m.fee.day || 1, due: +m.fee.due || 0, n: +m.fee.n || 0, to: _clean(m.fee.to, 40), next: _clean(m.fee.next, 40) } : null, wa: _clean(m.wa, 20), managed: m.managed ? 1 : 0, cx: (m.cx || []).slice(0, 8), store: { brand: _clean((m.store || {}).brand, 80), about: _clean((m.store || {}).about, 800), city: _clean((m.store || {}).city, 60), links: _clean((m.store || {}).links, 300) },
      intakes: (m.intakes || []).slice(0, 40), st: m.st || {}, items: (m.items || []).slice(0, 300), pays: (m.pays || []).slice(0, 36),
      pend: (prev.pend || []).filter(function (x) { return (m.seen || 0) < x.ts; }).slice(-30), at: Date.now() };
    o.noDirect = !!m.noDirect; o.plan = _clean(m.plan, 20); o.lim = Math.max(0, +m.lim || 0); o.feats = (Array.isArray(m.feats) ? m.feats : []).slice(0, 12).map(function (x) { return _clean(x, 20); }); o.plans = (Array.isArray(m.plans) ? m.plans : []).slice(0, 8); o.freq = (Array.isArray(m.freq) ? m.freq : []).slice(0, 12);
    o.dord = (prev.dord || []).slice(0, 80); if (m.mid) _props().setProperty("MI_" + _clean(m.mid, 40), t);
    if (JSON.stringify(o).length > 900000) { o.items = o.items.slice(0, 120); o.pays = o.pays.slice(0, 12); o.intakes = o.intakes.slice(0, 15); }
    _jput("M_", t, o);
  });
  now.forEach(function (t) { if (PA["MAU_" + t]) _props().deleteProperty("MAU_" + t); });
  old.forEach(function (t) { if (now.indexOf(t) < 0 && !PA["MAU_" + t]) _jdel("M_", t); }); _maybeGc();
  return _json({ ok: true, n: now.length });
}
function _msub(b) {
  const t = _clean(b.token, 40); const m = _mget(t); if (!m || m.active === false) return _json({ ok: false, error: "token" });
  if (!_rate("ms_" + t, 40, 3600)) return _json({ ok: false, error: "rate" });
  const p = b.prod || {}; const kind = ["prod", "edit", "profile", "accept", "conf", "doc", "payout", "feat", "plan"].indexOf(p.kind) >= 0 ? p.kind : "prod";
  if (kind === "prod" && +m.lim > 0) { const used = (m.items || []).length + (m.pend || []).filter(function (x) { return x.kind === "prod"; }).length; if (used >= +m.lim) return _json({ ok: false, error: "limit", lim: +m.lim }); }
  const name = _clean(p.name, 100); if (!name && (kind === "prod" || kind === "accept")) return _json({ ok: false, error: "name" });
  const img = String(p.img || ""); let imgId = "";
  if (img) { if (img.length > 1400000 || !(img.indexOf("data:image/") === 0 || (kind === "doc" && img.indexOf("data:application/pdf") === 0))) return _json({ ok: false, error: "img" }); if (kind !== "doc" && img.length > 1300000) return _json({ ok: false, error: "img" }); imgId = DriveApp.createFile("idarat-msub-" + Date.now() + ".txt", img, MimeType.PLAIN_TEXT).getId(); if (kind !== "doc") _props().setProperty("MD_" + imgId, "img|" + Date.now()); }
  const imgIds = []; let vidId = ""; if (kind === "conf" && p.vid && String(p.pid || "").indexOf("st:") === 0) { vidId = _mdSave(p.vid, "vid"); if (!vidId) return _json({ ok: false, error: "vid" }); }
  if (kind === "prod" || kind === "edit") { (Array.isArray(p.imgs) ? p.imgs : []).slice(0, 4).forEach(function (x) { const id = _mdSave(x, "img"); if (id) imgIds.push(id); }); if (p.vid) { vidId = _mdSave(p.vid, "vid"); if (!vidId) return _json({ ok: false, error: "vid" }); } }
  const rec = { id: Utilities.getUuid(), ts: Date.now(), token: t, kind: kind, pid: _clean(p.pid, 60), ver: _clean(p.ver, 20), about: _clean(p.about, 800), city: _clean(p.city, 60), links: _clean(p.links, 300), biz: m.biz || "", name: name, nameEn: _clean(p.nameEn, 100), price: Math.max(0, +p.price || 0), qty: Math.max(0, Math.floor(+p.qty || 0)),
    unit: _clean(p.unit, 30), category: _clean(p.category, 60), desc: _clean(p.desc, 600), sku: _clean(p.sku, 40), info: _clean(JSON.stringify(p.info || {}), 3000), imgId: imgId, imgIds: imgIds, vidId: vidId };
  _shN("منتجات التجار", ["التاريخ", "التاجر", "المنتج", "السعر", "الكمية", "القسم", "id", "json"]).appendRow([new Date(), m.brand || m.name, name, rec.price, rec.qty, rec.category, rec.id, JSON.stringify(rec)]);
  const cur = _mget(t); cur.pend = (cur.pend || []).concat([{ ts: rec.ts, kind: kind, pid: rec.pid, name: name, price: rec.price, qty: rec.qty }]).slice(-30);
  if (kind === "accept" && rec.ver && rec.ver === cur.ver) { const at = Utilities.formatDate(new Date(), "Asia/Muscat", "dd/MM/yyyy, HH:mm");
    cur.acc = true; cur.accAt = at; cur.accBy = name; const P = _props(); P.setProperty("MA_" + t, rec.ver); P.setProperty("MAT_" + t, at); P.setProperty("MAB_" + t, name.slice(0, 80)); }
  _jput("M_", t, cur);
  if (kind === "feat" || kind === "plan") _mailOwner(m.biz, "🧩 طلب " + (kind === "plan" ? "باقة" : "خدمة") + " من " + (m.brand || m.name), ["العضو: " + (m.brand || m.name), "الطلب: " + name, rec.about ? "ملاحظة: " + rec.about : "", _appLink(m.biz, "s-pfeat", rec.id) ? "👉 افتح الطلب مباشرة: " + _appLink(m.biz, "s-pfeat", rec.id) : ""]);
  if (kind === "prod" || kind === "edit") _mailOwner("", (kind === "prod" ? "🆕 منتج جديد من الشريك " : "✏️ طلب تعديل من الشريك ") + (m.brand || m.name), ["الشريك: " + (m.brand || m.name), "المنتج: " + name, "السعر: " + rec.price, "الكمية: " + rec.qty, "", "افتح «إدارة أعمالي» ← المنصة العائلية ← الموافقات.", _appLink(m.biz, "s-psub", rec.id) ? "👉 افتح الموافقة مباشرة: " + _appLink(m.biz, "s-psub", rec.id) : ""]);
  return _json({ ok: true, id: rec.id });
}
function _msubs(p) {
  if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const out = _rows(_shN("منتجات التجار", ["التاريخ", "التاجر", "المنتج", "السعر", "الكمية", "القسم", "id", "json"]), 8, +p.since || 0, 400).slice(0, 30);
  out.forEach(function (r) { if (r.imgId) { try { r.img = DriveApp.getFileById(r.imgId).getBlob().getDataAsString(); } catch (e) {} } });
  return _json({ ok: true, subs: out });
}

/* ---------- بوابة المستثمر: كشف شفاف لكل مستثمر برابطه الخاص ---------- */
function _ireg(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const old = _jlist("I_");
  const now = []; (b.investors || []).slice(0, 3000).forEach(function (v) { const t = _clean(v.token, 40); if (t.length < 16) return; now.push(t);
    v.at = Date.now(); _jput("I_", t, v); });
  old.forEach(function (t) { if (now.indexOf(t) < 0) _jdel("I_", t); });
  return _json({ ok: true, n: now.length });
}
function _ime(token) { token = _clean(token, 40); const v = _jget("I_", token); if (!v) return _json({ ok: false, error: "token" }); delete v.token; return _json({ ok: true, v: v }); }

function _mailOwner(biz, subj, lines) { try { let cat = {}; try { cat = _catalog(biz || "") || {}; } catch (e) {} if (cat.notify === false) return; const to = cat.notifyTo || Session.getEffectiveUser().getEmail(); if (to) MailApp.sendEmail(to, subj, lines.filter(function (x) { return x !== null; }).join("\n")); } catch (e) {}
  try { if (!_PUSHED_O) { const L = (lines || []).filter(function (x) { return x; }); const url = (L.join(" ").match(/https:\/\/\S+/) || [""])[0]; _push("o", { t: subj, b: String(L[0] || "").replace(/https:\/\/\S+/g, "").slice(0, 160), u: { url: url }, tag: "o_" + String(subj).slice(0, 20) }); } } catch (e) {} }
var _PUSHED_O = false;

/* ---------- الشكاوى: تذاكر برقم لكل شكوى، ومتابعة حالتها بالرقم والهاتف (الإصدار 6 من الخادم) ---------- */
function _cmp(b) { _maybeGc();
  const a = b.c || {}; const name = _clean(a.name, 80), phone = _clean(a.phone, 30).replace(/[^\d+]/g, "").slice(0, 20), text = _clean(a.text, 1500);
  if (!name || phone.replace(/\D/g, "").length < 7 || text.length < 5) return _json({ ok: false, error: "fields" });
  if (!_rate("cp_" + phone, 5, 3600) || !_rate("g_cmp", 80, 3600)) return _json({ ok: false, error: "rate" });
  const who = ["customer", "partner", "investor"].indexOf(a.who) >= 0 ? a.who : "customer";
  let ref = ""; if (who === "partner") { const m = _mget(a.token); if (!m) return _json({ ok: false, error: "token" }); ref = "m:" + _clean(a.token, 40); }
  if (who === "investor") { const v = _jget("I_", a.token); if (!v) return _json({ ok: false, error: "token" }); ref = "i:" + _clean(a.token, 40); }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const pr = _props(); const day = Utilities.formatDate(new Date(), "Asia/Muscat", "yyMMdd"); const n = (+pr.getProperty("CX_" + day) || 0) + 1; pr.setProperty("CX_" + day, String(n));
    const no = "CMP-" + day + "-" + ("00" + n).slice(-3);
    const rec = { id: Utilities.getUuid(), no: no, ts: Date.now(), who: who, ref: ref, biz: _clean(a.biz, 40), name: name, phone: phone, cat: _clean(a.cat, 40), order: _clean(a.order, 40), text: text };
    _shN("الشكاوى", ["رقم الشكوى", "التاريخ", "النوع", "الاسم", "الهاتف", "التصنيف", "رقم الطلب", "النص", "id", "json"]).appendRow([no, new Date(), who === "customer" ? "زبون" : who === "partner" ? "شريك" : "مستثمر", name, "'" + phone, rec.cat, rec.order, text, rec.id, JSON.stringify(rec)]);
    pr.setProperty("CT_" + no, JSON.stringify({ s: "new", r: "", p4: phone.slice(-4), at: Date.now() })); try { _sbQ("bridge_ticket", rec, no); } catch (x) {}
    try { const cat = _catalog(rec.biz); const to = cat.notifyTo || Session.getEffectiveUser().getEmail(); if (to) MailApp.sendEmail(to, "⚠️ شكوى جديدة " + no + " — " + name, [ "من: " + name + " (" + phone + ")", "التصنيف: " + rec.cat, rec.order ? "الطلب: " + rec.order : "", "", text, "", "افتح «إدارة أعمالي» ← الشكاوى للرد.", _appLink(rec.biz, who === "customer" ? "s-cx" : "s-pcx", rec.no) ? "👉 افتح الشكوى مباشرة: " + _appLink(rec.biz, who === "customer" ? "s-cx" : "s-pcx", rec.no) : ""].filter(String).join("\n")); } catch (e) {}
    return _json({ ok: true, no: no });
  } finally { lock.releaseLock(); }
}
function _cmpst(p) { const no = _clean(p.no, 30).toUpperCase(); if (!_rate("cs_" + no, 12, 3600)) return _json({ ok: false, error: "rate" }); let t = null; try { t = JSON.parse(_props().getProperty("CT_" + no) || "null"); } catch (e) {} const ph = String(p.ph || "").replace(/\D/g, "");
  if (!t || ph.length < 4 || ph.slice(-4) !== t.p4) return _json({ ok: false, error: "notfound" }); return _json({ ok: true, s: t.s, r: t.r, at: t.at }); }
function _cmpupd(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const pr = _props();
  (b.items || []).slice(0, 100).forEach(function (x) { const no = _clean(x.no, 30); let t = null; try { t = JSON.parse(pr.getProperty("CT_" + no) || "null"); } catch (e) {} if (!t) return;
    t.s = ["new", "open", "resolved", "closed"].indexOf(x.s) >= 0 ? x.s : t.s; t.r = _clean(x.r, 1200); t.at = Date.now(); pr.setProperty("CT_" + no, JSON.stringify(t)); });
  try { _sbQ("bridge_ticket_status", { items: (b.items || []).slice(0, 100).map(function (x) { return { no: _clean(x.no, 30), s: x.s }; }) }, "st"); } catch (x) {}
  return _json({ ok: true }); }
/* ---------- الدفع الإلكتروني عبر ثواني (صفحة دفع آمنة: Apple Pay، بطاقات، OmanNet) ---------- */
function _payCfg() { const p = _props(); return { mode: p.getProperty("PAY_MODE") || "", sec: p.getProperty("PAY_SECRET") || "", pub: p.getProperty("PAY_PUB") || "" }; }
function _thBase(c) { return c.mode === "live" ? "https://checkout.thawani.om" : "https://uatcheckout.thawani.om"; }
function _findOrder(no) { const sh = _sheet(); const n = sh.getLastRow(); if (n < 2 || !no) return null; const from = Math.max(2, n - 1500 + 1);
  const v = sh.getRange(from, 1, n - from + 1, 15).getValues(); for (let i = v.length - 1; i >= 0; i--) { if (String(v[i][0]) === no) { try { return { row: from + i, o: JSON.parse(v[i][14]) }; } catch (e) { return null; } } } return null; }
function _paycfg(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const p = _props();
  if (b.off) { p.deleteProperty("PAY_SECRET"); p.deleteProperty("PAY_PUB"); p.deleteProperty("PAY_MODE"); return _json({ ok: true, on: false }); }
  const sec = _clean(b.sec, 200), pub = _clean(b.pub, 200); if (!sec || !pub) return _json({ ok: false, error: "keys" });
  const c = { mode: b.mode === "live" ? "live" : "test", sec: sec, pub: pub };
  try { const r = UrlFetchApp.fetch(_thBase(c) + "/api/v1/checkout/session?limit=1&skip=0", { method: "get", headers: { "thawani-api-key": sec }, muteHttpExceptions: true }); if (r.getResponseCode() === 401 || r.getResponseCode() === 403) return _json({ ok: false, error: "badkey" }); } catch (e) { return _json({ ok: false, error: "net" }); }
  p.setProperty("PAY_MODE", c.mode); p.setProperty("PAY_SECRET", sec); p.setProperty("PAY_PUB", pub); return _json({ ok: true, on: true, mode: c.mode }); }
function _paystart(b) { const c = _payCfg(); if (!c.sec) return _json({ ok: false, error: "nopay" }); const f = _findOrder(_clean(b.number, 40)); if (!f) return _json({ ok: false, error: "order" }); const o = f.o;
  if (o.paid) return _json({ ok: false, error: "paid" }); const ret = String(b.ret || ""); if (!/^https:\/\//.test(ret) && !/^http:\/\/localhost[:/]/.test(ret)) return _json({ ok: false, error: "ret" });
  const sep = ret.indexOf("?") >= 0 ? "&" : "?";
  const products = (o.items || []).map(function (i) { return { name: String(i.name).slice(0, 40), quantity: Math.max(1, Math.round(i.qty)), unit_amount: Math.round(i.price * 1000) }; });
  if (+o.fee) products.push({ name: "التوصيل / Delivery", quantity: 1, unit_amount: Math.round(o.fee * 1000) });
  const r = UrlFetchApp.fetch(_thBase(c) + "/api/v1/checkout/session", { method: "post", contentType: "application/json", headers: { "thawani-api-key": c.sec }, muteHttpExceptions: true,
    payload: JSON.stringify({ client_reference_id: o.number, mode: "payment", products: products, success_url: ret + sep + "pay=ok&ord=" + encodeURIComponent(o.number), cancel_url: ret + sep + "pay=cancel&ord=" + encodeURIComponent(o.number), metadata: { order: o.number, biz: o.biz || "" } }) });
  let j = {}; try { j = JSON.parse(r.getContentText() || "{}"); } catch (e) {}
  if (!j.success || !j.data || !j.data.session_id) return _json({ ok: false, error: "gw", msg: _clean(j.description, 200) });
  _props().setProperty("PS_" + o.number, j.data.session_id + "|" + Date.now()); _maybeGc();
  return _json({ ok: true, url: _thBase(c) + "/pay/" + j.data.session_id + "?key=" + c.pub }); }
function _paychk(no) { const cc = CacheService.getScriptCache(); const hit = cc.get("pc_" + no); if (hit) { try { return JSON.parse(hit); } catch (e) {} } if (!_rate("pck_" + no, 60, 3600) || !_rate("g_pck", 600, 3600)) return { s: "unknown" }; const out = _paychk0(no); try { cc.put("pc_" + no, JSON.stringify(out), out.s === "paid" ? 21600 : 20); } catch (e) {} return out; }
function _paychk0(no) { const c = _payCfg(); const sid = String(_props().getProperty("PS_" + no) || "").split("|")[0]; if (!c.sec || !sid) return { s: "none" };
  const r = UrlFetchApp.fetch(_thBase(c) + "/api/v1/checkout/session/" + sid, { method: "get", headers: { "thawani-api-key": c.sec }, muteHttpExceptions: true });
  let j = {}; try { j = JSON.parse(r.getContentText() || "{}"); } catch (e) {} const st = j.data && j.data.payment_status || "unknown";
  if (st === "paid") { const lock = LockService.getScriptLock(); lock.waitLock(20000); try { const f = _findOrder(no); if (f && !f.o.paid) { f.o.paid = true; f.o.paidAt = Date.now(); f.o.payRef = sid; _sheet().getRange(f.row, 15).setValue(JSON.stringify(f.o)); _mailOwner(f.o.biz, "💳 تم الدفع إلكترونيًا — طلب " + no + " — " + (+f.o.total || 0).toFixed(3), ["الطلب: " + no, "الزبون: " + (f.o.shop || f.o.name || "") + " (" + (f.o.phone || "") + ")", "المبلغ: " + (+f.o.total || 0).toFixed(3), "مرجع الدفع: " + sid, "", "المبلغ يصل لحسابك في ثواني. جهّز الطلب للشحن."]); } } finally { lock.releaseLock(); } }
  return { s: st, total: j.data ? (+j.data.total_amount || 0) / 1000 : 0 }; }
function _paystat(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const out = {}; String(p.nos || "").split(",").slice(0, 15).forEach(function (n) { n = _clean(n, 40); if (n) out[n] = _paychk(n); }); return _json({ ok: true, st: out }); }
/* ---------- توقيع اتفاق المستثمر من بوابته ---------- */
function _iacc(b) { const t = _clean(b.token, 40); const v = _jget("I_", t); if (!v) return _json({ ok: false, error: "token" });
  const name = _clean(b.name, 80); if (name.length < 3) return _json({ ok: false, error: "name" }); _props().setProperty("IA_" + t, JSON.stringify({ name: name, at: Date.now(), ver: _clean(b.ver, 20) })); return _json({ ok: true }); }
function _iaccs(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const pr = _props(); const l = _jlist("I_"); const out = {};
  l.forEach(function (t) { const x = pr.getProperty("IA_" + t); if (x) { try { out[t] = JSON.parse(x); } catch (e) {} } }); return _json({ ok: true, acc: out }); }
/* ---------- تخزين صفحات الشركاء والمستثمرين في ملفات Drive (بدل مساحة الإعدادات المحدودة) ---------- */
function _dfolder() { const pr = _props(); const id = pr.getProperty("DATA_FOLDER"); if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder("إدارة أعمالي — بيانات المنصة (لا تحذفه)"); pr.setProperty("DATA_FOLDER", f.getId()); return f; }
function _jhash(o) { const c = {}; Object.keys(o).forEach(function (k) { if (k !== "at") c[k] = o[k]; }); return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(c))).slice(0, 16); }
function _jmeta(pref, token) { const v = _props().getProperty("F" + pref + token); if (!v) return null; const a = v.split("|"); return { fid: a[0], h: a[1] || "", p: a[2] === "1" }; }
function _jput(pref, token, obj) {
  token = _clean(token, 40); if (!token) return; const pr = _props(); const ck = pref + token; const m = _jmeta(pref, token); const h = _jhash(obj);
  const p = obj && ((obj.pend && obj.pend.length) || (obj.dord && obj.dord.length)) ? "1" : "0"; if (m && m.h === h && (m.p ? "1" : "0") === p) return;
  const s = JSON.stringify(obj); let fid = m && m.fid; let done = false;
  if (fid) { try { DriveApp.getFileById(fid).setContent(s); done = true; } catch (e) {} }
  if (!done) fid = _dfolder().createFile(ck + ".json", s, MimeType.PLAIN_TEXT).getId();
  pr.setProperty("F" + ck, fid + "|" + h + "|" + p);
  try { const c = CacheService.getScriptCache(); if (s.length < 95000) c.put(ck, s, 900); else c.remove(ck); } catch (e) {}
}
function _jget(pref, token) {
  token = _clean(token, 40); if (!token) return null; const ck = pref + token;
  try { const c = CacheService.getScriptCache().get(ck); if (c) return JSON.parse(c); } catch (e) {}
  const pr = _props(); const m = _jmeta(pref, token); let v = null;
  if (m) { try { v = JSON.parse(DriveApp.getFileById(m.fid).getBlob().getDataAsString()); } catch (e) { v = null; } }
  else { try { v = JSON.parse(pr.getProperty(ck) || "null"); } catch (e) {} if (v) { _jput(pref, token, v); pr.deleteProperty(ck); } }
  if (v) { try { const s = JSON.stringify(v); if (s.length < 95000) CacheService.getScriptCache().put(ck, s, 900); } catch (e) {} }
  return v;
}
function _jdel(pref, token) { const pr = _props(); const ck = pref + token; const m = _jmeta(pref, token); if (m) { try { DriveApp.getFileById(m.fid).setTrashed(true); } catch (e) {} pr.deleteProperty("F" + ck); } pr.deleteProperty(ck); try { CacheService.getScriptCache().remove(ck); } catch (e) {} }
function _jlist(pref) { const out = []; const fp = "F" + pref; _props().getKeys().forEach(function (k) { if (k.indexOf(fp) === 0) out.push(k.slice(fp.length)); else if (k.indexOf(pref) === 0) out.push(k.slice(pref.length)); }); return out.filter(function (x, i, a) { return a.indexOf(x) === i; }); }
/* تنظيف تلقائي: الشكاوى المغلقة القديمة وجلسات الدفع القديمة */
function _gc(force) {
  const pr = _props(); const all = pr.getProperties(); const now = Date.now(); let n = 0;
  Object.keys(all).forEach(function (k) { const v = all[k];
    if (k.indexOf("CT_") === 0) { let t = null; try { t = JSON.parse(v); } catch (e) {} const age = now - ((t && t.at) || 0);
      if (!t || ((t.s === "closed" || t.s === "resolved") && age > 120 * 864e5) || age > 365 * 864e5) { pr.deleteProperty(k); n++; } }
    else if (k.indexOf("DC_") === 0 || k.indexOf("DD_") === 0) { const ts = k.indexOf("DC_") === 0 ? +(String(v).split("|")[2] || 0) : +v; if (ts && now - ts > 120 * 864e5) { pr.deleteProperty(k); n++; } }
    else if (k.indexOf("CS_") === 0) { const ex = +(String(v).split("|")[1] || 0); if (!ex || ex < now) { pr.deleteProperty(k); n++; } }
    else if (k.indexOf("AR_") === 0) { const ex = +(String(v).split("|")[1] || 0); if (!ex || ex < now) { pr.deleteProperty(k); n++; } }
    else if (k.indexOf("PQ_") === 0) { let t = null; try { t = JSON.parse(v); } catch (e) {} if (t && t.ts && now - Math.max(t.ts, t.at || 0) > 365 * 864e5) { pr.deleteProperty(k); n++; } }
    else if (k.indexOf("PS_") === 0) { const ts = +(String(v).split("|")[1] || 0); if ((ts && now - ts > 14 * 864e5) || (!ts && force)) { pr.deleteProperty(k); n++; } }
  });
  ["MLIST", "ILIST"].forEach(function (k) { if (all[k] !== undefined) pr.deleteProperty(k); });
  return n;
}
function _maybeGc() { if (Math.random() < 0.04) { try { _gc(false); } catch (e) {} } }
/* مؤشر استهلاك الخادم */
function _usage(p) {
  if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const all = _props().getProperties(); let bytes = 0; const cnt = { partners: 0, investors: 0, complaints: 0, payments: 0, stats: 0, legacy: 0, other: 0 };
  Object.keys(all).forEach(function (k) { bytes += Utilities.newBlob(k + all[k]).getBytes().length;
    if (k.indexOf("FM_") === 0) cnt.partners++; else if (k.indexOf("FI_") === 0) cnt.investors++; else if (k.indexOf("CT_") === 0) cnt.complaints++; else if (k.indexOf("PS_") === 0) cnt.payments++;
    else if (k.indexOf("st_") === 0) cnt.stats++; else if (k.indexOf("M_") === 0 || k.indexOf("I_") === 0) cnt.legacy++; else cnt.other++; });
  let mail = -1; try { mail = MailApp.getRemainingDailyQuota(); } catch (e) {}
  let orders = 0; try { orders = Math.max(0, _sheet().getLastRow() - 1); } catch (e) {}
  return _json({ ok: true, v: SRV_V, bytes: bytes, limit: 500 * 1024, cnt: cnt, mail: mail, orders: orders, cells: orders * 15, cellLimit: 20000000, at: Date.now() });
}
function _gcApi(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); let migrated = 0;
  _props().getKeys().forEach(function (k) { if (/^M_/.test(k)) { _jget("M_", k.slice(2)); migrated++; } else if (/^I_/.test(k)) { _jget("I_", k.slice(2)); migrated++; } });
  return _json({ ok: true, removed: _gc(!!b.force), migrated: migrated }); }
/* ---------- البيع المباشر من الشريك (مُسجَّل في المنصة) + رمز التسليم ---------- */
function _ordDirect(o, ord, cat, byId) {
  if (o.ful !== "direct" || cat.kind !== "platform") return;
  const ms = []; ord.items.forEach(function (i) { const p = byId[i.id]; const m = p && p.m; if (m && ms.indexOf(m) < 0) ms.push(m); });
  if (ms.length !== 1) return;
  const st0 = (cat.stores || []).filter(function (s) { return s.id === ms[0]; })[0]; if (!st0) return; const st = JSON.parse(JSON.stringify(st0)); const mm = _mmOf(st.id); if (mm.mode) st.direct = mm.mode !== "pf" && !st.noDirect; if (!st.direct) return;
  ord.ful = "direct"; ord.mid = ms[0]; ord.dcode = String(Math.floor(1000 + Math.random() * 9000));
  const pr = _props(); pr.setProperty("DC_" + ord.number, ord.dcode + "|" + ms[0] + "|" + ord.ts);
  const tok = pr.getProperty("MI_" + ms[0]); if (!tok) return;
  const cur = _mget(tok); if (!cur) return;
  cur.dord = [{ no: ord.number, ts: ord.ts, name: ord.name, shop: ord.shop, phone: ord.phone, area: ord.area, address: ord.address, notes: ord.notes, pay: ord.pay, total: ord.total, fee: ord.fee,
    items: ord.items.map(function (i) { return { n: i.name, q: i.qty, u: i.unit, p: i.price }; }), s: "new" }].concat(cur.dord || []).slice(0, 80);
  _jput("M_", tok, cur);
  try { _push("m:" + ms[0], { t: "🛍️ طلب مباشر جديد " + ord.number, b: (ord.shop || ord.name || "زبون") + " · " + (+ord.total || 0).toFixed(3) + " ر.ع" + (ord.area ? " · " + ord.area : ""), u: { v: "dir" }, tag: "d_" + ord.number }); } catch (e) {}
}
function _mdeliv(b) {
  const t = _clean(b.token, 40); const cur = _mget(t); if (!cur) return _json({ ok: false, error: "token" });
  if (!_rate("md_" + t, 40, 3600)) return _json({ ok: false, error: "rate" });
  const no = _clean(b.no, 30); const d = (cur.dord || []).filter(function (x) { return x.no === no; })[0]; if (!d) return _json({ ok: false, error: "order" });
  if (d.s === "done") return _json({ ok: true, already: true });
  const v = String(_props().getProperty("DC_" + no) || "").split("|");
  if (!v[0] || v[0] !== String(b.code || "").replace(/\D/g, "")) { d.tries = (d.tries || 0) + 1; _jput("M_", t, cur); return _json({ ok: false, error: "code" }); }
  d.s = "done"; d.at = Date.now(); delete d.tries; _jput("M_", t, cur); _props().setProperty("DD_" + no, String(Date.now()));
  return _json({ ok: true });
}
function _dstat(p) {
  if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const pr = _props(); const out = {}; String(p.nos || "").split(",").slice(0, 60).forEach(function (n) { n = _clean(n, 30); const v = pr.getProperty("DD_" + n); if (v) out[n] = +v; });
  return _json({ ok: true, st: out });
}
/* the public catalog never carries owner-only fields (e-mail for notifications, internal ids) */
function _pubCat(c) {
  if (!c) return c; const o = JSON.parse(JSON.stringify(c));
  ["notifyTo", "key", "co", "payKey", "sec", "owner", "email", "coupons", "appUrl"].forEach(function (k) { delete o[k]; });
  if (o.coupons0) delete o.coupons0;
  _mmApply(o);
  if (o.autoJoin) { o.autoJoin.needCode = !!o.autoJoin.code; delete o.autoJoin.code; }
  try { const rv = _rvAgg(); (o.products || []).forEach(function (p) { if (rv[p.id]) p.rv = rv[p.id]; }); } catch (e) {}
  try { const lk = _lkAgg(); (o.products || []).forEach(function (p) { const c = lk["p_" + p.id]; if (c && (c[0] || c[1])) p.lk = c; }); (o.stores || []).forEach(function (s) { const c = lk["s_" + s.id]; if (c && (c[0] || c[1])) s.lk = c; }); const pr = _prpub(); if (pr) o.prate = pr; } catch (e) {}
  try { const qn = {}; ((_jget("Q_", "idx") || { l: [] }).l).forEach(function (e) { qn[e.t] = (qn[e.t] || 0) + 1; }); (o.products || []).forEach(function (p) { if (qn["p_" + p.id]) p.qn = qn["p_" + p.id]; }); } catch (e) {}
  return o;
}
/* ---------- FamilySouq phase B: coupons, loyalty points, customer accounts, reviews, family drivers ---------- */
function _ph8(p) { return String(p || "").replace(/\D/g, "").slice(-8); }
function _hpin(phone, pin) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "fsq|" + OWNER_KEY.slice(0, 8) + "|" + phone + "|" + pin)); }
function _now() { return Date.now(); }
/* coupons live in the published catalog but never leave the server (see _pubCat) */
function _cpFind(cat, code) {
  code = String(code || "").trim().toUpperCase(); if (!code) return null;
  const c = (cat.coupons || []).filter(function (x) { return String(x.code).toUpperCase() === code && x.on !== false; })[0]; if (!c) return null;
  if (c.until && new Date(c.until + "T23:59:59").getTime() < _now()) return null;
  if (+c.max && (+_props().getProperty("CU_" + code) || 0) >= +c.max) return null; return c;
}
function _cpDisc(c, items, byId) {
  let base = 0; items.forEach(function (i) { const p = byId[i.id] || {}; if (!c.m || p.m === c.m) base += i.qty * i.price; });
  base = _r3(base); if (!base || (+c.min && base < +c.min)) return 0;
  let d = c.kind === "fixed" ? Math.min(+c.val || 0, base) : _r3(base * Math.min(100, +c.val || 0) / 100); if (+c.cap) d = Math.min(d, +c.cap); return _r3(d);
}
function _coupon(p) {
  if (!_rate("cp_" + String(p.code || "").slice(0, 30), 60, 600) || !_rate("g_coupon", 400, 3600)) return _json({ ok: false, error: "rate" });
  const cat = _catalog(_clean(p.b, 40)) || {}; const c = _cpFind(cat, p.code); if (!c) return _json({ ok: false, error: "code" });
  return _json({ ok: true, code: String(c.code).toUpperCase(), kind: c.kind || "pct", val: +c.val || 0, min: +c.min || 0, m: c.m || "", cap: +c.cap || 0 });
}
/* accounts: phone + PIN; session tokens; saved addresses; points; order list */
function _acGet(ph) { return _jget("A_", ph); }
function _acSess(s) { const v = _props().getProperty("CS_" + _clean(s, 40)); if (!v) return null; const a = v.split("|"); if (+a[1] < _now()) return null; return a[0]; }
function _acNewSess(ph) { const t = Utilities.getUuid().replace(/-/g, "").slice(0, 32); _props().setProperty("CS_" + t, ph + "|" + (_now() + 180 * 864e5)); return t; }
function _acPub(a, sess) { return { ok: true, s: sess, name: a.name || "", phone: a.phone, email: a.email || "", fav: a.fav || [], addr: a.addr || [], pts: +a.pts || 0, orders: (a.orders || []).slice(0, 40), since: a.ts }; }
function _acreg(b) {
  const ph = _ph8(b.phone), pin = String(b.pin || "").replace(/\D/g, ""); if (ph.length < 8) return _json({ ok: false, error: "phone" }); if (pin.length < 4 || pin.length > 6) return _json({ ok: false, error: "pin" });
  if (!_rate("ar_" + ph, 6, 3600) || !_rate("g_acreg", 60, 3600)) return _json({ ok: false, error: "rate" });
  if (_acGet(ph)) return _json({ ok: false, error: "exists" });
  const em = _lgN(b.email || ""); const a = { phone: ph, name: _clean(b.name, 60), pin: _hpin(ph, pin), ts: _now(), addr: [], pts: 0, orders: [], email: em.indexOf("@") > 0 ? em : "" }; _jput("A_", ph, a);
  return _json(_acPub(a, _acNewSess(ph)));
}
function _aclogin(b) {
  const ph = _ph8(b.phone), pin = String(b.pin || "").replace(/\D/g, ""); if (!_rate("al_" + ph, 8, 3600)) return _json({ ok: false, error: "rate" });
  const a = _acGet(ph); if (!a || a.pin !== _hpin(ph, pin)) { if (a) _secBad("cpin", ph); return _json({ ok: false, error: "login" }); }
  return _json(_acPub(a, _acNewSess(ph)));
}
function _acme(p) { const ph = _acSess(p.s); if (!ph) return _json({ ok: false, error: "session" }); const a = _acGet(ph); if (!a) return _json({ ok: false, error: "session" }); return _json(_acPub(a, p.s)); }
function _acsave(b) {
  const ph = _acSess(b.s); if (!ph) return _json({ ok: false, error: "session" }); const a = _acGet(ph); if (!a) return _json({ ok: false, error: "session" });
  if (b.name !== undefined) a.name = _clean(b.name, 60);
  if (Array.isArray(b.addr)) a.addr = b.addr.slice(0, 5).map(function (x) { return { t: _clean(x.t, 30), area: _clean(x.area, 60), address: _clean(x.address, 200) }; });
  if (b.pin) { const pin = String(b.pin).replace(/\D/g, ""); if (pin.length >= 4 && pin.length <= 6) a.pin = _hpin(ph, pin); }
  if (b.email !== undefined) { const em = _lgN(b.email); a.email = em.indexOf("@") > 0 ? em : ""; }
  _jput("A_", ph, a); return _json(_acPub(a, b.s));
}
function _acout(b) { const t = _clean(b.s, 40); if (t) _props().deleteProperty("CS_" + t); return _json({ ok: true }); }
/* forgotten PIN: the owner's app sends a one-time code by WhatsApp (free, the owner presses send) */
function _acforgot(b) {
  const ph = _ph8(b.phone); if (!_rate("af_" + ph, 3, 3600)) return _json({ ok: false, error: "rate" }); const a = _acGet(ph); if (!a) return _json({ ok: true });
  const L = JSON.parse(_props().getProperty("ACREQ") || "[]").filter(function (x) { return x.ph !== ph && _now() - x.ts < 2 * 864e5; }); L.unshift({ ph: ph, name: a.name || "", ts: _now() }); _props().setProperty("ACREQ", JSON.stringify(L.slice(0, 50)));
  return _json({ ok: true });
}
function _acreqs(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); return _json({ ok: true, l: JSON.parse(_props().getProperty("ACREQ") || "[]") }); }
function _accode(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const ph = _ph8(b.phone); if (!_acGet(ph)) return _json({ ok: false, error: "phone" });
  const code = String(Math.floor(100000 + Math.random() * 900000)); _props().setProperty("AR_" + ph, code + "|" + (_now() + 30 * 60000));
  _props().setProperty("ACREQ", JSON.stringify(JSON.parse(_props().getProperty("ACREQ") || "[]").filter(function (x) { return x.ph !== ph; })));
  return _json({ ok: true, code: code });
}
function _acreset(b) {
  const ph = _ph8(b.phone), pin = String(b.pin || "").replace(/\D/g, ""); if (!_rate("ax_" + ph, 6, 3600)) return _json({ ok: false, error: "rate" });
  const v = String(_props().getProperty("AR_" + ph) || "").split("|"); if (!v[0] || +v[1] < _now() || v[0] !== String(b.code || "").replace(/\D/g, "")) return _json({ ok: false, error: "code" });
  if (pin.length < 4 || pin.length > 6) return _json({ ok: false, error: "pin" });
  const a = _acGet(ph); a.pin = _hpin(ph, pin); _jput("A_", ph, a); _props().deleteProperty("AR_" + ph); return _json(_acPub(a, _acNewSess(ph)));
}
/* discounts on an order: coupon + points; applied inside _order */
function _pre(o, cat, items, sub, byId) {
  const r = { disc: 0, code: "", pts: 0, ptsDisc: 0, ph: "" }; const L = cat.loyalty || {};
  const c = _cpFind(cat, o.coupon); if (c) { r.disc = _cpDisc(c, items, byId); if (r.disc > 0) r.code = String(c.code).toUpperCase(); }
  const ph = o.acct ? _acSess(o.acct) : null; if (ph) r.ph = ph;
  if (ph && L.on && +o.pts > 0) { const a = _acGet(ph) || {}; const per = +L.per || 100; const use = Math.min(Math.floor(+o.pts), +a.pts || 0); const room = Math.max(0, sub - r.disc);
    let d = _r3(Math.floor(use / per)); d = Math.min(d, Math.floor(room)); if (d > 0) { r.pts = d * per; r.ptsDisc = d; } }
  return r;
}
function _post(ord, r, cat) {
  const pr = _props(); if (r.code) pr.setProperty("CU_" + r.code, String((+pr.getProperty("CU_" + r.code) || 0) + 1));
  if (r.ph) { const a = _acGet(r.ph); if (a) { const L = cat.loyalty || {}; a.pts = Math.max(0, (+a.pts || 0) - r.pts); const earn = L.on ? Math.floor((ord.subtotal - ord.disc) * (+L.earn || 1)) : 0; a.pts += earn; ord.ptsEarned = earn;
    a.orders = [{ no: ord.number, ts: ord.ts, total: ord.total, n: ord.items.length, it: ord.items.slice(0, 12).map(function (i) { return { id: i.id, n: i.name }; }) }].concat(a.orders || []).slice(0, 60); _jput("A_", r.ph, a); } }
}
/* reviews: only buyers (order number + phone), owner approves; approved ones are merged into the public catalog */
function _rvadd(b) {
  const no = _clean(b.no, 30), ph = _ph8(b.phone); if (!_rate("rv_" + ph, 10, 3600)) return _json({ ok: false, error: "rate" });
  const f = _findOrder(no); if (!f || _ph8(f.o.phone) !== ph) return _json({ ok: false, error: "order" });
  const pid = _clean(b.pid, 60); if (!(f.o.items || []).some(function (i) { return i.id === pid; })) return _json({ ok: false, error: "item" });
  const st = Math.max(1, Math.min(5, Math.round(+b.stars || 0))); const P = _jget("R_", "pend") || { l: [] };
  if (P.l.some(function (x) { return x.no === no && x.pid === pid; })) return _json({ ok: true, dup: true });
  P.l.unshift({ id: Utilities.getUuid(), no: no, pid: pid, stars: st, text: _clean(b.text, 400), name: _clean(String(f.o.name || "").split(" ")[0], 30), ts: _now() }); P.l = P.l.slice(0, 300); _jput("R_", "pend", P);
  return _json({ ok: true });
}
function _rvlist(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); return _json({ ok: true, pend: (_jget("R_", "pend") || { l: [] }).l, ok2: (_jget("R_", "ok") || { l: [] }).l.slice(0, 300) }); }
function _rvmod(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const P = _jget("R_", "pend") || { l: [] }; const O = _jget("R_", "ok") || { l: [] };
  const id = _clean(b.id, 60); const r = P.l.filter(function (x) { return x.id === id; })[0] || O.l.filter(function (x) { return x.id === id; })[0]; if (!r) return _json({ ok: false, error: "id" });
  P.l = P.l.filter(function (x) { return x.id !== id; }); O.l = O.l.filter(function (x) { return x.id !== id; });
  if (b.ok === true) { if (b.text !== undefined) r.text = _clean(b.text, 400); O.l.unshift(r); O.l = O.l.slice(0, 2000); }
  _jput("R_", "pend", P); _jput("R_", "ok", O); CacheService.getScriptCache().remove("RVAGG"); return _json({ ok: true });
}
function _rvAgg() {
  const c = CacheService.getScriptCache(); const k = c.get("RVAGG"); if (k) return JSON.parse(k);
  const O = (_jget("R_", "ok") || { l: [] }).l; const m = {}; O.forEach(function (r) { const x = m[r.pid] || (m[r.pid] = { n: 0, s: 0, l: [] }); x.n++; x.s += r.stars; if (x.l.length < 5) x.l.push({ st: r.stars, t: r.text, n: r.name, ts: r.ts }); });
  const out = {}; Object.keys(m).forEach(function (pid) { out[pid] = { avg: Math.round(m[pid].s / m[pid].n * 10) / 10, n: m[pid].n, l: m[pid].l }; });
  try { c.put("RVAGG", JSON.stringify(out), 600); } catch (e) {} return out;
}
/* family drivers: the owner assigns orders; the driver confirms delivery with the customer's code */
function _dreg(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); let n = 0;
  (b.drivers || []).slice(0, 50).forEach(function (d) { const t = _clean(d.token, 40); if (t.length < 16) return; const prev = _jget("D_", t) || {};
    const done = (prev.orders || []).filter(function (o) { return o.s === "done"; });
    _jput("D_", t, { name: _clean(d.name, 60), active: d.active !== false, ts: _now(), orders: (d.orders || []).slice(0, 60).map(function (o) { const p = done.filter(function (x) { return x.no === o.no; })[0];
      return { no: _clean(o.no, 30), name: _clean(o.name, 80), phone: _clean(o.phone, 20), area: _clean(o.area, 60), address: _clean(o.address, 200), total: +o.total || 0, pay: _clean(o.pay, 20), items: _clean(o.items, 400), notes: _clean(o.notes, 300), s: p ? "done" : "new", at: p ? p.at : 0 }; }) }); n++; });
  return _json({ ok: true, n: n });
}
function _dme(p) { const d = _jget("D_", _clean(p.d, 40)); if (!d || d.active === false) return _json({ ok: false, error: "token" }); return _json({ ok: true, name: d.name, orders: d.orders || [] }); }
function _ddeliv(b) {
  const t = _clean(b.token, 40); const d = _jget("D_", t); if (!d || d.active === false) return _json({ ok: false, error: "token" }); if (!_rate("dd_" + t, 40, 3600)) return _json({ ok: false, error: "rate" });
  const no = _clean(b.no, 30); const o = (d.orders || []).filter(function (x) { return x.no === no; })[0]; if (!o) return _json({ ok: false, error: "order" }); if (o.s === "done") return _json({ ok: true, already: true });
  const v = String(_props().getProperty("DC_" + no) || "").split("|"); if (!v[0] || v[0] !== String(b.code || "").replace(/\D/g, "")) return _json({ ok: false, error: "code" });
  o.s = "done"; o.at = _now(); _jput("D_", t, d); _props().setProperty("DD_" + no, String(_now())); return _json({ ok: true });
}
/* ---------- تتبّع طلب الانضمام + رمز الدعوة (الإصدار 13 من الخادم) ---------- */
function _ajNorm(s) { return String(s == null ? "" : s).replace(/[٠-٩]/g, function (d) { return String(d.charCodeAt(0) - 0x660); }).replace(/[۰-۹]/g, function (d) { return String(d.charCodeAt(0) - 0x6f0); }).replace(/\s+/g, "").toUpperCase().slice(0, 40); }
function _pqRef() { const A = "ABCDEFGHJKMNPQRSTUVWXYZ23456789"; for (let k = 0; k < 6; k++) { let r = ""; for (let i = 0; i < 6; i++) r += A.charAt(Math.floor(Math.random() * A.length)); if (!_jmeta("PQ_", r) && !_props().getProperty("PQ_" + r)) return r; } return Utilities.getUuid().replace(/-/g, "").slice(0, 8).toUpperCase(); }
/* المتقدّم يسأل عن حالة طلبه: رقم الطلب + رقم هاتفه معًا، ولا يُكشف شيء بغيرهما */
function _pstat(p) {
  const r = _ajNorm(p.r).slice(0, 10); if (r.length < 5) return _json({ ok: false, error: "nf" });
  if (!_rate("pq_" + r, 20, 3600) || !_rate("pqip_" + _ph8(p.ph), 30, 3600) || !_rate("g_pstat", 400, 3600)) return _json({ ok: false, error: "rate" });
  const q = _jget("PQ_", r); if (!q || !q.ph || q.ph !== _ph8(p.ph)) return _json({ ok: false, error: "nf" });
  const out = { ok: true, ref: r, st: q.st || "new", ts: q.ts || 0, at: q.at || 0, name: String(q.name || "").split(" ")[0] };
  if (q.st === "rejected" && q.why) out.why = q.why;
  if (q.st === "info" && q.why) out.why = q.why;
  if (q.st === "approved" && q.link) out.link = q.link;
  return _json(out);
}
/* البرنامج يرسل قراراته (قبول، رفض، طلب معلومات، رابط المتجر) — بمفتاحك فقط */
function _pqset(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); let n = 0;
  (b.l || []).slice(0, 300).forEach(function (x) { const r = _ajNorm(x.r).slice(0, 10); if (r.length < 5) return; const q = _jget("PQ_", r); if (!q) return;
    const st = ["new", "info", "approved", "rejected"].indexOf(x.st) >= 0 ? x.st : q.st; const why = _clean(x.why, 300); const link = _clean(x.link, 300);
    if (q.st === st && (q.why || "") === why && (q.link || "") === (link || q.link || "")) return;
    q.st = st; q.why = why; if (link) q.link = link; q.at = Date.now(); _jput("PQ_", r, q); n++; });
  return _json({ ok: true, n: n });
}
/* ---------- الأسئلة والتعليقات على المنتجات والمتاجر (الإصدار 14 من الخادم) ----------
   الزبون يعلّق بحسابه فقط، وينشر فورًا بعد فلتر تلقائي (لا أرقام ولا روابط). البائع يرد، والإدارة ترى كل شيء وتقرّر. */
function _qT(t) { t = String(t || ""); return /^[ps]_[\w-]{1,60}$/.test(t) ? t : ""; }
function _qBad(s) { const x = String(s || "").replace(/[٠-٩]/g, function (d) { return String(d.charCodeAt(0) - 0x660); }).replace(/[۰-۹]/g, function (d) { return String(d.charCodeAt(0) - 0x6f0); });
  if (/(\d[\s\-.]*){7,}/.test(x)) return "phone"; if (/https?:|www\.|wa\.me|\.com|\.net|\.org|t\.me|@\w/i.test(x)) return "link"; return ""; }
function _qMid(cat, t) { if (t.indexOf("s_") === 0) return t.slice(2); const pid = t.slice(2); const p = (cat.products || []).filter(function (x) { return x.id === pid; })[0]; return p ? (p.m || "") : ""; }
function _qOn(cat, t, mid) { const q = cat.qa || {}; if (q.on === false) return false; if (mid && (q.off || []).indexOf(mid) >= 0) return false; const P = _props();
  if (mid && P.getProperty("QO_" + mid)) return false; if (t.indexOf("p_") === 0 && P.getProperty("QOP_" + t.slice(2))) return false; return true; }
function _qGet(t) { return _jget("Q_", t) || { l: [] }; }
function _qIdx(f) { const I = _jget("Q_", "idx") || { l: [] }; f(I); I.l = I.l.slice(0, 600); _jput("Q_", "idx", I); }
function _qPub(x, ph) { return { id: x.id, ts: x.ts, n: x.n, t: x.t, buyer: !!x.buyer, rep: (x.rep || []).map(function (r) { return { by: r.by, n: r.n, t: r.t, ts: r.ts }; }), mine: !!(ph && x.ph === ph), sm: x.sm ? 1 : 0, rs: +x.rs || 0 }; }
function _qRt(mid) { try { const v = JSON.parse(_props().getProperty("QRT_" + mid) || "null"); return v && v.n >= 2 ? Math.round(v.s / v.n) : 0; } catch (e) { return 0; } }
/* public: a thread (product or store) + whether comments are open + the seller's usual reply time */
function _qlist(p) { const t = _qT(p.tg); if (!t) return _json({ ok: false, error: "t" }); const cat = _catalog(_clean(p.b, 40)) || {}; const mid = _qMid(cat, t);
  const ph = p.s ? _acSess(p.s) : null; const T = _qGet(t);
  return _json({ ok: true, on: _qOn(cat, t, mid), rt: mid ? _qRt(mid) : 0, l: T.l.filter(function (x) { return x.st !== "hid"; }).slice(0, 80).map(function (x) { return _qPub(x, ph); }) }); }
function _qadd(b) { const ph = _acSess(b.s); if (!ph) return _json({ ok: false, error: "session" }); const a = _acGet(ph); if (!a) return _json({ ok: false, error: "session" });
  const t = _qT(b.t); if (!t) return _json({ ok: false, error: "t" }); const text = _clean(b.text, 600); if (text.length < 2) return _json({ ok: false, error: "text" });
  const bad = _qBad(text); if (bad) return _json({ ok: false, error: bad }); if (!_rate("qa_" + ph, 12, 3600)) return _json({ ok: false, error: "rate" });
  const cat = _catalog(_clean(b.b, 40)) || {}; const mid = _qMid(cat, t); if (!_qOn(cat, t, mid)) return _json({ ok: false, error: "off" });
  const pid = t.indexOf("p_") === 0 ? t.slice(2) : ""; const byId = {}; (cat.products || []).forEach(function (x) { byId[x.id] = x; });
  const buyer = (a.orders || []).some(function (o) { return (o.it || []).some(function (i) { return pid ? i.id === pid : (byId[i.id] || {}).m === mid; }); });
  const x = { id: Utilities.getUuid().replace(/-/g, "").slice(0, 16), ts: _now(), ph: ph, n: _clean(String(a.name || "").split(" ")[0], 30) || "زبون", t: text, buyer: buyer, st: "ok", rep: [], fl: 0 };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const T = _qGet(t); const dup = (T.l || []).find(function (y) { return y.ph === ph && y.t === text && _now() - (+y.ts || 0) < 180000; }); if (dup) { lock.releaseLock(); return _json({ ok: true, q: _qPub(dup, ph) }); } T.l.unshift(x); T.l = T.l.slice(0, 200); _jput("Q_", t, T);
    _qIdx(function (I) { I.l.unshift({ t: t, id: x.id, ts: x.ts, mid: mid, ans: false }); });
    a.qs = [{ t: t, id: x.id, ts: x.ts }].concat((a.qs || []).filter(function (q) { return q.id !== x.id; })).slice(0, 30); _jput("A_", ph, a);
  } finally { lock.releaseLock(); }
  _qvBump(t, mid); const pn = pid ? ((byId[pid] || {}).name || "") : ""; const qm = { t: "💬 " + (pn ? "سؤال عن «" + pn.slice(0, 40) + "»" : "سؤال جديد على متجرك"), b: x.n + ": " + text.slice(0, 140), u: { v: "qa", tg: t }, tag: "q_" + t };
  if (mid) _push("m:" + mid, qm); _push("o", { t: "💬 سؤال جديد" + (pn ? " — " + pn.slice(0, 40) : ""), b: x.n + ": " + text.slice(0, 140), u: { go: "s-pqa", url: _appLink(_clean(b.b, 40), "s-pqa", "") || "" }, tag: "qo" }); _PUSHED_O = true;
  try { const c = CacheService.getScriptCache(); if (!c.get("QMAIL")) { c.put("QMAIL", "1", 1800); _mailOwner(_clean(b.b, 40), "💬 سؤال جديد من زبون — " + x.n, ["«" + text + "»", "", _appLink(_clean(b.b, 40), "s-pqa", "") ? "👉 افتح الأسئلة والتعليقات: " + _appLink(_clean(b.b, 40), "s-pqa", "") : "افتح «إدارة أعمالي» ← المنصة العائلية ← الأسئلة والتعليقات."]); } } catch (e) {}
  return _json({ ok: true, q: _qPub(x, ph) }); }
/* the customer's own questions, with replies */
function _qmy(p) { const ph = _acSess(p.s); if (!ph) return _json({ ok: false, error: "session" }); const a = _acGet(ph) || {}; const out = [];
  (a.qs || []).slice(0, 30).forEach(function (q) { const x = _qGet(q.t).l.filter(function (y) { return y.id === q.id; })[0]; if (x) { const o = _qPub(x, ph); o.tg = q.t; o.hid = x.st === "hid"; out.push(o); } });
  return _json({ ok: true, l: out }); }
/* the seller replies (member link) */
function _qrep(b) { const tok = _clean(b.token, 40); const m = _mget(tok); if (!m || m.active === false) return _json({ ok: false, error: "token" }); if (!_rate("qr_" + tok, 60, 3600)) return _json({ ok: false, error: "rate" });
  const t = _qT(b.t); const cat = _catalog(_clean(b.b || m.biz, 40)) || {}; const mid = _qMid(cat, t); if (!t || !mid || mid !== m.mid) return _json({ ok: false, error: "t" });
  const text = _clean(b.text, 600); if (text.length < 2) return _json({ ok: false, error: "text" }); const bad = _qBad(text); if (bad) return _json({ ok: false, error: bad });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const T = _qGet(t); const x = T.l.filter(function (y) { return y.id === _clean(b.id, 20); })[0]; if (!x) return _json({ ok: false, error: "id" });
    const first = !(x.rep || []).some(function (r) { return r.by === "m"; });
    x.rep = (x.rep || []).concat([{ by: "m", n: _clean(m.brand || m.name, 60), t: text, ts: _now() }]).slice(-10); _jput("Q_", t, T);
    _qIdx(function (I) { I.l.forEach(function (e) { if (e.id === x.id) e.ans = true; }); });
    if (first) { const P = _props(); let v = { n: 0, s: 0 }; try { v = JSON.parse(P.getProperty("QRT_" + mid) || "null") || v; } catch (e) {} const mins = Math.max(1, Math.round((_now() - x.ts) / 60000));
      if (v.n >= 30) { v.s = v.s * 29 / 30; v.n = 29; } v.n++; v.s += Math.min(mins, 7 * 1440); P.setProperty("QRT_" + mid, JSON.stringify(v)); }
    _qvBump(t, mid); _push("c:" + x.ph, { t: "↩️ ردّ " + _clean(m.brand || m.name, 40) + " على سؤالك", b: text.slice(0, 160), u: { tg: t, pd: t.indexOf("p_") === 0 ? t.slice(2) : "", st: t.indexOf("s_") === 0 ? t.slice(2) : "" }, tag: "r_" + x.id });
    return _json({ ok: true, q: _qPub(x, "") });
  } finally { lock.releaseLock(); } }
/* the seller's inbox + their switches; they can ask the management to hide a comment (with a reason) — never delete it */
function _qm(p) { const tok = _clean(p.m, 40); const m = _mget(tok); if (!m) return _json({ ok: false, error: "token" }); const mid = m.mid; const P = _props().getProperties();
  const I = (_jget("Q_", "idx") || { l: [] }).l.filter(function (e) { return e.mid === mid; }).slice(0, 120); const seen = {}; const out = [];
  I.forEach(function (e) { if (seen[e.t]) return; seen[e.t] = 1; _qGet(e.t).l.filter(function (x) { return x.st !== "hid"; }).slice(0, 40).forEach(function (x) { const o = _qPub(x, ""); o.tg = e.t; o.hreq = x.hreq ? x.hreq.r : ""; out.push(o); }); });
  out.sort(function (a, b) { return b.ts - a.ts; });
  const poff = Object.keys(P).filter(function (k) { return k.indexOf("QOP_") === 0 && P[k] === mid; }).map(function (k) { return k.slice(4); });
  return _json({ ok: true, l: out.slice(0, 150), off: !!P["QO_" + mid], poff: poff, rt: _qRt(mid) }); }
function _qmset(b) { const tok = _clean(b.token, 40); const m = _mget(tok); if (!m || !m.mid) return _json({ ok: false, error: "token" }); const P = _props(); const mid = m.mid;
  if (b.off !== undefined) { if (b.off) P.setProperty("QO_" + mid, "1"); else P.deleteProperty("QO_" + mid); }
  if (b.pid) { const k = "QOP_" + _clean(b.pid, 60); if (b.poff) P.setProperty(k, mid); else P.deleteProperty(k); }
  if (b.hide) { const t = _qT(b.t); const T = _qGet(t); const x = T.l.filter(function (y) { return y.id === _clean(b.hide, 20); })[0]; if (x && _qMid(_catalog(_clean(b.b || m.biz, 40)) || {}, t) === mid) { x.hreq = { r: _clean(b.r, 160), ts: _now() }; _jput("Q_", t, T); } }
  return _json({ ok: true }); }
/* anyone can report a comment; three reports hide it until the management looks */
function _qflag(b) { const t = _qT(b.t); const ph = b.s ? _acSess(b.s) : null; const who = ph ? "a" + ph : "d" + _clean(b.s || b.fp, 16);
  if (!t || !_rate("qf_" + _clean(b.id, 20) + "_" + who, 1, 86400) || !_rate("g_qflag", 300, 3600)) return _json({ ok: true });
  const T = _qGet(t); const x = T.l.filter(function (y) { return y.id === _clean(b.id, 20); })[0]; if (!x) return _json({ ok: true });
  if (ph) { x.fl = (+x.fl || 0) + 1; if (x.fl >= 3 && x.st === "ok") { x.st = "hid"; x.auto = true; } } else x.fla = (+x.fla || 0) + 1; _jput("Q_", t, T); _qvBump(t, ""); return _json({ ok: true }); }
/* the management: everything, with the private phone of each commenter */
function _qadm(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const I = (_jget("Q_", "idx") || { l: [] }).l.slice(0, 400); const seen = {}; const out = [];
  I.forEach(function (e) { if (seen[e.t]) return; seen[e.t] = 1; _qGet(e.t).l.slice(0, 60).forEach(function (x) { out.push({ tg: e.t, mid: e.mid, id: x.id, ts: x.ts, n: x.n, ph: x.ph, t: x.t, buyer: !!x.buyer, st: x.st, fl: +x.fl || 0, auto: !!x.auto, hreq: x.hreq || null, rep: x.rep || [], cmp: x.cmp || "", sm: x.sm ? 1 : 0, rs: +x.rs || 0 }); }); });
  out.sort(function (a, b) { return b.ts - a.ts; }); const P = _props().getProperties(); const rt = {}; Object.keys(P).forEach(function (k) { if (k.indexOf("QRT_") === 0) rt[k.slice(4)] = _qRt(k.slice(4)); });
  return _json({ ok: true, l: out.slice(0, 600), rt: rt, moff: Object.keys(P).filter(function (k) { return k.indexOf("QO_") === 0; }).map(function (k) { return k.slice(3); }) }); }
function _qmod(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const t = _qT(b.t); if (!t) return _json({ ok: false, error: "t" });
  let res = { ok: true }; let cmpNo = "";
  if (b.act === "cmp") { const T0 = _qGet(t); const x0 = T0.l.filter(function (y) { return y.id === _clean(b.id, 20); })[0]; if (!x0) return _json({ ok: false, error: "id" }); if (x0.cmp) return _json({ ok: true, no: x0.cmp });
    const a0 = _acGet(x0.ph) || {}; const r = JSON.parse(_cmp({ c: { name: a0.name || x0.n, phone: a0.phone || x0.ph, text: "من تعليق على " + (t.indexOf("p_") === 0 ? "منتج" : "متجر") + ": " + x0.t, who: "customer", cat: "تعليق محوّل", biz: _clean(b.b, 40) } }).getContent());
    if (!r.ok) return _json({ ok: false, error: r.error || "cmp" }); cmpNo = r.no; res.no = r.no; }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const T = _qGet(t); const x = T.l.filter(function (y) { return y.id === _clean(b.id, 20); })[0]; if (!x) return _json({ ok: false, error: "id" });
    if (b.act === "hide") { x.st = "hid"; delete x.hreq; } else if (b.act === "show") { x.st = "ok"; x.fl = 0; delete x.auto; delete x.hreq; } else if (b.act === "keep") { delete x.hreq; }
    else if (b.act === "del") { T.l = T.l.filter(function (y) { return y.id !== x.id; }); _qIdx(function (I) { I.l = I.l.filter(function (e) { return e.id !== x.id; }); }); }
    else if (b.act === "reply") { const text = _clean(b.text, 600); if (text.length < 2) return _json({ ok: false, error: "text" }); x.rep = (x.rep || []).concat([{ by: "o", n: _clean(b.n, 40) || "إدارة المنصة", t: text, ts: _now() }]).slice(-10); }
    else if (b.act === "cmp" && cmpNo) { x.cmp = cmpNo; x.rep = (x.rep || []).concat([{ by: "o", n: "إدارة المنصة", t: "حوّلنا ملاحظتك إلى شكوى برقم " + cmpNo + " — تابع حالتها من «الشكاوى» برقمها وهاتفك.", ts: _now() }]); }
    _jput("Q_", t, T); res.q = { st: x.st, cmp: x.cmp || "" }; _qvBump(t, x.mid || "");
    if ((b.act === "reply" || (b.act === "cmp" && cmpNo)) && x.ph) _push("c:" + x.ph, { t: "↩️ ردّت إدارة المنصة على سؤالك", b: x.rep[x.rep.length - 1].t.slice(0, 160), u: { tg: t, pd: t.indexOf("p_") === 0 ? t.slice(2) : "", st: t.indexOf("s_") === 0 ? t.slice(2) : "" }, tag: "r_" + x.id });
  } finally { lock.releaseLock(); } return _json(res); }
/* ---------- صور عالية الجودة وفيديو قصير للمنتجات (الإصدار 14 من الخادم) ----------
   كل ملف يُحفظ في Drive الخاص بك، ولا يُقرأ إلا إذا كان مسجّلًا هنا كوسائط منتج (لا يمكن طلب أي ملف آخر). */
function _mdSave(data, kind) { const d = String(data || ""); const lim = kind === "vid" ? 14500000 : 1300000;
  if (!d || d.length > lim || d.indexOf(kind === "vid" ? "data:video/" : "data:image/") !== 0) return "";
  const id = DriveApp.createFile("idarat-media-" + kind + "-" + Date.now() + ".txt", d, MimeType.PLAIN_TEXT).getId(); _props().setProperty("MD_" + id, kind + "|" + Date.now()); return id; }
function _mdput(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const id = _mdSave(b.data, b.kind === "vid" ? "vid" : "img"); return _json(id ? { ok: true, id: id } : { ok: false, error: "size" }); }
function _media(p) { const id = _clean(p.id, 80); if (!id || !_props().getProperty("MD_" + id)) return _json({ ok: false, error: "id" });
  try { return _json({ ok: true, d: DriveApp.getFileById(id).getBlob().getDataAsString() }); } catch (e) { return _json({ ok: false, error: "gone" }); } }
function _mddel(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); (b.ids || []).slice(0, 50).forEach(function (id) { id = _clean(id, 80); if (_props().getProperty("MD_" + id)) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} _props().deleteProperty("MD_" + id); } }); return _json({ ok: true }); }
/* ---------- الإعجاب وعدم الإعجاب بالمنتجات والمتاجر + تقييم المنصة (الإصدار 14 من الخادم) ---------- */
function _lkVoter(b) { const ph = b.s ? _acSess(b.s) : null; return ph ? "a" + ph : "d" + _clean(b.dv, 24).replace(/[^\w-]/g, ""); }
function _vote(b) { const t = _qT(b.t); const who = _lkVoter(b); if (!t || who.length < 9) return _json({ ok: false, error: "t" }); if (!_rate("lk_" + who, 80, 3600)) return _json({ ok: false, error: "rate" }); if (who.charAt(0) === "d" && (!_rate("lkt_" + t, 40, 3600) || !_rate("g_lkanon", 500, 3600))) return _json({ ok: false, error: "rate" });
  const v = +b.v === 1 ? 1 : +b.v === -1 ? -1 : 0; const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const T = _jget("LK_", t) || { v: {} }; const old = +(T.v[who] || 0); if (old === v) return _json({ ok: true, same: true });
    if (v) T.v[who] = v; else delete T.v[who]; const ks = Object.keys(T.v); if (ks.length > 3000) delete T.v[ks[0]]; _jput("LK_", t, T);
    const A = _jget("LK_", "agg") || { m: {} }; const c = A.m[t] || [0, 0]; if (old === 1) c[0]--; if (old === -1) c[1]--; if (v === 1) c[0]++; if (v === -1) c[1]++; c[0] = Math.max(0, c[0]); c[1] = Math.max(0, c[1]); A.m[t] = c; _jput("LK_", "agg", A);
    try { CacheService.getScriptCache().remove("LKAGG"); } catch (e) {} return _json({ ok: true, lk: c, v: v });
  } finally { lock.releaseLock(); } }
function _lkAgg() { const c = CacheService.getScriptCache(); const k = c.get("LKAGG"); if (k) return JSON.parse(k); const A = (_jget("LK_", "agg") || { m: {} }).m; try { c.put("LKAGG", JSON.stringify(A), 600); } catch (e) {} return A; }
/* platform rating (stars + optional words), one per person, can be changed */
function _prate(b) { const who = _lkVoter(b); if (who.length < 9 || !_rate("pr_" + who, 6, 3600) || (who.charAt(0) === "d" && !_rate("g_pranon", 120, 3600))) return _json({ ok: false, error: "rate" }); const st = Math.max(1, Math.min(5, Math.round(+b.stars || 0)));
  const text = _clean(b.text, 400); if (text && _qBad(text)) return _json({ ok: false, error: _qBad(text) }); const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { const R = _jget("PR_", "all") || { l: [] }; R.l = R.l.filter(function (x) { return x.w !== who; }); R.l.unshift({ w: who, st: st, t: text, n: _clean(b.n, 30), ts: _now() }); R.l = R.l.slice(0, 2000); _jput("PR_", "all", R);
    const n = R.l.length, avg = Math.round(R.l.reduce(function (a, x) { return a + x.st; }, 0) / n * 10) / 10; return _json({ ok: true, avg: avg, n: n }); } finally { lock.releaseLock(); } }
function _prates(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const R = (_jget("PR_", "all") || { l: [] }).l; const d = [0, 0, 0, 0, 0]; R.forEach(function (x) { d[x.st - 1]++; });
  return _json({ ok: true, n: R.length, avg: R.length ? Math.round(R.reduce(function (a, x) { return a + x.st; }, 0) / R.length * 10) / 10 : 0, dist: d, l: R.filter(function (x) { return x.t; }).slice(0, 100).map(function (x) { return { st: x.st, t: x.t, n: x.n, ts: x.ts }; }), lk: _lkAgg() }); }
function _prpub() { const R = (_jget("PR_", "all") || { l: [] }).l; return R.length ? { n: R.length, avg: Math.round(R.reduce(function (a, x) { return a + x.st; }, 0) / R.length * 10) / 10 } : null; }
/* ---------- العضو يختار طريقة البيع وطريقة تواصل الزبائن معه (الإصدار 14 من الخادم) ---------- */
function _mmOf(mid) { const P = _props(); let ct = null; try { ct = JSON.parse(P.getProperty("MC_" + mid) || "null"); } catch (e) {} return { mode: P.getProperty("MM_" + mid) || "", ct: ct }; }
function _mmget(p) { const m = _mget(_clean(p.m, 40)); if (!m || !m.mid) return _json({ ok: false, error: "token" }); const x = _mmOf(m.mid); return _json({ ok: true, mode: x.mode, ct: x.ct, blocked: !!m.noDirect }); }
function _mmode(b) { const m = _mget(_clean(b.token, 40)); if (!m || !m.mid) return _json({ ok: false, error: "token" }); const v = ["pf", "direct", "both"].indexOf(b.mode) >= 0 ? b.mode : "pf";
  if (v !== "pf" && m.noDirect) return _json({ ok: false, error: "blocked" }); _props().setProperty("MM_" + m.mid, v); return _json({ ok: true, mode: v }); }
function _mcset(b) { const m = _mget(_clean(b.token, 40)); if (!m || !m.mid) return _json({ ok: false, error: "token" }); const c = b.ct || {};
  const wa = String(c.wa || "").replace(/\D/g, "").slice(0, 15), em = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(c.em || "").trim()) ? _clean(c.em, 80) : "";
  const hh = function (x) { return /^\d{1,2}:\d{2}$/.test(String(x || "")) ? String(x) : ""; };
  const o = { on: !!c.on && !!(wa || em), wa: wa, em: em, from: hh(c.from), to: hh(c.to), days: (Array.isArray(c.days) ? c.days : []).filter(function (d) { return d >= 0 && d <= 6; }).slice(0, 7), note: _clean(c.note, 80) };
  _props().setProperty("MC_" + m.mid, JSON.stringify(o)); return _json({ ok: true, ct: o }); }
function _appLink(biz, view, id) { try { let u = (_catalog(biz || "") || {}).appUrl || (_catalog("") || {}).appUrl || ""; if (!u) return ""; return String(u).split("#")[0].split("?")[0] + "?go=" + view + (id ? "&rq=" + encodeURIComponent(id) : "") + "#" + view; } catch (e) { return ""; } }
function _mmApply(o) { try { (o.stores || []).forEach(function (s) { const x = _mmOf(s.id); if (x.mode) { s.mode = x.mode; s.direct = x.mode !== "pf" && !s.noDirect; } if (x.ct && x.ct.on) s.ct = x.ct; }); } catch (e) {} }
/* ---------- التوسّع: الأجزاء المتغيرة للكتالوج الثابت، وقياس السعة (الإصدار 17 من الخادم) ---------- */
/* what changes between publishes (likes, reviews, questions, the members' selling choice and contact) — small, cached for a minute */
function _ovl(p) { const b = _clean(p.b, 40); const c = CacheService.getScriptCache(); const k = "OVL_" + b; const hit = c.get(k); if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  const cat = _catalog(b) || {}; const st = {}; (cat.stores || []).forEach(function (s) { const x = _mmOf(s.id); const o = {}; if (x.mode) { o.mode = x.mode; o.direct = x.mode !== "pf" && !s.noDirect; } if (x.ct && x.ct.on) o.ct = x.ct; if (Object.keys(o).length) st[s.id] = o; });
  const qn = {}; try { ((_jget("Q_", "idx") || { l: [] }).l).forEach(function (e) { if (e.t.indexOf("p_") === 0) qn[e.t.slice(2)] = (qn[e.t.slice(2)] || 0) + 1; }); } catch (e) {}
  let rv = {}; try { rv = _rvAgg(); } catch (e) {} let lk = {}; try { lk = _lkAgg(); } catch (e) {}
  const out = JSON.stringify({ ok: true, pts: +cat.pubTs || 0, closed: cat.closed || null, st: st, qn: qn, rv: rv, lk: lk, prate: _prpub() });
  try { if (out.length < 95000) c.put(k, out, 60); } catch (e) {} return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON); }
/* capacity: settings storage, Drive, e-mails left today, catalog sizes — owner only */
function _cap(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const P = _props().getProperties(); let props = 0; Object.keys(P).forEach(function (k) { props += k.length + String(P[k]).length; });
  const out = { ok: true, props: props, propsN: Object.keys(P).length, cat: {} }; try { out.drive = DriveApp.getStorageUsed(); out.driveMax = DriveApp.getStorageLimit(); } catch (e) {} try { out.mail = MailApp.getRemainingDailyQuota(); } catch (e) {}
  String(p.b || "").split(",").slice(0, 6).forEach(function (b) { try { out.cat[b || "main"] = JSON.stringify(_catalog(_clean(b, 40)) || {}).length; } catch (e) {} }); return _json(out); }
/* ---------- إشعارات الهاتف مثل واتساب، والقراءة ✓✓، والتحديث الحي (الإصدار 19 من الخادم) ----------
   Web Push standard (VAPID, ES256): the server signs each push with its own key — no outside service, no account.
   The push carries no content; the phone asks the server what's new (so nothing private travels through Google/Apple). */
const _P256 = { p: BigInt("0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff"), n: BigInt("0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551"),
  G: [BigInt("0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296"), BigInt("0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5")] };
const _B0 = BigInt(0), _B1 = BigInt(1), _B2 = BigInt(2), _B3 = BigInt(3);
function _md(a, m) { const r = a % m; return r < _B0 ? r + m : r; }
function _inv(a, m) { let r0 = _md(a, m), r1 = m, s0 = _B1, s1 = _B0; while (r1 !== _B0) { const q = r0 / r1; let t = r0 - q * r1; r0 = r1; r1 = t; t = s0 - q * s1; s0 = s1; s1 = t; } return _md(s0, m); }
function _ecAdd(P, Q) { const p = _P256.p; if (!P) return Q; if (!Q) return P; let l;
  if (P[0] === Q[0]) { if (_md(P[1] + Q[1], p) === _B0) return null; l = _md((_B3 * P[0] * P[0] - _B3) * _inv(_B2 * P[1], p), p); }
  else l = _md((Q[1] - P[1]) * _inv(Q[0] - P[0], p), p);
  const x = _md(l * l - P[0] - Q[0], p); return [x, _md(l * (P[0] - x) - P[1], p)]; }
function _ecMul(k, P) { let R = null, A = P; while (k > _B0) { if (k & _B1) R = _ecAdd(R, A); A = _ecAdd(A, A); k >>= _B1; } return R; }
function _bh(bytes) { return bytes.map(function (b) { return ((b & 255) + 256).toString(16).slice(1); }).join(""); }
function _hxb(hex) { const o = []; for (let i = 0; i < hex.length; i += 2) o.push(parseInt(hex.substr(i, 2), 16)); return o.map(function (b) { return b > 127 ? b - 256 : b; }); }
function _i2b(x) { let h = x.toString(16); while (h.length < 64) h = "0" + h; return _hxb(h); }
function _b2i(b) { return BigInt("0x" + _bh(b)); }
function _sha(bytes) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes); }
function _hmac(key, bytes) { return Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, bytes, key); }
function _b64u(bytes) { return Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, ""); }
function _pushKeys() { const P = _props(); let d = P.getProperty("PUSH_D"), pub = P.getProperty("PUSH_PUB");
  if (!d || !pub) { const seed = [Utilities.getUuid(), Utilities.getUuid(), Utilities.getUuid(), String(Date.now()), String(Math.random())].join("|");
    const dv = _md(_b2i(_sha(Utilities.newBlob(seed).getBytes())), _P256.n - _B1) + _B1; const Q = _ecMul(dv, _P256.G);
    d = dv.toString(16); pub = _b64u([4].concat(_i2b(Q[0]), _i2b(Q[1]))); P.setProperty("PUSH_D", d); P.setProperty("PUSH_PUB", pub); }
  return { d: BigInt("0x" + d), pub: pub }; }
/* ES256 with a deterministic nonce (RFC 6979) — the same safe method browsers use */
function _es256(msg) { const K0 = _pushKeys(); const n = _P256.n; const h = _sha(Utilities.newBlob(msg).getBytes()); const z = _md(_b2i(h), n); const x = _i2b(K0.d), h1 = _i2b(z);
  let V = [], K = []; for (let i = 0; i < 32; i++) { V.push(1); K.push(0); }
  K = _hmac(K, V.concat([0], x, h1)); V = _hmac(K, V); K = _hmac(K, V.concat([1], x, h1)); V = _hmac(K, V);
  for (let g = 0; g < 50; g++) { V = _hmac(K, V); const k = _b2i(V);
    if (k >= _B1 && k < n) { const R = _ecMul(k, _P256.G); const r = _md(R[0], n); const s = _md(_inv(k, n) * (z + r * K0.d), n); if (r !== _B0 && s !== _B0) return _b64u(_i2b(r).concat(_i2b(s))); }
    K = _hmac(K, V.concat([0])); V = _hmac(K, V); } throw new Error("sign"); }
function _vapid(aud) { const c = CacheService.getScriptCache(); const ck = "VJ_" + aud.replace(/[^\w]/g, "").slice(0, 60); const hit = c.get(ck); if (hit) return hit;
  let sub = "mailto:owner@familysouq.app"; try { const to = (_catalog("") || {}).notifyTo; if (to && /@/.test(to)) sub = "mailto:" + String(to).split(",")[0].trim(); } catch (e) {}
  const enc = function (o) { return _b64u(Utilities.newBlob(JSON.stringify(o)).getBytes()); };
  const un = enc({ typ: "JWT", alg: "ES256" }) + "." + enc({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: sub });
  const jwt = un + "." + _es256(un); try { c.put(ck, jwt, 6 * 3600); } catch (e) {} return jwt; }
/* only the real push services may be called (never an address a visitor invents) */
function _pushOk(u) { const m = String(u || "").match(/^https:\/\/([^\/?#]+)\//); if (!m) return false; const h = m[1].toLowerCase();
  return /^(fcm\.googleapis\.com|android\.googleapis\.com|updates\.push\.services\.mozilla\.com|push\.services\.mozilla\.com|web\.push\.apple\.com|[\w-]+\.push\.apple\.com|[\w.-]+\.notify\.windows\.com)$/.test(h); }
function _sid(endpoint) { return _bh(_sha(Utilities.newBlob(String(endpoint)).getBytes())).slice(0, 20); }
function _plist(k) { try { return JSON.parse(_props().getProperty(k) || "[]"); } catch (e) { return []; } }
/* register / unregister this phone for: a customer (their account), a member (their link), or the owner (the key) */
function _pushsub(b) { const e = String((b.sub || {}).endpoint || ""); if (!_pushOk(e) || e.length > 800) return _json({ ok: false, error: "endpoint" }); if (!_rate("g_psub", 400, 3600)) return _json({ ok: false, error: "rate" });
  let who = ""; if (b.role === "c") { const ph = _acSess(b.s); if (!ph) return _json({ ok: false, error: "session" }); who = "PT_c_" + ph; }
  else if (b.role === "m") { const m = _mget(_clean(b.token, 40)); if (!m || !m.mid) return _json({ ok: false, error: "token" }); who = "PT_m_" + m.mid; }
  else if (b.role === "o") { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); who = "PT_o"; } else return _json({ ok: false, error: "role" });
  const sid = _sid(e); const P = _props(); P.setProperty("PS_" + sid, JSON.stringify({ e: e, ts: _now() })); let l = _plist(who).filter(function (x) { return x !== sid; });
  if (b.on !== false) l.unshift(sid); P.setProperty(who, JSON.stringify(l.slice(0, 8))); return _json({ ok: true, id: sid, k: _pushKeys().pub }); }
function _pushpub() { return _json({ ok: true, k: _pushKeys().pub }); }
/* the phone asks «what's new for me?» right after a push arrives */
function _pushmsg(p) { const sid = _clean(p.id, 24); const c = CacheService.getScriptCache(); const k = "PQ_" + sid; let l = []; try { l = JSON.parse(c.get(k) || "[]"); } catch (e) {} c.remove(k); return _json({ ok: true, l: l }); }
/* send: who = "c:<phone>" | "m:<memberId>" | "o"; msg = {t, b, u, tag} */
function _push(who, msg) { try { const key = who === "o" ? "PT_o" : "PT_" + who.replace(":", "_"); const sids = _plist(key); if (!sids.length) return 0; const P = _props(); const c = CacheService.getScriptCache(); const pub = _pushKeys().pub;
    const reqs = [], ids = []; msg = { t: _clean(msg.t, 80), b: _clean(msg.b, 180), u: msg.u || {}, r: who.charAt(0), tag: msg.tag || "", ts: _now() };
    sids.forEach(function (sid) { let s = null; try { s = JSON.parse(P.getProperty("PS_" + sid) || "null"); } catch (e) {} if (!s || !_pushOk(s.e)) return;
      const k = "PQ_" + sid; let q = []; try { q = JSON.parse(c.get(k) || "[]"); } catch (e) {} q.push(msg); try { c.put(k, JSON.stringify(q.slice(-6)), 6 * 3600); } catch (e) {}
      const aud = s.e.match(/^https:\/\/[^\/]+/)[0]; reqs.push({ url: s.e, method: "post", payload: "", headers: { Authorization: "vapid t=" + _vapid(aud) + ", k=" + pub, TTL: "86400", Urgency: "high" }, muteHttpExceptions: true }); ids.push(sid); });
    if (!reqs.length) return 0; const res = UrlFetchApp.fetchAll(reqs); let dead = [];
    res.forEach(function (r, i) { const code = r.getResponseCode(); if (code === 404 || code === 410) dead.push(ids[i]); });
    if (dead.length) { P.setProperty(key, JSON.stringify(sids.filter(function (x) { return dead.indexOf(x) < 0; }))); dead.forEach(function (d) { P.deleteProperty("PS_" + d); }); }
    return reqs.length - dead.length; } catch (e) { return 0; } }
/* live: a tiny «has anything changed?» answered from memory — the page fetches the full list only when it has */
function _qvBump(t, mid) { try { const c = CacheService.getScriptCache(); const v = String(_now()); const o = {}; o["QV_" + t] = v; o["QV_all"] = v; if (mid) o["QV_m_" + mid] = v; c.putAll(o, 21600); } catch (e) {} }
function _qv(p) { const c = CacheService.getScriptCache(); let k = "";
  if (p.tg) { const t = _qT(p.tg); if (t) k = "QV_" + t; } else if (p.m) { const m = _mget(_clean(p.m, 40)); if (m && m.mid) k = "QV_m_" + m.mid; } else if (p.key === OWNER_KEY) k = "QV_all";
  return _json({ ok: true, v: k ? +(c.get(k) || 0) : 0 }); }
/* ✓✓ read: the member (or the management) read the question; the customer read the reply */
function _qseen(b) { const items = (b.items || []).slice(0, 40); if (!items.length) return _json({ ok: true }); let mid = "", ph = "", owner = false;
  if (b.role === "m") { const m = _mget(_clean(b.token, 40)); if (!m || !m.mid) return _json({ ok: false, error: "token" }); mid = m.mid; }
  else if (b.role === "c") { ph = _acSess(b.s); if (!ph) return _json({ ok: false, error: "session" }); } else if (b.role === "o" && b.key === OWNER_KEY) owner = true; else return _json({ ok: false, error: "role" });
  const by = {}; items.forEach(function (x) { const t = _qT(x.t); if (t) (by[t] = by[t] || []).push(_clean(x.id, 20)); }); const cat = mid ? (_catalog(_clean(b.b, 40)) || {}) : null;
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { Object.keys(by).forEach(function (t) { if (mid && _qMid(cat, t) !== mid) return; const T = _qGet(t); let ch = false; const now = _now();
      T.l.forEach(function (x) { if (by[t].indexOf(x.id) < 0) return;
        if ((mid || owner) && !x.sm) { x.sm = now; ch = true; }
        if (ph && x.ph === ph && (x.rep || []).length) { const last = x.rep[x.rep.length - 1].ts; if (!x.rs || x.rs < last) { x.rs = now; ch = true; } } });
      if (ch) { _jput("Q_", t, T); _qvBump(t, mid || _qMid(cat || _catalog(_clean(b.b, 40)) || {}, t)); } }); } finally { lock.releaseLock(); }
  return _json({ ok: true }); }
/* ===== (v20) security & sign-in:
   • sellers sign in from the platform with their phone or e-mail + a PIN they choose (the PIN is stored hashed, never readable);
   • forgotten PIN — for customers and sellers: by WhatsApp through the management (b), by e-mail automatically (a), or both —
     the owner chooses in the app;
   • the seller's page opens are logged (time + device type) and the owner can move a seller to a new link (the old one stops);
   • an e-mail to the owner on unusual activity (many wrong PINs, wrong server keys, floods) — at most one per kind per hour;
   • phone notifications for customers: their order's progress, and favourites that are back in stock. ===== */
function _secCfg() { try { return JSON.parse(_props().getProperty("SEC_CFG") || "{}"); } catch (e) { return {}; } }
function _seccfg(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const c = { via: ["wa", "email", "both"].indexOf(b.via) >= 0 ? b.via : "wa", alert: b.alert !== false, alertTo: _clean(b.alertTo, 120) };
  _props().setProperty("SEC_CFG", JSON.stringify(c)); return _json({ ok: true, cfg: c }); }
/* unusual activity → one e-mail per kind per hour */
function _secBad(kind, who) { try { const c = CacheService.getScriptCache(); const k = "SB_" + kind; const n = +(c.get(k) || 0) + 1; c.put(k, String(n), 3600);
  const L = JSON.parse(_props().getProperty("SEC_LOG") || "[]"); L.unshift({ k: kind, w: _clean(who, 60), ts: _now() }); _props().setProperty("SEC_LOG", JSON.stringify(L.slice(0, 60)));
  const lim = { key: 5, mpin: 5, cpin: 8, flood: 1 }[kind] || 5; if (n !== lim) return; const cfg = _secCfg(); if (cfg.alert === false) return;
  const T = { key: "محاولات بمفتاح خادم خاطئ", mpin: "محاولات دخول خاطئة لحساب تاجر", cpin: "محاولات دخول خاطئة لحساب زبون", flood: "طلبات كثيرة جدًا خلال وقت قصير" };
  const to = cfg.alertTo || Session.getEffectiveUser().getEmail(); if (to) MailApp.sendEmail(to, "⚠️ نشاط غير معتاد — " + (T[kind] || kind), [T[kind] || kind, "العدد خلال ساعة: " + n, who ? "الحساب / المصدر: " + who : "", "الوقت: " + new Date().toLocaleString("en-GB"), "", "إن لم تكن أنت: غيّر رابط التاجر من البرنامج، أو مفتاح الخادم، وفعّل التحقق بخطوتين في حساب Google."].filter(String).join("\n")); } catch (e) {} }
function _seclog(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); return _json({ ok: true, l: JSON.parse(_props().getProperty("SEC_LOG") || "[]"), cfg: _secCfg() }); }
/* a login is a phone (last 8 digits) or an e-mail */
function _lgN(x) { x = String(x || "").trim().toLowerCase().replace(/[٠-٩۰-۹]/g, function (d) { return String(d.charCodeAt(0) & 15); }); if (x.indexOf("@") > 0) return /^[^\s@]{1,64}@[^\s@]{2,120}\.[a-z]{2,}$/.test(x) ? x : ""; const d = x.replace(/\D/g, ""); return d.length >= 8 ? d.slice(-8) : ""; }
function _lgH(lg, pin) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "mlg|" + OWNER_KEY.slice(0, 8) + "|" + lg + "|" + pin)); }
function _mpwGet(t) { try { return JSON.parse(_props().getProperty("MPW_" + t) || "null"); } catch (e) { return null; } }
function _mpwset(b) { const t = _clean(b.token, 40); const m = _mget(t); if (!m || m.active === false) return _json({ ok: false, error: "token" }); if (!_rate("mps_" + t, 10, 3600)) return _json({ ok: false, error: "rate" });
  const lg = _lgN(b.login); const pin = String(b.pin || "").replace(/\D/g, ""); if (!lg) return _json({ ok: false, error: "login" }); if (pin.length < 4 || pin.length > 6) return _json({ ok: false, error: "pin" });
  const P = _props(); const other = P.getProperty("MLG_" + lg); if (other && other !== t) return _json({ ok: false, error: "taken" });
  const em0 = _lgN(b.email || (lg.indexOf("@") > 0 ? lg : "")); const em = em0.indexOf("@") > 0 ? em0 : ""; if (em) { const o2 = P.getProperty("MLG_" + em); if (o2 && o2 !== t) return _json({ ok: false, error: "taken" }); }
  const prev = _mpwGet(t); if (prev) { [prev.l, prev.e].forEach(function (x) { if (x && x !== lg && x !== em && P.getProperty("MLG_" + x) === t) P.deleteProperty("MLG_" + x); }); }
  P.setProperty("MLG_" + lg, t); if (em) P.setProperty("MLG_" + em, t); P.setProperty("MPW_" + t, JSON.stringify({ l: lg, h: _lgH(lg, pin), e: em, ts: _now() }));
  return _json({ ok: true, login: lg }); }
function _mlogin(b) { const lg = _lgN(b.login); const pin = String(b.pin || "").replace(/\D/g, ""); if (!lg) return _json({ ok: false, error: "login" });
  if (!_rate("mli_" + lg, 8, 3600) || !_rate("g_mli", 300, 3600)) { _secBad("flood", "دخول تاجر " + lg); return _json({ ok: false, error: "rate" }); }
  const t = _props().getProperty("MLG_" + lg); const r = t && _mpwGet(t); const m = t && _mget(t);
  if (r && m && m.active !== false && r.h === _lgH(r.l, pin)) { _malLog(t, "دخول بالرمز"); return _json({ ok: true, m: t }); }
  const et = _ecUse(lg, pin); if (et) return _json({ ok: true, m: et, np: 1 });
  _secBad("mpin", lg); return _json({ ok: false, error: "pin" }); }
/* (v22) the owner's emergency code — the owner chooses it in the app for one seller; it works ONCE (as the PIN on the sign-in,
   or as the recovery code), then it is gone; it also expires by itself. The seller sees an ordinary code. */
function _ecH(t, c) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "ec|" + OWNER_KEY.slice(0, 8) + "|" + t + "|" + c)); }
function _ecGet(t) { try { return JSON.parse(_props().getProperty("EC_" + t) || "null"); } catch (e) { return null; } }
function _ecTok(lg) { const P = _props(); return P.getProperty("MLG_" + lg) || P.getProperty("ECL_" + lg) || ""; }
function _ecUse(lg, code) { const t = _ecTok(lg); if (!t || !code) return ""; const e = _ecGet(t); const m = _mget(t); if (!e || !m || m.active === false) return "";
  if (+e.exp < _now()) { _props().deleteProperty("EC_" + t); if (e.l) _props().deleteProperty("ECL_" + e.l); return ""; }
  if (e.h !== _ecH(t, code)) return ""; const P = _props(); P.deleteProperty("EC_" + t); if (e.l) P.deleteProperty("ECL_" + e.l);
  const U = JSON.parse(P.getProperty("ECU") || "{}"); U[t] = { ts: _now(), at: e.ts }; P.setProperty("ECU", JSON.stringify(U));
  _malLog(t, "دخول برمز الطوارئ"); return t; }
function _mecset(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const t = _clean(b.token, 40); if (!_mget(t)) return _json({ ok: false, error: "token" });
  const c = String(b.code || "").replace(/\D/g, ""); if (c.length < 4 || c.length > 8) return _json({ ok: false, error: "code" }); const hrs = Math.max(1, Math.min(72, +b.hrs || 24));
  const P = _props(); const old = _ecGet(t); if (old && old.l) P.deleteProperty("ECL_" + old.l);
  const lg = _lgN(b.ph); const pw = _mpwGet(t); let l = ""; if (lg && !(pw && pw.l) && !P.getProperty("MLG_" + lg)) { const o = P.getProperty("ECL_" + lg); if (!o || o === t) { P.setProperty("ECL_" + lg, t); l = lg; } }
  const e = { h: _ecH(t, c), exp: _now() + hrs * 3600e3, ts: _now(), l: l }; P.setProperty("EC_" + t, JSON.stringify(e));
  const U = JSON.parse(P.getProperty("ECU") || "{}"); delete U[t]; P.setProperty("ECU", JSON.stringify(U));
  return _json({ ok: true, exp: e.exp, login: (pw && pw.l) || l || "" }); }
function _mecoff(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const t = _clean(b.token, 40); const e = _ecGet(t); const P = _props(); if (e && e.l) P.deleteProperty("ECL_" + e.l); P.deleteProperty("EC_" + t); return _json({ ok: true }); }
function _mecst(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const PA = _props().getProperties(); const pend = {};
  Object.keys(PA).forEach(function (k) { if (k.indexOf("EC_") !== 0) return; const m = _mget(k.slice(3)); if (!m || !m.mid) return; try { const e = JSON.parse(PA[k]); pend[m.mid] = { exp: e.exp, ts: e.ts }; } catch (x) {} });
  const used = {}; try { const U = JSON.parse(PA.ECU || "{}"); Object.keys(U).forEach(function (t) { const m = _mget(t); if (m && m.mid) used[m.mid] = U[t]; }); } catch (x) {}
  return _json({ ok: true, pend: pend, used: used }); }
/* forgotten PIN — sellers */
function _mforgot(b) { const lg = _lgN(b.login); if (!lg) return _json({ ok: false, error: "login" }); if (!_rate("mf_" + lg, 3, 3600)) return _json({ ok: false, error: "rate" });
  const t = _props().getProperty("MLG_" + lg); const r = t && _mpwGet(t); const m = t && _mget(t); const via = _secCfg().via || "wa"; if (!r || !m) return _json({ ok: true, via: via === "email" ? "email" : "wa" });
  let sent = false; if ((via === "email" || via === "both") && r.e) { const code = String(Math.floor(100000 + Math.random() * 900000)); _props().setProperty("MR_" + t, code + "|" + (_now() + 30 * 60000));
    try { MailApp.sendEmail(r.e, "رمز استعادة الدخول لمتجرك", "رمز الاستعادة: " + code + "\nصالح 30 دقيقة. إن لم تطلبه فتجاهل هذه الرسالة."); sent = true; } catch (e) {} }
  if (!sent || via === "both") { const L = JSON.parse(_props().getProperty("MRQ") || "[]").filter(function (x) { return x.t !== t && _now() - x.ts < 2 * 864e5; }); L.unshift({ t: t, lg: r.l || lg, name: m.brand || m.name || "", ts: _now() }); _props().setProperty("MRQ", JSON.stringify(L.slice(0, 50))); }
  return _json({ ok: true, via: sent ? (via === "both" ? "both" : "email") : "wa" }); }
function _mreqs(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); return _json({ ok: true, l: JSON.parse(_props().getProperty("MRQ") || "[]").map(function (x) { return { lg: x.lg, name: x.name, ts: x.ts, mid: (_mget(x.t) || {}).mid || "" }; }) }); }
function _mcode(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const lg = _lgN(b.login); const t = lg && _props().getProperty("MLG_" + lg); if (!t) return _json({ ok: false, error: "login" });
  const code = String(Math.floor(100000 + Math.random() * 900000)); _props().setProperty("MR_" + t, code + "|" + (_now() + 30 * 60000));
  _props().setProperty("MRQ", JSON.stringify(JSON.parse(_props().getProperty("MRQ") || "[]").filter(function (x) { return x.t !== t; }))); return _json({ ok: true, code: code }); }
function _mreset(b) { const lg = _lgN(b.login); const t0 = lg && _ecTok(lg); if (!t0) return _json({ ok: false, error: "code" }); if (!_rate("mrx_" + lg, 6, 3600)) return _json({ ok: false, error: "rate" });
  const pin = String(b.pin || "").replace(/\D/g, ""); const code = String(b.code || "").replace(/\D/g, ""); if (pin.length < 4 || pin.length > 6) return _json({ ok: false, error: "pin" });
  const P = _props(); let t = P.getProperty("MLG_" + lg) || ""; const v = t ? String(P.getProperty("MR_" + t) || "").split("|") : [];
  if (t && v[0] && +v[1] >= _now() && v[0] === code) P.deleteProperty("MR_" + t); else { const et = _ecUse(lg, code); if (!et) { _secBad("mpin", lg + " (رمز استعادة)"); return _json({ ok: false, error: "code" }); } t = et; }
  const r = _mpwGet(t) || { l: lg, e: "" }; if (!r.l) r.l = lg; r.h = _lgH(r.l, pin); r.ts = _now(); if (!P.getProperty("MLG_" + r.l)) P.setProperty("MLG_" + r.l, t);
  P.setProperty("MPW_" + t, JSON.stringify(r)); _malLog(t, "استعادة الرمز"); return _json({ ok: true, m: t }); }
/* forgotten PIN — customers: e-mail automatically when the owner allows it and the account has an e-mail */
function _acforgot2(b) { const ph = _ph8(b.phone); const via = _secCfg().via || "wa"; const a = _acGet(ph);
  if (a && a.email && (via === "email" || via === "both") && _rate("afm_" + ph, 3, 3600)) { const code = String(Math.floor(100000 + Math.random() * 900000)); _props().setProperty("AR_" + ph, code + "|" + (_now() + 30 * 60000));
    let ok = false; try { MailApp.sendEmail(a.email, "رمز استعادة حسابك", "رمز الاستعادة: " + code + "\nصالح 30 دقيقة. إن لم تطلبه فتجاهل هذه الرسالة."); ok = true; } catch (e) {}
    if (ok && via === "email") return _json({ ok: true, via: "email" }); if (ok) { _acforgot(b); return _json({ ok: true, via: "both" }); } }
  _acforgot(b); return _json({ ok: true, via: "wa" }); }
/* the seller's page opens: time + device type, the last 40 */
function _malLog(t, what) { try { const k = "MAL_" + t; const L = JSON.parse(_props().getProperty(k) || "[]"); const last = L[0]; if (last && _now() - last.ts < 10 * 60000 && last.w === what) return;
  L.unshift({ ts: _now(), w: _clean(what, 30) }); _props().setProperty(k, JSON.stringify(L.slice(0, 40))); } catch (e) {} }
function _malog(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const PA = _props().getProperties(); const out = {};
  Object.keys(PA).forEach(function (k) { if (k.indexOf("MAL_") !== 0) return; const m = _mget(k.slice(4)); if (!m || !m.mid) return; try { out[m.mid] = JSON.parse(PA[k]).slice(0, 20); } catch (e) {} });
  return _json({ ok: true, l: out }); }
/* a seller moves to a new link: the sign-in and the log follow, the old link stops at the next sync */
function _mrekey(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const o = _clean(b.old, 40), n = _clean(b.new, 40); if (o.length < 16 || n.length < 16) return _json({ ok: false, error: "token" });
  const P = _props(); const r = _mpwGet(o); if (r) { P.setProperty("MPW_" + n, JSON.stringify(r)); P.deleteProperty("MPW_" + o); if (r.l) P.setProperty("MLG_" + r.l, n); if (r.e) P.setProperty("MLG_" + r.e, n); }
  const l = P.getProperty("MAL_" + o); if (l) { P.setProperty("MAL_" + n, l); P.deleteProperty("MAL_" + o); } P.deleteProperty("MR_" + o); _jdel("M_", o); return _json({ ok: true }); }
/* phone notifications for customers */
function _pushc(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const ph = _ph8(b.ph); if (ph.length < 8) return _json({ ok: false, error: "phone" });
  return _json({ ok: true, n: _push("c:" + ph, { t: b.t, b: b.b, u: b.u || {}, tag: _clean(b.tag, 40) }) }); }
function _favsync(b) { const ph = _acSess(b.s); if (!ph) return _json({ ok: false, error: "session" }); if (!_rate("fv_" + ph, 60, 3600)) return _json({ ok: false, error: "rate" });
  const a = _acGet(ph); if (!a) return _json({ ok: false, error: "session" }); const now = (Array.isArray(b.ids) ? b.ids : []).slice(0, 60).map(function (x) { return _clean(x, 60); }).filter(String); const before = a.fav || [];
  const P = _props(); const upd = function (pid, add) { const k = "FX_" + pid; let l = []; try { l = JSON.parse(P.getProperty(k) || "[]"); } catch (e) {} l = l.filter(function (x) { return x !== ph; }); if (add) l.unshift(ph); if (l.length) P.setProperty(k, JSON.stringify(l.slice(0, 300))); else P.deleteProperty(k); };
  before.filter(function (x) { return now.indexOf(x) < 0; }).forEach(function (x) { upd(x, false); }); now.filter(function (x) { return before.indexOf(x) < 0; }).forEach(function (x) { upd(x, true); });
  a.fav = now; _jput("A_", ph, a); return _json({ ok: true, n: now.length }); }
function _pushfav(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const pid = _clean(b.pid, 60); let l = []; try { l = JSON.parse(_props().getProperty("FX_" + pid) || "[]"); } catch (e) {}
  let n = 0; l.slice(0, 200).forEach(function (ph) { n += _push("c:" + ph, { t: b.t, b: b.b, u: b.u || {}, tag: "rs_" + pid }); }); return _json({ ok: true, to: l.length, n: n }); }

/* ===== (v21) moving the server to another Google account =====
   mvstat  — counts (owner key): how many settings, records, catalogs, order rows; and whether this server has moved.
   mvexp   — export one page (owner key): settings (page 0), JSON records and catalogs, then the orders sheet; byte-budgeted pages.
   mvimp   — import one page (owner key) into THIS server.
   mvset   — (owner key) mark this server as moved to a new address (or undo with to=""). While moved, every request
             gets {moved: <new address>} so customers' pages and your app follow to the new server by themselves. */
const MV_SKIP = { SS: 1, DATA_FOLDER: 1, MOVED_TO: 1 };
function _mvKeys() { return Object.keys(_props().getProperties()).sort(); }
function _mvStat(p) {
  if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const all = _props().getProperties(); let props = 0, recs = 0, cats = 0, bytes = 0;
  Object.keys(all).forEach(function (k) { bytes += k.length + String(all[k]).length; if (k.charAt(0) === "F" && /^F[A-Z]+_/.test(k)) recs++; else if (k.indexOf("CAT_FILE") === 0) cats++; else if (!MV_SKIP[k]) props++; });
  let rows = 0; try { const ssId = all.SS; if (ssId) { const sh = SpreadsheetApp.openById(ssId).getSheetByName(SHEET_NAME); if (sh) rows = Math.max(0, sh.getLastRow() - 1); } } catch (e) {}
  return _json({ ok: true, v: SRV_V, props: props, recs: recs, cats: cats, rows: rows, bytes: bytes, moved: all.MOVED_TO || "", owner: (function () { try { return Session.getEffectiveUser().getEmail(); } catch (e) { return ""; } })() });
}
function _mvExp(p) {
  if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const all = _props().getProperties(); const keys = Object.keys(all).sort(); const cur = Math.max(0, +p.c || 0); const out = { ok: true, v: SRV_V, props: null, recs: [], cats: [], rows: null, next: null };
  if (cur === 0) { out.props = {}; keys.forEach(function (k) { if (MV_SKIP[k] || /^F[A-Z]+_/.test(k) || k.indexOf("CAT_FILE") === 0) return; out.props[k] = all[k]; }); }
  const recKeys = keys.filter(function (k) { return /^F[A-Z]+_/.test(k); }); const catKeys = keys.filter(function (k) { return k.indexOf("CAT_FILE") === 0; });
  const list = recKeys.concat(catKeys); let i = cur, budget = 3500000, t0 = Date.now();
  while (i < list.length && budget > 0 && Date.now() - t0 < 200000) {
    const k = list[i]; const fid = String(all[k] || "").split("|")[0]; let s = "";
    try { s = DriveApp.getFileById(fid).getBlob().getDataAsString(); } catch (e) { s = ""; }
    if (s) { if (k.indexOf("CAT_FILE") === 0) out.cats.push({ k: k, v: s }); else out.recs.push({ k: k.slice(1), v: s }); budget -= s.length; }
    i++;
  }
  if (i < list.length) { out.next = i; out.total = list.length; return _json(out); }
  /* last page: the orders sheet (history), when asked */
  if (p.rows === "1") { try { const ssId = all.SS; if (ssId) { const sh = SpreadsheetApp.openById(ssId).getSheetByName(SHEET_NAME); if (sh && sh.getLastRow() > 1) out.rows = sh.getRange(2, 1, Math.min(sh.getLastRow() - 1, 20000), sh.getLastColumn()).getValues(); } } catch (e) {} }
  out.total = list.length; return _json(out);
}
function _mvImp(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const pr = _props(); let n = 0;
  if (b.props && typeof b.props === "object") { const o = {}; Object.keys(b.props).forEach(function (k) { if (!MV_SKIP[k] && !/^F[A-Z]+_/.test(k) && k.indexOf("CAT_FILE") !== 0) o[k] = String(b.props[k]); }); pr.setProperties(o, false); n += Object.keys(o).length; }
  (b.recs || []).forEach(function (r) { const ck = String(r.k || ""); const i = ck.indexOf("_"); if (i < 1) return; let obj = null; try { obj = JSON.parse(r.v); } catch (e) { return; } _jput(ck.slice(0, i + 1), ck.slice(i + 1), obj); n++; });
  (b.cats || []).forEach(function (c) { const biz = String(c.k || "") === "CAT_FILE" ? "" : String(c.k || "").replace(/^CAT_FILE_/, ""); try { _catFile(biz).setContent(String(c.v || "{}")); _catDrop(biz); n++; } catch (e) {} });
  if (b.rows && b.rows.length) { try { const sh = _sheet(); const w = b.rows[0].length; sh.getRange(sh.getLastRow() + 1, 1, b.rows.length, w).setValues(b.rows); n += b.rows.length; } catch (e) {} }
  return _json({ ok: true, v: SRV_V, n: n });
}
function _mvSet(b) {
  if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  const to = _clean(b.to, 300);
  if (to && !/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(to) && !/^http:\/\/localhost:\d+\/$/.test(to)) return _json({ ok: false, error: "url" });
  if (to) _props().setProperty("MOVED_TO", to); else _props().deleteProperty("MOVED_TO");
  return _json({ ok: true, v: SRV_V, moved: to });
}
function _mvGate(a) { const to = _props().getProperty("MOVED_TO"); if (!to) return null; if (a === "mvstat" || a === "mvexp" || a === "mvset") return null; return _json({ ok: false, error: "moved", moved: to, v: SRV_V }); }
/* ---------- (v24) Supabase: كل طلب وشكوى ومنتج وتاجر يُنسخ إلى قاعدة البيانات الجديدة ----------
   المفتاح السري (service_role) يُحفظ في خصائص السكربت فقط — لا يُرسَل لأي صفحة ولا يُعاد أبدًا.
   إذا تعذّر الإرسال يُحفظ في ورقة «مزامنة Supabase» ويُعاد تلقائيًا مع الإرسال التالي. */
function _sbCfg() { const P = _props(); const u = String(P.getProperty("SUPABASE_URL") || "").replace(/\/+$/, ""); const k = String(P.getProperty("SUPABASE_SERVICE") || "");
  return (/^https:\/\/[a-z0-9-]+\.supabase\.co$/.test(u) && k.length > 30) ? { u: u, k: k } : null; }
function _sbCall(fn, body, cfg) { const c = cfg || _sbCfg(); if (!c) return { ok: false, off: true };
  try { const r = UrlFetchApp.fetch(c.u + "/rest/v1/rpc/" + fn, { method: "post", contentType: "application/json", headers: _sbHdr(c.k), payload: JSON.stringify({ p: body }), muteHttpExceptions: true });
    const code = r.getResponseCode(); const t = String(r.getContentText() || ""); let j = null; try { j = JSON.parse(t); } catch (e) {}
    if (code >= 200 && code < 300) { if (!cfg) _sbMark(true, fn); return j && typeof j === "object" ? j : { ok: true }; }
    if (!cfg) _sbMark(false, fn + " " + code + " " + t.slice(0, 160)); return { ok: false, code: code, error: t.slice(0, 160) };
  } catch (e) { if (!cfg) _sbMark(false, fn + " " + String(e).slice(0, 160)); return { ok: false, error: String(e).slice(0, 160) }; } }
/* new secret keys (sb_secret_…) go only in «apikey»; old service_role keys (eyJ…) also in Authorization */
function _sbHdr(k) { const h = { apikey: k }; if (/^eyJ/.test(k)) h.Authorization = "Bearer " + k; return h; }
function _sbMark(ok, d) { try { const P = _props(); if (ok) P.setProperty("SB_OK", String(Date.now())); else P.setProperty("SB_ERR", JSON.stringify({ at: Date.now(), d: String(d).slice(0, 220) })); } catch (e) {} }
function _sbQSheet() { return _shN("مزامنة Supabase", ["الوقت", "الدالة", "المرجع", "json", "الحالة", "المحاولات"]); }
/* orders, complaints and their status are written to the queue only (the customer never waits for Supabase);
   the queue is sent when the app checks for orders, from «الحالة», or every 5 minutes with sbInstallTrigger */
const SB_LATER = { bridge_order: 1, bridge_ticket: 1, bridge_ticket_status: 1 };
function _sbEnq(fn, body, ref) { try { const s = JSON.stringify(body); if (s.length < 45000) _sbQSheet().appendRow([new Date(), fn, String(ref || "").slice(0, 60), s, "", 0]); } catch (e) {} }
/* owner actions (catalog, merchants) are sent at once; if that fails they join the queue */
function _sbQ(fn, body, ref) { if (!_sbCfg()) return; if (SB_LATER[fn]) { _sbEnq(fn, body, ref); return; } let r = null; try { r = _sbCall(fn, body); } catch (e) { r = { ok: false }; }
  if (r && r.ok !== false) { try { _sbFlush(5); } catch (e) {} return; }
  try { const s = JSON.stringify(body); if (s.length < 45000) _sbQSheet().appendRow([new Date(), fn, String(ref || "").slice(0, 60), s, "", 1]); } catch (e) {} }
function _sbFlush(max) { if (!_sbCfg()) return 0; const sh = _sbQSheet(); const n = sh.getLastRow(); const P = _props(); const p0 = Math.max(2, +P.getProperty("SB_QP") || 2); if (n < p0) return 0;
  const rows = sh.getRange(p0, 1, n - p0 + 1, 6).getValues(); let done = 0, tried = 0, fails = 0;
  for (let i = 0; i < rows.length && tried < (max || 20); i++) { const r = rows[i]; if (r[4] === "ok" || +r[5] >= 25) continue; if (fails >= 2) break; tried++; let b = null; try { b = JSON.parse(r[3]); } catch (e) {}
    const res = b ? _sbCall(r[1], b) : { ok: false }; if (res && res.ok !== false) { sh.getRange(p0 + i, 5).setValue("ok"); rows[i][4] = "ok"; done++; } else { fails++; rows[i][5] = (+r[5] || 0) + 1; sh.getRange(p0 + i, 6).setValue(rows[i][5]); } }
  let k = 0; while (k < rows.length && (rows[k][4] === "ok" || +rows[k][5] >= 25)) k++; if (k) P.setProperty("SB_QP", String(p0 + k));
  return done; }
function _sbPending() { try { const sh = _sbQSheet(); const n = sh.getLastRow(); const p0 = Math.max(2, +_props().getProperty("SB_QP") || 2); if (n < p0) return 0; return sh.getRange(p0, 5, n - p0 + 1, 1).getValues().filter(function (x) { return x[0] !== "ok"; }).length; } catch (e) { return 0; } }
/* run from the Apps Script editor: sbInstallTrigger once → the queue is sent every 5 minutes even when the app is closed */
function sbSyncNow() { _sbFlush(60); }
function sbInstallTrigger() { const F = ["sbSyncNow", "sbBackupNow", "sbFilesBackupNow", "sbRestoreTestNow"]; ScriptApp.getProjectTriggers().forEach(function (t) { if (F.indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("sbSyncNow").timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger("sbBackupNow").timeBased().everyDays(1).atHour(3).inTimezone("Asia/Muscat").create();
  ScriptApp.newTrigger("sbFilesBackupNow").timeBased().everyDays(1).atHour(4).inTimezone("Asia/Muscat").create();
  ScriptApp.newTrigger("sbRestoreTestNow").timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(5).inTimezone("Asia/Muscat").create();
  Logger.log("✓ تم التفعيل: مزامنة كل 5 دقائق · نسخة يومية لقاعدة البيانات 3 فجرًا (مع نسخ أسبوعية وشهرية محفوظة) · نسخ يومي للملفات الجديدة 4 فجرًا · اختبار استعادة القاعدة والملفات كل جمعة"); }
/* the published catalog → products + platform settings (pictures stay in the catalog; only public links travel) */
function _sbCat(cat) { const plat = cat.kind === "platform"; const closed = !!cat.closed;
  const P = closed ? [] : (cat.products || []).slice(0, 3000).map(function (p) { return { id: p.id, name: p.name, en: p.en || "", desc: String(p.desc || p.d || "").slice(0, 2000), price: p.price, unit: p.unit || "",
    cat: p.cat || "", m: plat ? (p.m || "") : "", out: !!p.out, opts: Array.isArray(p.opts) ? p.opts.slice(0, 4) : [], kg: !!p.kg, fresh: !!p.fresh, img: /^https:\/\//.test(String(p.img || "")) ? String(p.img).slice(0, 1000) : "" }; });
  return { biz: plat ? "platform" : (cat.biz || "own"), full: !closed, stores: plat ? (cat.stores || []).slice(0, 2000).map(function (s) { return { id: s.id, name: s.name }; }) : [], products: P,
    settings: plat ? { name: cat.store || "", wa: cat.wa || "", paused: closed, pauseT: cat.closedT || "", pausedMsg: closed ? cat.closed : "", pauseSorry: cat.closedSorry || "", pauseBack: cat.closedBack || "", feeOpt: cat.feeOpt || "", fresh: cat.fresh || {} } : null }; }
/* merchants sent by the app (same list the portal uses) */
function _sbSellers(list) { return { merchants: (list || []).slice(0, 3000).filter(function (m) { return m && m.mid; }).map(function (m) {
  return { id: _clean(m.mid, 40), name: _clean(m.name, 80), brand: _clean(m.brand, 80), ph: _clean(m.ph, 30), active: m.active !== false, model: m.model === "price" ? "price" : "commission", rate: +m.rate || 0,
    managed: !!m.managed, fresh: !!m.fresh, cap: _clean(m.cap, 120), types: _clean(m.ftypes, 160) }; }) }; }
/* owner: connect (url + service key are checked against Supabase before saving; the key never comes back) */
function _sbSet(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const P = _props();
  if (b.off) { P.deleteProperty("SUPABASE_URL"); P.deleteProperty("SUPABASE_SERVICE"); return _json({ ok: true, on: false }); }
  const u = String(b.url || "").trim().replace(/\/+$/, ""); const k = String(b.service || "").trim();
  if (!/^https:\/\/[a-z0-9-]+\.supabase\.co$/.test(u)) return _json({ ok: false, error: "url" });
  if (k.length < 30) return _json({ ok: false, error: "keyfmt" });
  const t = _sbCall("bridge_status", {}, { u: u, k: k }); if (!t || t.ok === false) { const d = String(t && t.error || ""); return _json({ ok: false, error: /permission|authoriz|صلاحي|إذن|UrlFetchApp/i.test(d) ? "perm" : t && (t.code === 401 || t.code === 403) ? "key" : t && t.code === 404 ? "schema" : "reach", code: t && t.code || 0, detail: d.slice(0, 200) }); }
  P.setProperty("SUPABASE_URL", u); P.setProperty("SUPABASE_SERVICE", k); _sbMark(true, "set");
  return _json({ ok: true, on: true, status: t }); }
function _sbStat(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const c = _sbCfg(); const P = _props(); let err = null; try { err = JSON.parse(P.getProperty("SB_ERR") || "null"); } catch (e) {}
  if (!c) return _json({ ok: true, on: false });
  let fl = 0; try { fl = _sbFlush(40); } catch (e) {}
  const st = _sbCall("bridge_status", {}); return _json({ flushed: fl,  ok: true, on: true, url: c.u, reach: !!(st && st.ok !== false), status: st, lastOk: +P.getProperty("SB_OK") || 0, err: err, pending: _sbPending() }); }
/* owner: copy everything already stored (orders + complaints), in pages */
function _sbMigrate(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); if (!_sbCfg()) return _json({ ok: false, error: "off" });
  const from = Math.max(0, +b.from || 0), size = Math.min(150, Math.max(10, +b.size || 80)); const t0 = Date.now(); let sent = 0, failed = 0, total = 0;
  const which = b.what === "cmp" ? "cmp" : "ord";
  const sh = which === "ord" ? _sheet() : _shN("الشكاوى", ["رقم الشكوى"]); const n = sh.getLastRow(); total = Math.max(0, n - 1);
  if (total > 0 && from < total) { const W = sh.getLastColumn(); const rows = sh.getRange(2 + from, 1, Math.min(size, total - from), W).getValues();
    for (let i = 0; i < rows.length; i++) { if (Date.now() - t0 > 240000) break; let rec = null; const js = rows[i][W - 1]; try { rec = JSON.parse(js); } catch (e) {}
      if (!rec || !(rec.id || rec.no)) { failed++; continue; }
      const r = _sbCall(which === "ord" ? "bridge_order" : "bridge_ticket", rec); if (r && r.ok !== false) sent++; else failed++; } }
  const next = Math.min(total, from + sent + failed);
  return _json({ ok: true, what: which, total: total, from: from, next: next, sent: sent, failed: failed, done: next >= total, flushed: _sbFlush(20) }); }

/* شغّلها مرة واحدة من محرر Apps Script (Run) لمنح الخادم إذن الاتصال بـ Supabase */
function sbAuthorize() { const r = UrlFetchApp.fetch("https://supabase.com", { muteHttpExceptions: true }); Logger.log("✓ تم منح إذن الاتصال الخارجي (" + r.getResponseCode() + ") — ارجع للبرنامج واضغط «🔌 اربط Supabase»"); }

/* ---------- (v25) pictures → Supabase Storage: every picture inside the catalog becomes a fast, cached CDN link ----------
   uploaded once (by fingerprint), up to 240 new pictures per publish; the catalog the visitors download becomes small. */
var _SB_REG = [];
function _sbRegFlush() { const R = _SB_REG; _SB_REG = []; if (!R.length || !_sbCfg()) return; for (let i = 0; i < R.length; i += 200) _sbCall("bridge_media_add", { files: R.slice(i, i + 200) }); _sbCall("bridge_media_touch", { hashes: R.map(function (x) { return x.hash; }) }); }
function _sbHex(v) { return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, v).map(function (b) { return ("0" + (b & 255).toString(16)).slice(-2); }).join(""); }
function _sbImgSheet() { return _shN("صور Supabase", ["البصمة", "الرابط", "الوقت"]); }
function _sbImgs(cat) { const c = _sbCfg(); if (!c || !cat || typeof cat !== "object") return cat;
  const want = {};
  const walk = function (o, depth) { if (!o || typeof o !== "object" || depth > 8) return; const ks = Object.keys(o);
    for (let i = 0; i < ks.length; i++) { const k = ks[i]; const v = o[k];
      if (typeof v === "string") { if (v.length > 1200 && v.indexOf("data:image/") === 0) { const m = /^data:(image\/(jpeg|png|webp));base64,/.exec(v);
          if (m) { const h = _sbHex(v); if (!want[h]) want[h] = { t: m[1], x: m[2] === "jpeg" ? "jpg" : m[2], v: v, at: [], ctx: _sbCtx(o) }; want[h].at.push([o, k]); } } }
      else if (v && typeof v === "object") walk(v, depth + 1); } };
  walk(cat, 0); const hs = Object.keys(want); if (!hs.length) return cat;
  const sh = _sbImgSheet(); const known = {}; const n = sh.getLastRow(); if (n > 1) sh.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) { if (r[0]) known[r[0]] = r[1]; });
  const base = c.u + "/storage/v1/object/"; const t0 = Date.now();
  /* each partner's storage follows their package: pictures beyond the limit are not uploaded (they stay inside the catalog) */
  let Qm = {}; try { const qr = _sbCall("bridge_media_quota", {}); Qm = (qr && qr.sellers) || {}; } catch (e) {}
  const size = function (h) { const v = want[h].v; const pad = /==$/.test(v) ? 2 : /=$/.test(v) ? 1 : 0; return Math.floor((v.length - v.indexOf(",") - 1) * 3 / 4) - pad; };
  const todo = hs.filter(function (h) { if (known[h]) return false; const sl = want[h].ctx.seller; const q = sl && Qm[sl]; if (q) { if (q.used + size(h) > q.quota) { want[h].over = 1; return false; } q.used += size(h); } return true; }).slice(0, 240);
  const reg = [];
  for (let i = 0; i < todo.length; i += 20) { if (Date.now() - t0 > 150000) break; const part = todo.slice(i, i + 20);
    const reqs = part.map(function (h) { const w = want[h]; const hd = _sbHdr(c.k); hd["x-upsert"] = "true"; hd["cache-control"] = "max-age=31536000";
      return { url: base + "product-public/c/" + h + "." + w.x, method: "post", contentType: w.t, headers: hd, payload: Utilities.base64Decode(w.v.slice(w.v.indexOf(",") + 1)), muteHttpExceptions: true }; });
    let res = []; try { res = UrlFetchApp.fetchAll(reqs); } catch (e) { _sbMark(false, "storage " + String(e).slice(0, 120)); break; }
    res.forEach(function (r, j) { const code = r.getResponseCode(); const h = part[j]; if (code >= 200 && code < 300) { const url = base + "public/product-public/c/" + h + "." + want[h].x; known[h] = url; sh.appendRow([h, url, new Date()]);
        reg.push({ bucket: "product-public", path: "c/" + h + "." + want[h].x, mime: want[h].t, size: size(h), product: want[h].ctx.product || "", seller: want[h].ctx.seller || "", hash: h, name: want[h].ctx.name || "" }); }
      else _sbMark(false, "storage " + code + " " + String(r.getContentText() || "").slice(0, 120)); }); }
  hs.forEach(function (h) { if (known[h]) want[h].at.forEach(function (p) { p[0][p[1]] = known[h]; }); });
  /* registered after the products are synced (so each picture links to its product and partner) — see _sbRegFlush */
  _SB_REG = hs.filter(function (h) { return known[h]; }).map(function (h) { return { bucket: "product-public", path: String(known[h]).split("/product-public/")[1], mime: want[h].t, size: size(h), product: want[h].ctx.product || "", seller: want[h].ctx.seller || "", hash: h, name: want[h].ctx.name || "" }; });
  const over = hs.filter(function (h) { return want[h].over; }).length; if (over) _sbMark(false, "quota " + over);
  return cat; }
/* who a picture belongs to: a product (id + price, partner in m) or a store (id + name) */
function _sbCtx(o) { if (!o || typeof o !== "object" || Array.isArray(o)) return {};
  if (o.id && o.price != null) return { product: String(o.id).slice(0, 80), seller: o.m ? String(o.m).slice(0, 40) : "", name: String(o.name || "").slice(0, 100) };
  if (o.id && o.name) return { seller: String(o.id).slice(0, 40), name: String(o.name || "").slice(0, 100) };
  return {}; }
/* owner: reports straight from the database */
function _sbRep(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); if (!_sbCfg()) return _json({ ok: false, error: "off" }); try { _sbFlush(40); } catch (e) {}
  const r = _sbCall("bridge_report", { days: Math.min(366, Math.max(1, +b.days || 30)) }); return _json(r && r.ok !== false ? r : { ok: false, error: "reach" }); }

/* ---------- (v26) 🔒 ملفات العملاء الخاصة: حاوية خاصة + روابط مؤقتة 5 دقائق + تحقق ملكية ---------- */
const SB_CMIME = { "image/jpeg": "jpg", "image/png": "png", "image/webp": "webp", "image/heic": "heic", "application/pdf": "pdf" };
function _sbRef(r) { return String(r || "").replace(/[^A-Za-z0-9_-]/g, "_").slice(0, 60); }
function _sbStorage(method, path, opt) { const c = _sbCfg(); if (!c) return null; const hd = _sbHdr(c.k); opt = opt || {}; Object.keys(opt.headers || {}).forEach(function (k) { hd[k] = opt.headers[k]; });
  const o = { method: method, headers: hd, muteHttpExceptions: true }; if (opt.payload != null) o.payload = opt.payload; if (opt.contentType) o.contentType = opt.contentType;
  return UrlFetchApp.fetch(c.u + "/storage/v1/" + path, o); }
function _sbCf(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); if (!_sbCfg()) return _json({ ok: false, error: "off" });
  const ref = _sbRef(b.ref); if (!ref) return _json({ ok: false, error: "ref" }); const op = b.op;
  if (op === "list") return _json(_sbCall("bridge_cfile_list", { ref: ref }));
  if (op === "up") { const d = String(b.data || ""); const m = /^data:([a-z]+\/[a-z0-9.+-]+);base64,/.exec(d); if (!m || !SB_CMIME[m[1]]) return _json({ ok: false, error: "type" });
    const bytes = Utilities.base64Decode(d.slice(d.indexOf(",") + 1)); if (bytes.length > 10485760) return _json({ ok: false, error: "size" });
    const path = "c/" + ref + "/" + Utilities.getUuid().replace(/-/g, "").slice(0, 20) + "." + SB_CMIME[m[1]];
    const r = _sbStorage("post", "object/customer-private/" + path, { contentType: m[1], payload: bytes, headers: { "x-upsert": "false", "cache-control": "no-store" } });
    if (!r || r.getResponseCode() >= 300) return _json({ ok: false, error: "upload", code: r ? r.getResponseCode() : 0 });
    const ad = _sbCall("bridge_media_add", { files: [{ bucket: "customer-private", path: path, mime: m[1], size: bytes.length, cref: ref, phone: _clean(b.phone, 30), name: _clean(b.name, 120) || "ملف", w: +b.w || 0, h: +b.h || 0, purpose: b.avatar ? "customer_profile" : "" }] });
    if (b.avatar && ad && ad.ids && ad.ids[0]) _sbCall("bridge_cfile_avatar", { ref: ref, id: ad.ids[0], phone: _clean(b.phone, 30) });
    return _json(_sbCall("bridge_cfile_list", { ref: ref })); }
  if (op === "avatar") { const r = _sbCall("bridge_cfile_avatar", { ref: ref, id: _clean(b.id, 40), phone: _clean(b.phone, 30) }); if (!r || !r.ok) return _json(r || { ok: false }); return _json(_sbCall("bridge_cfile_list", { ref: ref })); }
  if (op === "url") { const g = _sbCall("bridge_cfile_get", { ref: ref, id: _clean(b.id, 40) }); if (!g || !g.ok) return _json({ ok: false, error: "owner" });
    const r = _sbStorage("post", "object/sign/customer-private/" + g.path, { contentType: "application/json", payload: JSON.stringify({ expiresIn: 300 }) }); let j = null; try { j = JSON.parse(r.getContentText()); } catch (e) {}
    const su = j && (j.signedURL || j.signedUrl); if (!su) return _json({ ok: false, error: "sign" });
    return _json({ ok: true, url: _sbCfg().u + "/storage/v1" + (su.charAt(0) === "/" ? su : "/" + su), name: g.name, mime: g.mime, expires: 300 }); }
  if (op === "del") { const g = _sbCall("bridge_cfile_del", { ref: ref, id: _clean(b.id, 40) }); if (!g || !g.ok) return _json({ ok: false, error: "owner" });
    try { _sbStorage("delete", "object/customer-private/" + g.path); } catch (e) {} return _json(_sbCall("bridge_cfile_list", { ref: ref })); }
  return _json({ ok: false, error: "op" }); }
/* ---------- (v26) 🗂️ Media Manager ---------- */
function _sbMm(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); if (!_sbCfg()) return _json({ ok: false, error: "off" }); return _json(_sbCall("bridge_media_report", {})); }
/* ---------- (v26) 💾 النسخ الاحتياطي المستقل في Google Drive ----------
   يومي: قاعدة البيانات كاملة (كل الجداول) · أسبوعي: الملفات (صور المنتجات وملفات العملاء) · أسبوعي: اختبار استعادة */
function _sbFolder(key, name) { const P = _props(); const id = P.getProperty(key); if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} } const f = DriveApp.createFolder(name); P.setProperty(key, f.getId()); return f; }
function _sbRest(path) { const c = _sbCfg(); const r = UrlFetchApp.fetch(c.u + "/rest/v1/" + path, { method: "get", headers: _sbHdr(c.k), muteHttpExceptions: true }); if (r.getResponseCode() >= 300) throw new Error("rest " + r.getResponseCode()); return JSON.parse(r.getContentText() || "[]"); }
function _sbBackupDb() { if (!_sbCfg()) return { ok: false, error: "off" }; const t0 = Date.now(); const cnt = _sbCall("bridge_backup_counts", {}); if (!cnt || !cnt.ok) return { ok: false, error: "reach" };
  const out = { app: "FamilySouq", at: new Date().toISOString(), project: _sbCfg().u, counts: cnt.tables, tables: {} }; let rows = 0;
  Object.keys(cnt.tables).forEach(function (t) { const all = []; for (let off = 0; off < 200000; off += 1000) { const page = _sbRest(encodeURIComponent(t) + "?select=*&limit=1000&offset=" + off); all.push.apply(all, page); if (page.length < 1000) break; } out.tables[t] = all; rows += all.length; });
  const name = "FamilySouq-قاعدة-البيانات-" + Utilities.formatDate(new Date(), "Asia/Muscat", "yyyy-MM-dd-HHmm") + ".json"; const s = JSON.stringify(out);
  const file = _sbFolder("SB_BKF", "FamilySouq — نسخ قاعدة البيانات (Supabase)").createFile(name, s, MimeType.PLAIN_TEXT); const P = _props();
  const gl = function (k) { try { return JSON.parse(P.getProperty(k) || "[]"); } catch (e) { return []; } };
  const L = gl("SB_BKL"), W = gl("SB_BKW"), M = gl("SB_BKM"); const id = file.getId(); L.push(id);
  const wk = Utilities.formatDate(new Date(), "Asia/Muscat", "YYYY-ww"), mo = Utilities.formatDate(new Date(), "Asia/Muscat", "yyyy-MM");
  if (P.getProperty("SB_BKWK") !== wk) { W.push(id); P.setProperty("SB_BKWK", wk); while (W.length > 8) W.shift(); }
  if (P.getProperty("SB_BKMO") !== mo) { M.push(id); P.setProperty("SB_BKMO", mo); while (M.length > 12) M.shift(); }
  while (L.length > 14) { const old = L.shift(); if (W.indexOf(old) < 0 && M.indexOf(old) < 0) { try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {} } }
  P.setProperty("SB_BKL", JSON.stringify(L)); P.setProperty("SB_BKW", JSON.stringify(W)); P.setProperty("SB_BKM", JSON.stringify(M));
  const st = { at: Date.now(), name: name, id: file.getId(), bytes: s.length, rows: rows, tables: Object.keys(cnt.tables).length, ms: Date.now() - t0, weekly: W.length, monthly: M.length }; P.setProperty("SB_BKLAST", JSON.stringify(st)); return { ok: true, last: st }; }
function _sbRestoreTest() { const P = _props(); let L = []; try { L = JSON.parse(P.getProperty("SB_BKL") || "[]"); } catch (e) {} if (!L.length) return { ok: false, error: "nobackup" };
  let bk = null; try { bk = JSON.parse(DriveApp.getFileById(L[L.length - 1]).getBlob().getDataAsString()); } catch (e) { return { ok: false, error: "read" }; }
  const res = { at: Date.now(), backup: bk.at, tables: 0, rows: 0, failed: [] };
  Object.keys(bk.tables || {}).forEach(function (t) { const R = bk.tables[t] || []; if (R.length !== +(bk.counts || {})[t]) res.failed.push(t + " (عدد)");
    for (let i = 0; i < R.length || i === 0; i += 500) { const r = _sbCall("bridge_restore_test", { table: t, rows: R.slice(i, i + 500) }); if (!r || !r.ok) { res.failed.push(t); break; } res.rows += r.rows || 0; if (R.length <= i + 500) break; }
    res.tables++; });
  res.ok = !res.failed.length; P.setProperty("SB_RTLAST", JSON.stringify(res)); return res; }
function _sbBackupFiles(maxMs) { if (!_sbCfg()) return { ok: false, error: "off" }; const t0 = Date.now(); const P = _props();
  const sh = _shN("نسخ ملفات Supabase", ["الحاوية", "المسار", "الحجم", "الوقت"]); const done = {}; const n = sh.getLastRow(); if (n > 1) sh.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) { done[r[0] + "|" + r[1]] = 1; });
  const list = _sbRest("media_files?select=bucket,path,size_bytes&order=created_at.asc&limit=20000"); let saved = 0, left = 0; const root = _sbFolder("SB_FBF", "FamilySouq — ملفات Supabase (نسخة تراكمية)"); const sub = {};
  list.forEach(function (m) { if (done[m.bucket + "|" + m.path]) return; if (Date.now() - t0 > (maxMs || 240000)) { left++; return; }
    try { const r = _sbStorage("get", "object/" + m.bucket + "/" + m.path); if (!r || r.getResponseCode() >= 300) { left++; return; }
      if (!sub[m.bucket]) sub[m.bucket] = _sbFolder("SB_FBF_" + m.bucket, "FamilySouq — " + m.bucket); sub[m.bucket].createFile(r.getBlob().setName(String(m.path).replace(/\//g, "__")));
      sh.appendRow([m.bucket, m.path, m.size_bytes, new Date()]); saved++; } catch (e) { left++; } });
  const st = { at: Date.now(), saved: saved, left: left, total: list.length }; P.setProperty("SB_FBLAST", JSON.stringify(st)); return { ok: true, last: st }; }
/* (v27) سجل كل عملية نسخ + تنبيه بالبريد عند الفشل */
function _sbBkLog(kind, r) { const okk = !!(r && r.ok && !(r.last && r.last.left)); const P = _props();
  try { _shN("سجل النسخ الاحتياطية", ["الوقت", "النوع", "الحالة", "التفاصيل"]).appendRow([new Date(), kind, okk ? "✓ نجح" : "✗ فشل", JSON.stringify(r || {}).slice(0, 480)]); } catch (e) {}
  if (okk) { P.deleteProperty("SB_BKERR_" + kind); try { const e0 = JSON.parse(P.getProperty("SB_BKERR") || "null"); if (e0 && e0.kind === kind) P.deleteProperty("SB_BKERR"); } catch (e) {} return r; }
  const n = (+P.getProperty("SB_BKERR_" + kind) || 0) + 1; P.setProperty("SB_BKERR_" + kind, String(n)); P.setProperty("SB_BKERR", JSON.stringify({ at: Date.now(), kind: kind, n: n, d: JSON.stringify(r || {}).slice(0, 200) }));
  const T = { db: "نسخة قاعدة البيانات", files: "نسخة الملفات", test: "اختبار الاستعادة" };
  if (kind !== "files" || n >= 2) _mailOwner("", "⚠️ فشل " + (T[kind] || kind) + " — FamilySouq", ["فشلت العملية: " + (T[kind] || kind), "عدد المرات المتتالية: " + n, "التفاصيل: " + JSON.stringify(r || {}).slice(0, 300), "", "افتح «إدارة أعمالي» ← المنصة ← النسخ الاحتياطي، واضغط «نسخ الآن».", "السجل الكامل في ورقة «سجل النسخ الاحتياطية»."]);
  return r; }
function _sbSafe(kind, fn) { try { return _sbBkLog(kind, fn()); } catch (e) { return _sbBkLog(kind, { ok: false, error: String(e).slice(0, 200) }); } }
function sbBackupNow() { return _sbSafe("db", _sbBackupDb); }
function sbFilesBackupNow() { return _sbSafe("files", function () { return _sbBackupFiles(300000); }); }
function sbRestoreTestNow() { return _sbSafe("test", function () { const r = _sbRestoreTest(); const f = _sbRestoreFilesTest(); r.files = f; r.ok = !!(r.ok && f.ok); _props().setProperty("SB_RTLAST", JSON.stringify(r)); return r; }); }
/* اختبار استعادة الملفات فعليًا: ملف من كل حاوية ← من نسخة Drive ← يُرفع إلى مسار اختبار ← يُنزَّل ويُقارَن ← يُحذف */
function _sbRestoreFilesTest() { const res = { at: Date.now(), checked: 0, ok: true, failed: [] };
  const sh = _shN("نسخ ملفات Supabase", ["الحاوية", "المسار", "الحجم", "الوقت"]); const n = sh.getLastRow(); if (n < 2) { res.note = "nofiles"; return res; }
  const rows = sh.getRange(2, 1, n - 1, 3).getValues(); const pick = {}; rows.forEach(function (r) { pick[r[0]] = r; });
  Object.keys(pick).forEach(function (bk) { const r = pick[bk]; const nm = String(r[1]).replace(/\//g, "__");
    try { const it = _sbFolder("SB_FBF_" + bk, "FamilySouq — " + bk).getFilesByName(nm); if (!it.hasNext()) { res.failed.push(bk + ": غير موجود في Drive"); return; }
      const blob = it.next().getBlob(); const bytes = blob.getBytes(); if (+r[2] && bytes.length !== +r[2]) { res.failed.push(bk + ": الحجم مختلف"); return; }
      const tp = "_rt/" + Utilities.getUuid().replace(/-/g, "").slice(0, 16) + "-" + nm.slice(-40);
      const up = _sbStorage("post", "object/" + bk + "/" + tp, { contentType: blob.getContentType() || "application/octet-stream", payload: bytes, headers: { "x-upsert": "true" } });
      if (!up || up.getResponseCode() >= 300) { res.failed.push(bk + ": تعذر الرفع " + (up ? up.getResponseCode() : 0)); return; }
      const dn = _sbStorage("get", "object/" + bk + "/" + tp); const same = dn && dn.getResponseCode() < 300 &&
        Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, dn.getBlob().getBytes())) === Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes));
      _sbStorage("delete", "object/" + bk, { contentType: "application/json", payload: JSON.stringify({ prefixes: [tp] }) });
      if (!same) res.failed.push(bk + ": المحتوى المستعاد غير مطابق"); else res.checked++;
    } catch (e) { res.failed.push(bk + ": " + String(e).slice(0, 80)); } });
  res.ok = !res.failed.length; return res; }
function _sbBak(b) { if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); const P = _props(); let r = null;
  try { if (b.what === "db") r = _sbSafe("db", _sbBackupDb); else if (b.what === "files") r = _sbSafe("files", function () { return _sbBackupFiles(200000); }); else if (b.what === "test") r = sbRestoreTestNow(); else if (b.what === "audit") r = _sbCall("bridge_audit_report", {}); } catch (e) { r = { ok: false, error: String(e).slice(0, 160) }; }
  const g = function (k) { try { return JSON.parse(P.getProperty(k) || "null"); } catch (e) { return null; } };
  let trig = false; try { trig = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === "sbBackupNow"; }); } catch (e) {}
  return _json({ ok: true, result: r, db: g("SB_BKLAST"), files: g("SB_FBLAST"), test: g("SB_RTLAST"), kept: (g("SB_BKL") || []).length, weekly: (g("SB_BKW") || []).length, monthly: (g("SB_BKM") || []).length, err: g("SB_BKERR"), auto: trig }); }
/* ===== (v28) partner login accounts and staff permissions (FamilySouq Supabase Auth)
   • the old private link + PIN keep working exactly as before;
   • a partner who opened the page with the old link asks for a 15-minute code («mlink») and enters it after signing in → the
     store becomes that account's (checked by the database, once, never duplicated);
   • a signed-in owner or staff member exchanges the sign-in for a portal session («mjwt»): the session (ss…) is used wherever
     the private link was used, but the private link itself never reaches a staff member's device;
   • every request made with a session is checked against that person's permissions here, before the old code runs;
   • the page data is trimmed to what the person may see (money, orders, customers, PIN sign-in details). ===== */
const SS_TTL = 21600; // 6 hours — the page renews it from the sign-in by itself
function _ssNew(s) { const id = "ss" + Utilities.getUuid().replace(/-/g, "").slice(0, 30); CacheService.getScriptCache().put("SS_" + id, JSON.stringify(s), SS_TTL); return id; }
function _ssGet(id) { if (!/^ss[0-9a-f]{30}$/.test(String(id || ""))) return null; try { return JSON.parse(CacheService.getScriptCache().get("SS_" + id) || "null"); } catch (e) { return null; } }
function _ssIs(v) { return /^ss[0-9a-f]{30}$/.test(String(v || "")); }
function _ssCan(s, k) { return !!s && (s.r === "owner" || (s.p || []).indexOf(k) >= 0); }
/* which permission each partner action needs when it comes with a session (anything not listed is refused) */
function _ssNeed(a, b, s, m) {
  if (a === "mme" || a === "mmget" || a === "qv" || a === "msout") return "";
  if (a === "qm" || a === "qrep" || a === "qmset" || a === "qseen") return "qa.reply";
  if (a === "mdeliv") return "delivery.manage";
  if (a === "mmode" || a === "mcset") return "store.settings";
  if (a === "pushsub") return _ssCan(s, "orders.view") ? "orders.view" : "qa.reply";
  if (a === "mpwset" || a === "mlink") return "owner";
  if (a === "spm") return "orders.view";
  if (a === "spmdec") return "orders.confirm";
  if (a === "spmcons") return "owner";
  if (a === "msub") {
    const p = b.prod || {}; const k = p.kind || "prod";
    if (k === "prod") return "products.add";
    if (k === "profile" || k === "doc") return "store.settings";
    if (k === "conf") return "orders.confirm";
    if (k === "feat") return "offers.manage";
    if (k === "accept" || k === "plan" || k === "payout") return "owner";
    if (k === "edit") { // the old portal sends the whole product: compare with what the store has now
      const it = ((m && m.items) || []).filter(function (x) { return String(x.id) === String(p.pid); })[0] || {};
      if (p.del || (p.info && p.info.del)) return "products.delete";
      const need = []; const pr = m.model === "price" ? it.y : it.p;
      if (pr !== undefined && +p.price !== +pr) need.push("prices.edit");
      if ((p.info && p.info.restock) || (p.qty !== undefined && it.k !== undefined && Math.floor(+p.qty || 0) !== Math.floor(+it.k || 0))) need.push("inventory.edit");
      const other = (it.n !== undefined && _clean(p.name, 100) !== _clean(it.n, 100)) || (p.imgs && p.imgs.length) || p.vid;
      if (other || !need.length) need.push("products.edit");
      return need;
    }
    return "owner";
  }
  return "owner";
}
/* turns a session into the store's private link for the old code; returns a reply only when the request must stop */
function _ssIn(p, a, mode) {
  if (mode !== "g" && a === "cmp" && p.c && _ssIs(p.c.token)) { // a message to the administration from the portal (owner or staff)
    const sc = _ssGet(p.c.token); const mc = sc && _mget(sc.t); if (!mc || mc.mid !== sc.mid) return _json({ ok: false, error: "session" });
    p.c.token = sc.t; p.__ss = sc; return null; }
  const f = mode === "g" ? "m" : "token"; const v = p[f]; if (!_ssIs(v)) return null;
  const s = _ssGet(v); if (!s) return _json({ ok: false, error: "session" });
  if (Date.now() - (s.c || 0) > 600000) { // every 10 minutes: is this person still allowed, with the same permissions?
    const a2 = _sbCall("bridge_account_session", { uid: s.u });
    if (a2 && a2.ok === false && (a2.error === "no_store" || a2.error === "uid")) { /* the database said no; a network fault keeps the session */ CacheService.getScriptCache().remove("SS_" + v); return _json({ ok: false, error: "session" }); }
    if (a2 && a2.ok) { if (a2.legacy !== s.mid) { CacheService.getScriptCache().remove("SS_" + v); return _json({ ok: false, error: "session" }); }
      s.r = a2.role === "owner" ? "owner" : "staff"; s.p = (a2.permissions || []).slice(0, 18); }
    s.c = Date.now(); CacheService.getScriptCache().put("SS_" + v, JSON.stringify(s), SS_TTL); }
  const m = _mget(s.t); if (!m || m.mid !== s.mid) return _json({ ok: false, error: "session" });
  let need = _ssNeed(a, p, s, m); if (!Array.isArray(need)) need = need ? [need] : [];
  for (let i = 0; i < need.length; i++) { const k = need[i]; if (k === "owner" ? s.r !== "owner" : !_ssCan(s, k)) return _json({ ok: false, error: "perm", need: k }); }
  p[f] = s.t; p.__ss = s; return null; }
/* what a staff member's page receives */
function _ssView(m, s) {
  m.who = { r: s.r, e: s.e, p: s.r === "owner" ? [] : (s.p || []) }; m.lg = ""; m.lge = "";
  if (s.r === "owner") return m;
  const c = function (k) { return _ssCan(s, k); };
  if (!c("revenue.view")) { m.pays = []; m.payreq = []; m.fee = null; m.st = {}; }
  if (!c("commissions.view")) { m.rate = 0; m.model = ""; m.plans = []; }
  if (!c("orders.view")) { m.dord = []; m.intakes = []; }
  if (!c("customers.view")) { m.cx = []; m.dord = (m.dord || []).map(function (o) { const x = {}; Object.keys(o).forEach(function (k) { if (!/^(ph|phone|cn|name|addr|loc|wa|email)$/.test(k)) x[k] = o[k]; }); return x; }); }
  if (!c("products.view") && !c("products.edit") && !c("prices.edit") && !c("inventory.edit")) m.items = [];
  m.terms = []; m.link = "";
  return m; }
/* (signed-in) who is this, for which store, with what permissions */
function _mjwt(b) {
  const c = _sbCfg(); if (!c) return _json({ ok: false, error: "off" });
  const jwt = String(b.jwt || ""); if (jwt.length < 40 || jwt.length > 4000) return _json({ ok: false, error: "jwt" });
  if (!_rate("g_mjwt", 600, 3600)) return _json({ ok: false, error: "rate" });
  let u = null; try { const r = UrlFetchApp.fetch(c.u + "/auth/v1/user", { method: "get", headers: { apikey: c.k, Authorization: "Bearer " + jwt }, muteHttpExceptions: true }); if (r.getResponseCode() === 200) u = JSON.parse(r.getContentText()); } catch (e) {}
  if (!u || !u.id) return _json({ ok: false, error: "jwt" });
  if (!_rate("mjw_" + u.id, 60, 3600)) return _json({ ok: false, error: "rate" });
  const a = _sbCall("bridge_account_session", { uid: u.id });
  if (!a || a.ok === false) return _json({ ok: false, error: (a && a.error) || "no_store" });
  const t = _props().getProperty("MI_" + _clean(a.legacy, 40)); const m = t && _mget(t);
  if (!m || m.mid !== a.legacy) return _json({ ok: false, error: "no_store" });
  if (m.active === false) return _json({ ok: false, error: "token" });
  const s = { t: t, mid: m.mid, r: a.role === "owner" ? "owner" : "staff", p: (a.permissions || []).slice(0, 18), e: _clean(u.email, 120), u: u.id, c: Date.now() };
  _malLog(t, s.r === "owner" ? "دخول بالحساب" : "دخول موظف: " + s.e);
  return _json({ ok: true, ss: _ssNew(s), r: s.r, p: s.r === "owner" ? [] : s.p, e: s.e }); }
function _msout(b) { if (_ssIs(b.ss)) CacheService.getScriptCache().remove("SS_" + b.ss); return _json({ ok: true }); }
/* (old link) the owner asks for a code to link the store to a login account */
function _mlink(b) {
  const t = _clean(b.token, 40); const m = _mget(t); if (!m || m.active === false || !m.mid) return _json({ ok: false, error: "token" });
  if (b.__ss && b.__ss.r !== "owner") return _json({ ok: false, error: "perm" });
  if (!_rate("mlk_" + t, 8, 3600)) return _json({ ok: false, error: "rate" });
  if (!_sbCfg()) return _json({ ok: false, error: "off" });
  const r = _sbCall("bridge_seller_link_code", { legacy: m.mid });
  if (!r || r.ok === false) return _json({ ok: false, error: (r && r.error) === "seller" ? "sync" : "net" });
  if (!r.linked) _malLog(t, "طلب رمز ربط الحساب");
  return _json({ ok: true, linked: !!r.linked, email: r.email || "", code: r.code || "", minutes: r.minutes || 0 }); }

/* (v28, 3.47) for the platform owner: which stores are linked to a login account, their staff and waiting invitations */
function _maccs(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  if (!_sbCfg()) return _json({ ok: true, l: {}, off: true });
  const r = _sbCall("bridge_accounts_summary", {}); if (!r || r.ok === false) return _json({ ok: false, error: "db" });
  const P = _props(); const out = {}; Object.keys(r.l || {}).forEach(function (mid) { if (P.getProperty("MI_" + _clean(mid, 40))) out[mid] = r.l[mid]; });
  return _json({ ok: true, l: out }); }

/* (v30, 3.51) for the platform owner: the AI agents as the database has them (read only) */
function _aiag(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  if (!_sbCfg()) return _json({ ok: true, l: null, off: true });
  const r = _sbCall("bridge_ai_agents", {}); if (!r || r.ok === false) return _json({ ok: false, error: "db" });
  return _json({ ok: true, l: r.l || [] }); }

/* (v31, 3.54) «الدفع عند الراتب» — phase 1: settings, scopes, manual verification. Owner key only; the database checks
   every value itself (and refuses «live» without the legal-review reference). No customer-facing action yet. */
function _spOwner(p) { return p.key === OWNER_KEY && !!_sbCfg(); }
function _spget(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  if (!_sbCfg()) return _json({ ok: true, off: true });
  const a = _sbCall("bridge_sp_get", {}); if (!a || a.ok === false) return _json({ ok: false, error: "db" });
  const v = _sbCall("bridge_sp_verifs", {}); a.verifs = (v && v.verifs) || []; return _json(a); }
function _spset(b) { if (!_spOwner(b)) return _json({ ok: false, error: "auth" });
  const r = _sbCall("bridge_sp_set", { by: "owner", settings: b.settings || {} }); return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spscope(b) { if (!_spOwner(b)) return _json({ ok: false, error: "auth" });
  const r = _sbCall("bridge_sp_scope", { kind: _clean(b.kind, 12), ref: _clean(b.ref, 80), allow: !!b.allow, reason: _clean(b.reason, 200), id: _clean(b.id, 40), remove: !!b.remove, by: "owner" });
  return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spverify(b) { if (!_spOwner(b)) return _json({ ok: false, error: "auth" });
  const r = _sbCall("bridge_sp_verify", { phone: _clean(b.phone, 20), result: _clean(b.result, 10), note: _clean(b.note, 300), by: "owner" });
  return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spquote(b) { if (!_spOwner(b)) return _json({ ok: false, error: "auth" });
  const r = _sbCall("bridge_sp_quote", b.q || {}); return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }

/* (v32, 3.55) «الدفع عند الراتب» — phase 2: merchant approvals. The partner's private link or session identifies the store;
   the database returns only that store's own requests (its products and amounts — never the customer). Session staff need
   «orders.view» to see, «orders.confirm» to decide; only the store owner signs a written auto-approval. */
function _spmSeller(b) { const m = _mget(_clean(b.token, 40)); return m && m.mid ? m.mid : ""; }
function _spm(b) { const mid = _spmSeller(b); if (!mid) return _json({ ok: false, error: "token" });
  if (!_sbCfg()) return _json({ ok: true, off: true });
  const r = _sbCall("bridge_sp_merchant", { legacy: mid }); return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spmdec(b) { const mid = _spmSeller(b); if (!mid) return _json({ ok: false, error: "token" });
  const by = b.__ss ? (b.__ss.r === "owner" ? "owner" : "staff:" + _clean(b.__ss.e, 80)) : "link";
  const r = _sbCall("bridge_sp_decide", { legacy: mid, id: _clean(b.id, 40), decision: _clean(b.decision, 10), reason: _clean(b.reason, 300), by: by });
  return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spmcons(b) { const mid = _spmSeller(b); if (!mid) return _json({ ok: false, error: "token" });
  const c = b.c || {}; const r = _sbCall("bridge_sp_consent", { legacy: mid, action: _clean(b.act, 8), id: _clean(b.id, 40),
    cats: (c.cats || []).slice(0, 30).map(function (x) { return _clean(x, 60); }), max_order_baisa: +c.max_order_baisa || 0, max_deferred_baisa: +c.max_deferred_baisa || 0,
    min_deposit_pct: +c.min_deposit_pct || 0, from: _clean(c.from, 10), to: _clean(c.to, 10), except: _clean(c.except, 300), terms: _clean(c.terms, 1500) });
  return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spreq(p) { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
  if (!_sbCfg()) return _json({ ok: true, off: true });
  const s = _sbCall("bridge_sp_sweep", {}); const r = _sbCall("bridge_sp_requests", {}); if (!r || r.ok === false) return _json({ ok: false, error: "db" });
  r.sweep = s && s.ok ? s : null; return _json(r); }

/* (v33, 3.56) «الدفع عند الراتب» — phase 3: the customer. Only a signed-in customer (their own session) can ask for a quote,
   order with salary payment, see their own salary orders and agree. The amounts are computed by the database from stored
   prices; the page never decides them. Coupons, points and per-piece prices do not combine with salary payment. */
function _spcPh(b) { return b && b.s ? _acSess(b.s) : null; }
function _spcItems(items) { return items.map(function (i) { return { id: i.id, qty: i.qty }; }); }
function _spcq(b) { const ph = _spcPh(b); if (!ph) return _json({ ok: false, error: "session" });
  if (!_sbCfg()) return _json({ ok: true, eligible: false, why: ["service_off"] });
  const items = (b.items || []).slice(0, 200).map(function (i) { return { id: _clean(i.id, 60), qty: Math.max(0, +i.qty || 0) }; });
  const r = _sbCall("bridge_sp_quote", { items: items, phone: ph, delivery_fee_baisa: Math.max(0, Math.round(+b.fee * 1000) || 0), delivery_choice: _clean(b.choice, 12),
    deposit_baisa: b.dep === "" || b.dep == null ? "" : Math.max(0, Math.round(+b.dep) || 0) });
  return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spPre(o, pr, items, fee) {
  const no = function (e, why) { return { err: { ok: false, error: e, why: why || [] } }; };
  if (!_sbCfg()) return no("sal", ["service_off"]);
  const ph = pr.ph; if (!ph) return no("sal_login");
  if (_ph8(o.phone) !== _ph8(ph)) return no("sal_phone");
  if (pr.disc > 0 || pr.ptsDisc > 0) return no("sal_disc");
  if (items.some(function (i) { return i.mode === "piece"; })) return no("sal_piece");
  const dep = o.spdep === "" || o.spdep == null ? "" : Math.max(0, Math.round(+o.spdep) || 0);
  const choice = _clean(o.spd, 12), due = _clean(o.spdue, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(due)) return no("sal_due");
  const q = _sbCall("bridge_sp_quote", { items: _spcItems(items), phone: ph, delivery_fee_baisa: Math.round(fee * 1000), delivery_choice: choice, deposit_baisa: dep });
  if (!q || q.ok === false) return no("sal", ["db"]);
  if (!q.eligible) return no("sal", q.why || []);
  return { ph: ph, choice: q.delivery_choice, dep: dep, due: due };
}
function _spMake(ord, sp) {
  try { const b = _sbCall("bridge_order", ord); if (!b || b.ok === false) return { ok: false, error: "db" };
    const r = _sbCall("bridge_sp_create", { order_legacy: ord.id, phone: sp.ph, delivery_fee_baisa: Math.round(ord.fee * 1000), delivery_choice: sp.choice,
      deposit_baisa: sp.dep, due_on: sp.due, idem: ord.number });
    return r && r.ok !== undefined ? r : { ok: false, error: "db" }; } catch (e) { return { ok: false, error: "db" }; } }
function _spcl(b) { const ph = _spcPh(b); if (!ph) return _json({ ok: false, error: "session" });
  if (!_sbCfg()) return _json({ ok: true, orders: [] });
  const r = _sbCall("bridge_sp_customer", { phone: ph }); return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spcag(b) { const ph = _spcPh(b); if (!ph) return _json({ ok: false, error: "session" });
  if (!_sbCfg()) return _json({ ok: false, error: "off" });
  const c = b.consents || {}; const r = _sbCall("bridge_sp_agree", { phone: ph, id: _clean(b.id, 40), marketing: !!b.marketing, tech_ref: "web:" + _clean(b.ua, 80),
    consents: { read: c.read === true, amounts: c.amounts === true, date: c.date === true, delivery: c.delivery === true, contact: c.contact === true } });
  return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }
function _spccan(b) { const ph = _spcPh(b); if (!ph) return _json({ ok: false, error: "session" });
  if (!_sbCfg()) return _json({ ok: false, error: "off" });
  const r = _sbCall("bridge_sp_ccancel", { phone: ph, id: _clean(b.id, 40) }); return _json(r && r.ok !== undefined ? r : { ok: false, error: "db" }); }

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    { const mg = _mvGate(p.action); if (mg) return mg; }
    { const sg = _ssIn(p, p.action, "g"); if (sg) return sg; }
    if (p.action === "maccs") return _maccs(p);
    if (p.action === "aiag") return _aiag(p);
    if (p.action === "spget") return _spget(p);
    if (p.action === "spreq") return _spreq(p);
    if (p.action === "mvstat") return _mvStat(p);
    if (p.action === "mvexp") return _mvExp(p);
    if (p.action === "mecst") return _mecst(p);
    if (p.action === "catalog") return _json({ ok: true, catalog: _pubCat(_catalog(_clean(p.b, 40))) });
    if (p.key && p.key !== OWNER_KEY) _secBad("key", p.action || "");
    if (p.action === "seclog") return _seclog(p);
    if (p.action === "mreqs") return _mreqs(p);
    if (p.action === "malog") return _malog(p);
    if (p.action === "live") return _live(p);
    if (p.action === "usage") return _usage(p);
    if (p.action === "dstat") return _dstat(p);
    if (p.action === "coupon") return _coupon(p);
    if (p.action === "acme") return _acme(p);
    if (p.action === "acreqs") return _acreqs(p);
    if (p.action === "rvlist") return _rvlist(p);
    if (p.action === "dme") return _dme(p);
    if (p.action === "partners") { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); return _json({ ok: true, apps: _rows(_shN("طلبات الشراكة", ["التاريخ"]), 11, +p.since || 0, 600) }); }
    if (p.action === "msubs") return _msubs(p);
    if (p.action === "mme") { const m = _mget(p.m); if (!m) return _json({ ok: false, error: "token" }); const tk = _clean(p.m, 40); _malLog(tk, p.__ss ? (p.__ss.r === "owner" ? "فتح الصفحة بالحساب" : "فتح الصفحة — موظف: " + p.__ss.e) : "فتح الصفحة"); const pw = _mpwGet(tk); m.lg = pw ? pw.l : ""; m.lge = pw ? pw.e : ""; if (p.__ss) _ssView(m, p.__ss); return _json({ ok: true, m: m }); }
    if (p.action === "ime") return _ime(p.i);
    if (p.action === "cmpst") return _cmpst(p);
    if (p.action === "cmps") { if (p.key !== OWNER_KEY) return _json({ ok: false, error: "auth" }); return _json({ ok: true, list: _rows(_shN("الشكاوى", ["رقم الشكوى"]), 10, +p.since || 0, 800) }); }
    if (p.action === "paychk") return _json({ ok: true, s: _paychk(_clean(p.ord, 40)).s });
    if (p.action === "paystat") return _paystat(p);
    if (p.action === "iaccs") return _iaccs(p);
    if (p.action === "pstat") return _pstat(p);
    if (p.action === "qlist") return _qlist(p);
    if (p.action === "qmy") return _qmy(p);
    if (p.action === "qm") return _qm(p);
    if (p.action === "qadm") return _qadm(p);
    if (p.action === "media") return _media(p);
    if (p.action === "prates") return _prates(p);
    if (p.action === "mmget") return _mmget(p);
    if (p.action === "ovl") return _ovl(p);
    if (p.action === "cap") return _cap(p);
    if (p.action === "pushpub") return _pushpub(p);
    if (p.action === "pushmsg") return _pushmsg(p);
    if (p.action === "qv") return _qv(p);
    if (p.action === "ping") return _json({ ok: true, v: SRV_V, pay: !!_payCfg().sec, auth: p.key === OWNER_KEY, hasCatalog: !!(_catalog("").products) });
    if ((p.action === "orders" || p.action === "cmps") && p.key === OWNER_KEY) { try { _sbFlush(25); } catch (x) {} }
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
  } catch (err) { try { console.error(err); } catch (e) {} return _json({ ok: false, error: "server" }); }
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse((e && e.postData && e.postData.contents) || "{}"); } catch (x) { return _json({ ok: false, error: "json" }); }
  try {
    { const mg = _mvGate(b.action); if (mg) return mg; }
    { const sg = _ssIn(b, b.action, "p"); if (sg) return sg; }
    if (b.action === "mjwt") return _mjwt(b);
    if (b.action === "msout") return _msout(b);
    if (b.action === "mlink") return _mlink(b);
    if (b.action === "spset") return _spset(b);
    if (b.action === "spscope") return _spscope(b);
    if (b.action === "spverify") return _spverify(b);
    if (b.action === "spquote") return _spquote(b);
    if (b.action === "spm") return _spm(b);
    if (b.action === "spmdec") return _spmdec(b);
    if (b.action === "spmcons") return _spmcons(b);
    if (b.action === "spcq") return _spcq(b);
    if (b.action === "spcl") return _spcl(b);
    if (b.action === "spcag") return _spcag(b);
    if (b.action === "spccan") return _spccan(b);
    if (b.action === "mvimp") return _mvImp(b);
    if (b.action === "mecset") return _mecset(b);
    if (b.action === "mecoff") return _mecoff(b);
    if (b.action === "mvset") return _mvSet(b);
    if (b.action === "publish") {
      if (b.key !== OWNER_KEY) return _json({ ok: false, error: "auth" });
      try { if (_sbCfg()) b.catalog = _sbImgs(b.catalog); } catch (x) {}
      const s = JSON.stringify(b.catalog || {});
      if (s.length > 8000000) return _json({ ok: false, error: "size" });
      const biz = _clean((b.catalog || {}).biz, 40); const main = _catalog("");
      if (biz) _catFile(biz).setContent(s);
      if (!biz || !main.products || main.biz === biz) _catFile("").setContent(s);
      _catDrop(biz); _catDrop(""); try { if (_sbCfg()) { const pd = _sbCall("bridge_publish_doc", { biz: biz, main: (!biz || !main.products || main.biz === biz), doc: b.catalog || {} }); if (!pd || pd.ok === false) _sbEnq("bridge_publish_doc", { biz: biz, main: (!biz || !main.products || main.biz === biz), doc: b.catalog || {} }, "doc:" + biz); } } catch (x) {} try { _sbQ("bridge_sync_catalog", _sbCat(b.catalog || {}), "cat:" + biz); } catch (x) {} try { _sbRegFlush(); } catch (x) {}
      try { CacheService.getScriptCache().removeAll(["OVL_" + biz, "OVL_"]); } catch (x) {}
      return _json({ ok: true, at: Date.now(), v: SRV_V });
    }
    if (b.key && b.key !== OWNER_KEY) _secBad("key", b.action || "");
    if (b.action === "seccfg") return _seccfg(b);
    if (b.action === "mpwset") return _mpwset(b);
    if (b.action === "mlogin") return _mlogin(b);
    if (b.action === "mforgot") return _mforgot(b);
    if (b.action === "mcode") return _mcode(b);
    if (b.action === "mreset") return _mreset(b);
    if (b.action === "mrekey") return _mrekey(b);
    if (b.action === "pushc") return _pushc(b);
    if (b.action === "favsync") return _favsync(b);
    if (b.action === "pushfav") return _pushfav(b);
    if (b.action === "hb") return _hb(b);
    if (b.action === "gc") return _gcApi(b);
    if (b.action === "mdeliv") return _mdeliv(b);
    if (b.action === "acreg") return _acreg(b);
    if (b.action === "aclogin") return _aclogin(b);
    if (b.action === "acsave") return _acsave(b);
    if (b.action === "acout") return _acout(b);
    if (b.action === "acforgot") return _acforgot2(b);
    if (b.action === "accode") return _accode(b);
    if (b.action === "acreset") return _acreset(b);
    if (b.action === "rvadd") return _rvadd(b);
    if (b.action === "rvmod") return _rvmod(b);
    if (b.action === "dreg") return _dreg(b);
    if (b.action === "ddeliv") return _ddeliv(b);
    if (b.action === "apply") return _apply(b.app || {});
    if (b.action === "msub") return _msub(b);
    if (b.action === "mreg") return _mreg(b);
    if (b.action === "ireg") return _ireg(b);
    if (b.action === "cmp") return _cmp(b);
    if (b.action === "sbrep") return _sbRep(b);
    if (b.action === "sbcf") return _sbCf(b);
    if (b.action === "sbmm") return _sbMm(b);
    if (b.action === "sbbak") return _sbBak(b);
    if (b.action === "cmpupd") return _cmpupd(b);
    if (b.action === "sbset") return _sbSet(b);
    if (b.action === "sbstat") return _sbStat(b);
    if (b.action === "sbmig") return _sbMigrate(b);
    if (b.action === "paycfg") return _paycfg(b);
    if (b.action === "paystart") return _paystart(b);
    if (b.action === "iacc") return _iacc(b);
    if (b.action === "pqset") return _pqset(b);
    if (b.action === "qadd") return _qadd(b);
    if (b.action === "pushsub") return _pushsub(b);
    if (b.action === "qseen") return _qseen(b);
    if (b.action === "qrep") return _qrep(b);
    if (b.action === "qmset") return _qmset(b);
    if (b.action === "qflag") return _qflag(b);
    if (b.action === "qmod") return _qmod(b);
    if (b.action === "mdput") return _mdput(b);
    if (b.action === "vote") return _vote(b);
    if (b.action === "mmode") return _mmode(b);
    if (b.action === "mcset") return _mcset(b);
    if (b.action === "prate") return _prate(b);
    if (b.action === "mddel") return _mddel(b);
    if (b.action === "order") return _order(b.order || {});
    return _json({ ok: false, error: "action" });
  } catch (err) { try { console.error(err); } catch (e) {} return _json({ ok: false, error: "server" }); }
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
      const p = byId[it.id]; const q = (p && /كغ|كيلو|kg/i.test(String(p.unit || ""))) ? Math.round((+it.qty || 0) * 2) / 2 : Math.floor(+it.qty || 0);
      if (!(q > 0) || q > 100000) return;
      if (!p || p.out) { skipped.push(_clean(p ? p.name : it.id, 80)); return; }
      const piece = it.mode === "piece" && +p.piecePrice > 0;
      const vv = _clean(it.v, 60);
      items.push({ v: vv, id: p.id, name: p.name + (vv ? " — " + vv : ""), unit: piece ? (p.pieceUnit || "حبة") : (p.unit || ""), mode: piece ? "piece" : "pack", qty: q, price: piece ? +p.piecePrice : +p.price, f: piece ? (1 / (+p.packQty || 1)) : 1 });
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
    const _pr = _pre(o, cat, items, sub, byId);
    const pays = cat.pay && cat.pay.length ? cat.pay : ["cash"];
    const _sp = o.pay === "salary" ? _spPre(o, _pr, items, fee) : null; if (_sp && _sp.err) return _json(_sp.err);
    const pay = _sp ? "salary" : (pays.indexOf(o.pay) >= 0 ? o.pay : pays[0]);
    const now = new Date(); const day = Utilities.formatDate(now, cat.tz || "Asia/Muscat", "yyMMdd");
    const pr = _props(); const cnt = (+pr.getProperty("C_" + day) || 0) + 1; pr.setProperty("C_" + day, String(cnt));
    const ord = { id: Utilities.getUuid(), number: "ORD-" + day + "-" + ("00" + cnt).slice(-3), ts: now.getTime(), biz: cat.biz || "",
      shop: _clean(o.shop, 80), name: name, phone: phone, area: area, address: _clean(o.address, 200), notes: _clean(o.notes, 500), pay: pay,
      items: items, skipped: skipped, subtotal: sub, fee: _r3(fee), disc: _r3(_pr.disc + _pr.ptsDisc), coupon: _pr.code, ptsUsed: _pr.pts, acct: _pr.ph ? 1 : 0, total: _r3(Math.max(0, sub - _pr.disc - _pr.ptsDisc) + fee), lang: o.lang === "en" ? "en" : "ar", feePay: o.feePay === "cod" ? "cod" : o.feePay === "now" ? "now" : "" };
    _ordDirect(o, ord, cat, byId);
    if (!ord.dcode) { ord.dcode = String(Math.floor(1000 + Math.random() * 9000)); pr.setProperty("DC_" + ord.number, ord.dcode + "||" + ord.ts); }
    _post(ord, _pr, cat);
    _sheet().appendRow([ord.number, now, ord.shop, ord.name, "'" + ord.phone, ord.area, ord.address, ord.pay, ord.subtotal, ord.fee, ord.total,
      items.map(function (i) { return i.name + " × " + i.qty + " " + i.unit; }).join("\n"), ord.notes, ord.id, JSON.stringify(ord)]);
    try { _sbQ("bridge_order", ord, ord.number); } catch (x) {}
    if (_sp) ord.sp = _spMake(ord, _sp);
    const res = JSON.stringify({ ok: true, sp: ord.sp || null, disc: ord.disc || 0, coupon: ord.coupon || "", ptsEarned: ord.ptsEarned || 0, ful: ord.ful || "", dcode: ord.dcode || "", number: ord.number, subtotal: sub, fee: ord.fee, total: ord.total, items: items, skipped: skipped, ts: ord.ts });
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
    if (o.fee) L.push("التوصيل: " + o.fee.toFixed(3) + (o.feePay === "cod" ? " — يدفعها الزبون عند الاستلام" : o.feePay === "now" ? " — مدفوعة مع الطلب" : "")); L.push("الإجمالي: " + o.total.toFixed(3) + " ر.ع", "الدفع: " + o.pay);
    if (o.notes) L.push("ملاحظات: " + o.notes); if (o.skipped.length) L.push("أصناف لم تُضف لنفاد المخزون: " + o.skipped.join("، "));
    L.push("", "افتح «إدارة أعمالي» ← المبيعات ← طلبات الكتالوج لتأكيده."); try { const lk = _appLink(o.biz, o.biz === "souq" ? "s-pord" : "s-web", o.number); if (lk) L.push("👉 افتح الطلب مباشرة: " + lk); } catch (e) {}
    MailApp.sendEmail(to, "🛒 طلب جديد " + o.number + " — " + (o.shop || o.name) + " — " + o.total.toFixed(3) + " ر.ع", L.join("\n"));
  } catch (e) {}
}
