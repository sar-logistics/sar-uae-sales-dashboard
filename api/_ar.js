// ─────────────────────────────────────────────────────────────────
// api/_ar.js — Accounts Receivable (customer outstanding) for the
// SAR UAE (Dubai) sales dashboard.
//
// Not a route (leading underscore): required by api/mongo-batch.js.
//
// Source: the "Accounts Receivable" tab of the SAR_UAE AR sheet (the Logisys AR export), pushed by
// apps-script/arSync.gs with the same rules as the Finance Pendency syncs used for the other countries:
//   • one document per line with an Organization and a non-zero Outstanding (AED), every column under
//     its sheet header; customer = Organization; blank Sales Person / LOB filled from the customer's
//     usual one; invoices carry arStart / arStartKind (the date ageing counts from)
//       line with a Transaction No.    → an invoice
//       line without a Transaction No. → On Account (unapplied receipt / credit note)
//     The "On Account Total" subtotal rows (no Organization) are left out — they would double On Account.
//   • _dso: true documents — DSO totals per customer / sales person / LOB / location
//     (dsoDays = Σ days, dsoCount = invoices, paid invoices included)
//
// A push arrives in chunks. Every chunk carries the same batchId; the dashboard keeps reading the
// previous batch until the last chunk lands, then switches over and the old batch is deleted.
//
// Overdue Days per invoice = as-on date − (arStart + Credit Days). The UAE sheet has no GL Group
// column, so arStart is the Trans. Date (no arrival-based ageing).
// ─────────────────────────────────────────────────────────────────

const AR_COLLECTION = "ar_outstanding";
const AR_META_ID = "ar_meta";
const AR_BUCKETS_ID = "ar_buckets"; // _meta doc: overdue bucket limits set by an admin

// GL groups (lower case) whose SEA lines age from arrival (ATA, else ETA) — only used for older
// pushes without arStart. The UAE sheet has no GL Group column today.
const SEA_ARRIVAL_GL = ["overseas receivable", "ovr receivable"];
// GL groups (lower case) whose AIR lines age from departure (ATD, else ETD).
// The Logic tab ties this to organisations marked Overseas Agent / Sub Agent in the
// "GL Type Org Mapping" tab; the sync applies that and sends arStart. Fallback only.
const AIR_DEPARTURE_GL = [];

function normalizeName(name) {
  return String(name || "").split("|")[0].toLowerCase().replace(/\s+/g, " ").trim();
}

// Amounts arrive as sheet strings: "11,243.40 ", "(1,200.00)" (accounting
// negative), " " or "" → number. Mirrors the client's _arNum().
function arNum(v) {
  if (v == null) return 0;
  if (typeof v === "number") return isFinite(v) ? v : 0;
  const s = String(v).trim();
  if (!s) return 0;
  const neg = s.charAt(0) === "(" || s.indexOf("-") !== -1;
  const n = parseFloat(s.replace(/[^0-9.]/g, ""));
  if (!isFinite(n)) return 0;
  return neg ? -n : n;
}
function arStr(v) {
  return String(v == null ? "" : v).trim();
}

// UAE LOB key: a line item can repeat its LOB across several lines
// ("Sea Import\nSea Import"); collapse to one value, upper-cased, so the
// filter and LOB summary show one "SEA IMPORT" instead of duplicates.
// A cell with both a SEA and an AIR LOB counts as AIR (same rule as the other countries).
function arLobKey(lob /*, location */) {
  const parts = String(lob || "").split(/\s*\n\s*/).map((s) => s.trim()).filter(Boolean);
  const air = parts.find((s) => /^AIR/i.test(s));
  if (air && parts.some((s) => /^SEA/i.test(s))) return air.toUpperCase();
  return (parts[0] || "").toUpperCase();
}

// UAE sales-person alias: pass-through (no rename table yet). Named export
// kept for parity with the India module.
function arAlias(salesPerson) {
  return salesPerson;
}

// Dates arrive as "08-08-2026" (day-month-year, ETA/ATA), "04-Dec-2026" (asOn,
// Trans. Date) or "2026-09-28" → a day number (UTC days) for arithmetic; null if unreadable.
const MON = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
function arDay(sv) {
  const t = arStr(sv);
  let m = /^(\d{1,2})[-/ ]([A-Za-z]{3})[A-Za-z]*[-/ ,]+(\d{4})$/.exec(t);
  if (m) {
    const mo = MON.indexOf(m[2].toLowerCase());
    return mo < 0 ? null : Date.UTC(+m[3], mo, +m[1]) / 86400000;
  }
  m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(t);
  if (m && +m[2] >= 1 && +m[2] <= 12 && +m[1] >= 1 && +m[1] <= 31) return Date.UTC(+m[3], +m[2] - 1, +m[1]) / 86400000;
  m = /^(\d{4})-(\d{2})-(\d{2})/.exec(t);
  return m ? Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 : null;
}

// Start date (day number) for ageing / DSO of one sheet row, per the Logic tab.
// Returns { start, kind } — kind is "ATA" | "ETA" | "ATD" | "ETD" | "Trans. Date" | null.
function arStart(r) {
  const lob = arLobKey(r["LOB"]);
  const gl = arStr(r["GL Group Name"]).toLowerCase();
  if (/^SEA/.test(lob) && SEA_ARRIVAL_GL.indexOf(gl) > -1) {
    const ata = arDay(r["ATA"]); if (ata !== null) return { start: ata, kind: "ATA" };
    const eta = arDay(r["ETA"]); if (eta !== null) return { start: eta, kind: "ETA" };
  } else if (/^AIR/.test(lob) && AIR_DEPARTURE_GL.indexOf(gl) > -1) {
    const atd = arDay(r["ATD"]); if (atd !== null) return { start: atd, kind: "ATD" };
    const etd = arDay(r["ETD"]); if (etd !== null) return { start: etd, kind: "ETD" };
  }
  const td = arDay(r["Trans. Date"]);
  return { start: td, kind: td === null ? null : "Trans. Date" };
}

// POST action=arPush { batchId, rows:[...], first, last, asOn, source }
async function arPush(db, body) {
  const batchId = String(body.batchId || "").trim();
  const rows = Array.isArray(body.rows) ? body.rows : [];
  if (!batchId) return { status: 400, json: { error: "batchId required" } };
  const col = db.collection(AR_COLLECTION);
  const metaCol = db.collection("_meta");

  if (body.first) {
    // Leftovers of an earlier push that never finished
    const meta = await metaCol.findOne({ _id: AR_META_ID });
    const keep = meta && meta.currentBatch;
    await col.deleteMany(keep ? { _batch: { $nin: [keep, batchId] } } : { _batch: { $ne: batchId } });
  }
  let inserted = 0;
  if (rows.length) {
    const now = new Date();
    const docs = rows.map((r) => ({ ...r, _batch: batchId, _insertedAt: now }));
    const res = await col.insertMany(docs, { ordered: false });
    inserted = res.insertedCount || 0;
  }
  if (body.last) {
    const count = await col.countDocuments({ _batch: batchId });
    await metaCol.updateOne(
      { _id: AR_META_ID },
      { $set: { currentBatch: batchId, asOn: body.asOn || null, source: body.source || null, count, pushedAt: new Date().toISOString() } },
      { upsert: true }
    );
    await col.deleteMany({ _batch: { $ne: batchId } });
    arCache = null;
    return { status: 200, json: { success: true, inserted, count, switched: true } };
  }
  return { status: 200, json: { success: true, inserted } };
}

// Turns pushed sheet rows into the page payload. Columnar, with repeated
// strings replaced by an index into a dictionary, so the whole open-item set
// stays well under the response size limit.
//
// row = [customer, salesPerson, lob, type, gl, txnNo, transDate,
//        billAmt, outstanding, overdueDays, due, notDue, ageingDays,
//        creditDays, onAccount(0/1), startKind, branch, refNo, houseNo, invoiceCurrency]
// dso = [customer, salesPerson, lob, gl, dsoDays, dsoCount]  (one per DSO group)
function buildArPayload(rows, meta) {
  const dicts = { customer: [], sp: [], lob: [], type: [], gl: [] };
  const idx = {};
  Object.keys(dicts).forEach((k) => { idx[k] = new Map(); });
  function code(kind, value) {
    const v = arStr(value);
    let i = idx[kind].get(v);
    if (i === undefined) { i = dicts[kind].length; dicts[kind].push(v); idx[kind].set(v, i); }
    return i;
  }
  const asOnDay = arDay(meta && meta.asOn);
  const custOf = (r) => arStr(r["Organization"]) || arStr(r["Customer Name"]);

  const out = [], dso = [];
  for (const r of rows) {
    if (r._paid === true) continue;
    if (r._dso === true) {
      const n = arNum(r.dsoCount);
      if (n > 0) dso.push([code("customer", custOf(r)), code("sp", arStr(r["Sales Person"]) || "Unassigned"),
        code("lob", arLobKey(r["LOB"]) || "—"), code("gl", arStr(r["GL Group Name"])), arNum(r.dsoDays), n]);
      continue;
    }
    const org = arStr(r["Organization"]);
    // No Organization = a subtotal ("On Account Total") or a stray receipt line; "Total" = group subtotal
    if (!org || org.toLowerCase() === "total") continue;
    const o = arNum(r["Outstanding (AED)"]);
    if (!o) continue;
    const txn = arStr(r["Transaction No"]);
    const oa = !txn ? 1 : 0;
    const creditDays = arStr(r["Credit Days"]) === "" ? null : arNum(r["Credit Days"]); // 0 distinct from blank

    let od = arNum(r["Overdue Days"]);
    let kind = null;
    if (!oa) {
      let start = arDay(r.arStart);
      kind = r.arStartKind || null;
      if (start === null) { const st = arStart(r); start = st.start; kind = st.kind; }   // older pushes
      if (start !== null && asOnDay !== null) od = asOnDay - start - arNum(creditDays);
    }
    out.push([
      code("customer", org),
      code("sp", arStr(r["Sales Person"]) || "Unassigned"),
      code("lob", arLobKey(r["LOB"]) || "—"),
      code("type", r["Type"]),
      code("gl", arStr(r["GL Group Name"])),
      txn,
      arStr(r["Trans. Date"]),
      arNum(r["Bill Amount (AED)"]),
      o,
      od,
      arNum(r["Outstanding Due (AED)"]),
      arNum(r["Outstanding Not Due (AED)"]),
      arNum(r["Ageing Days"]),
      creditDays,
      oa,
      kind,
      arStr(r["Branch"]),
      arStr(r["Reference No."]),
      arStr(r["House No."]),
      arStr(r["Invoice Currency"]),
    ]);
  }

  return {
    success: true,
    asOn: meta ? meta.asOn || null : null,
    pushedAt: meta ? meta.pushedAt || null : null,
    dicts,
    rows: out,
    dso,
  };
}

let arCache = null; // { key, data }

// GET action=ar
async function arGet(db, force, deployTs) {
  const meta = await db.collection("_meta").findOne({ _id: AR_META_ID });
  if (!meta || !meta.currentBatch) {
    return { success: true, asOn: null, pushedAt: null, dicts: null, rows: [], dso: [], buckets: await arBucketsGet(db), empty: true };
  }
  const key = meta.currentBatch + "|" + deployTs;
  if (!force && arCache && arCache.key === key) return arCache.data;
  const docs = await db
    .collection(AR_COLLECTION)
    .find({ _batch: meta.currentBatch, _paid: { $ne: true } }, { projection: { _id: 0, _batch: 0, _insertedAt: 0 } })
    .toArray();
  const data = buildArPayload(docs, meta);
  data.buckets = await arBucketsGet(db);   // overdue slabs an admin saved (null = page default)
  arCache = { key, data };
  return data;
}

// Overdue slabs for everyone: edges = the ticked slabs' days ([15, 30] → 0-15,
// 15-30, 30+), slabs = all 9 rows as the admin left them ({ on, d }).
// null = page default.
async function arBucketsGet(db) {
  const doc = await db.collection("_meta").findOne({ _id: AR_BUCKETS_ID });
  return doc && Array.isArray(doc.edges)
    ? { edges: doc.edges, slabs: doc.slabs || null, updatedBy: doc.updatedBy || null, updatedAt: doc.updatedAt || null }
    : null;
}

function validEdges(e) {
  if (!Array.isArray(e) || e.length < 1 || e.length > 9) return false;
  for (let i = 0; i < e.length; i++) {
    if (!Number.isInteger(e[i]) || e[i] < 1 || e[i] > 3650) return false;
    if (i && e[i] <= e[i - 1]) return false;
  }
  return true;
}

// POST action=arBuckets { edges:[15, 30], slabs:[{ on, d } ×9], by }
async function arBucketsSave(db, body) {
  const edges = body && body.edges;
  if (!validEdges(edges)) return { status: 400, json: { success: false, error: "1 to 9 increasing whole numbers of days (1-3650) required" } };
  let slabs = body && body.slabs;
  const okSlabs = Array.isArray(slabs) && slabs.length === 9 &&
    slabs.every((x) => x && typeof x.on === "boolean" && Number.isInteger(x.d) && x.d >= 0 && x.d <= 3650) &&
    slabs.filter((x) => x.on).map((x) => x.d).join() === edges.join();
  if (!okSlabs) slabs = null;
  const doc = { edges, slabs, updatedBy: String((body && body.by) || "").slice(0, 120) || null, updatedAt: new Date().toISOString() };
  await db.collection("_meta").updateOne({ _id: AR_BUCKETS_ID }, { $set: doc }, { upsert: true });
  arCache = null;   // the next action=ar carries the new slabs
  return { status: 200, json: { success: true, buckets: doc } };
}

// Detail-view columns: output key → stored field (the AR sheet header, as the
// sync stores every column verbatim).
const AR_DETAIL_FIELDS = [
  ["ref", "Reference No."],
  ["master", "Master No."],
  ["shipper", "Shipper Name"],
  ["consignee", "Consignee Name"],
  ["custName", "Customer Name"],
  ["consol", "Consol No"],
  ["collExec", "Collection Executive"],
  ["loadPort", "Load Port"],
  ["por", "Place Of Receipt"],
  ["dischargePort", "Discharge Port"],
  ["pod", "Place Of Delivery"],
  ["origin", "Origin Port"],
  ["dest", "Dest Port"],
  ["vessel", "Vessel/Carrier Details"],
  ["container", "Container No."],
  ["receiptDate", "Receipt Date"],
  ["etd", "ETD"],
  ["eta", "ETA"],
  ["atd", "ATD"],
  ["ata", "ATA"],
  ["refNo2", "Ref No."],
];

// action=arDetail → detail columns for some customers' lines.
// GET ?customer=… (one) or POST { customers:[…] } (up to 2000).
// Rows: [customer, txnNo, houseNo, outstanding, ...AR_DETAIL_FIELDS values]
async function arDetail(db, customers) {
  const names = [...new Set((Array.isArray(customers) ? customers : [customers]).map((c) => String(c || "").trim()).filter(Boolean))];
  if (!names.length) return { status: 400, json: { success: false, error: "customer required" } };
  if (names.length > 2000) return { status: 400, json: { success: false, error: "too many customers" } };
  const fields = AR_DETAIL_FIELDS.map((f) => f[0]);
  const meta = await db.collection("_meta").findOne({ _id: AR_META_ID });
  if (!meta || !meta.currentBatch) return { status: 200, json: { success: true, fields, rows: [] } };
  // Whole documents: several sheet headers end in "." ("House No.", "Reference No."), which a MongoDB
  // projection would read as a field path. The open-item set is small (a few hundred lines).
  const docs = await db.collection(AR_COLLECTION).find(
    { _batch: meta.currentBatch, _paid: { $ne: true }, _dso: { $ne: true }, Organization: { $in: names } }
  ).toArray();
  const s = (v) => String(v == null ? "" : v).trim();
  const rows = docs
    .map((d) => ({ cust: s(d.Organization) || s(d["Customer Name"]) || "On Account", d }))
    .filter((x) => names.indexOf(x.cust) > -1)
    .map((x) => [x.cust, s(x.d["Transaction No"]), s(x.d["House No."]), arNum(x.d["Outstanding (AED)"])]
      .concat(AR_DETAIL_FIELDS.map((f) => s(x.d[f[1]]))));
  return { status: 200, json: { success: true, fields, rows } };
}

module.exports = { arPush, arGet, arBucketsGet, arBucketsSave, arDetail, buildArPayload, arLobKey, arStart, arDay, normalizeName };
