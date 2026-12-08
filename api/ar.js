// ─────────────────────────────────────────────────────────────────
// api/ar.js — Accounts Receivable extras for the AR page (same page as the
// India Ocean dashboard's): the drill-down's detail columns and the admin's
// overdue slabs. Page data (action=ar) and the Apps Script push (action=arPush)
// stay on api/mongo-batch.js.
//
//   POST /api/ar?action=arDetail  { customers:[…] }   (GET ?customer=… for one)
//   POST /api/ar?action=arBuckets { edges:[15, 30], slabs:[{ on, d } ×9], by }
// ─────────────────────────────────────────────────────────────────

const { MongoClient } = require("mongodb");
const { arDetail, arBucketsSave } = require("./_ar");

const MONGO_URI = process.env.MONGO_URI;
const DB_NAME = process.env.MONGO_DB || "sar-uae-sales";

let cachedClient = null;
async function getDB() {
  if (!cachedClient) {
    cachedClient = new MongoClient(MONGO_URI, { connectTimeoutMS: 15000, serverSelectionTimeoutMS: 15000 });
    await cachedClient.connect();
  }
  return cachedClient.db(DB_NAME);
}

module.exports = async function handler(req, res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type");
  if (req.method === "OPTIONS") return res.status(200).end();

  const action = (req.query && req.query.action) || (req.body && req.body.action);
  try {
    if (action === "arDetail") {
      const db = await getDB();
      const r = await arDetail(db, (req.body && req.body.customers) || (req.query && req.query.customer));
      return res.status(r.status).json(r.json);
    }
    if (action === "arBuckets") {
      if (req.method !== "POST") return res.status(405).json({ success: false, error: "Use POST for this action." });
      const db = await getDB();
      const r = await arBucketsSave(db, req.body || {});
      return res.status(r.status).json(r.json);
    }
    return res.status(400).json({ success: false, error: `Unknown action: "${action}"` });
  } catch (err) {
    console.error("❌ AR error:", err.message);
    return res.status(500).json({ success: false, error: "AR operation failed", detail: err.message });
  }
};
