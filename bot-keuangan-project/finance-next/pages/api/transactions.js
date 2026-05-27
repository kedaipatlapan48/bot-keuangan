import { kv } from "@vercel/kv";

function getKey(syncKey) {
  return `txs:${syncKey}`;
}

export default async function handler(req, res) {
  const { syncKey } = req.query;
  if (!syncKey || syncKey.length < 8) return res.status(400).json({ error: "syncKey tidak valid" });

  const key = getKey(syncKey);

  if (req.method === "GET") {
    const data = await kv.get(key);
    return res.status(200).json({ transactions: data || [] });
  }

  if (req.method === "POST") {
    // Simpan seluruh array transaksi
    const { transactions } = req.body;
    if (!Array.isArray(transactions)) return res.status(400).json({ error: "transactions harus array" });
    await kv.set(key, transactions);
    return res.status(200).json({ ok: true });
  }

  res.status(405).end();
}
