import { useState, useRef, useEffect, useCallback } from "react";
import * as XLSX from "xlsx";
import Head from "next/head";

const TODAY = new Date().toISOString().split("T")[0];

const SYSTEM_PROMPT = `Kamu adalah asisten pencatatan keuangan cerdas. Kembalikan HANYA JSON tanpa markdown:
{
  "transactions": [
    {"id":"unique","tanggal":"YYYY-MM-DD","keterangan":"string","kategori":"string","jenis":"pemasukan"|"pengeluaran","jumlah":number}
  ],
  "pesan": "konfirmasi ramah"
}
Kategori: Gaji, Freelance, Investasi, Makanan, Transport, Listrik, Air, Internet, Belanja, Hiburan, Kesehatan, Pendidikan, Lainnya.
Tanggal hari ini: ${TODAY}. Format angka: "200rb"=200000, "1,5jt"=1500000, "5 juta"=5000000.
Jika tidak ada transaksi: {"transactions":[],"pesan":"..."}`;

const ICONS = {
  Gaji:"💼", Freelance:"💻", Investasi:"📈", Makanan:"🍜",
  Transport:"🚗", Listrik:"⚡", Air:"💧", Internet:"📡",
  Belanja:"🛒", Hiburan:"🎬", Kesehatan:"🏥", Pendidikan:"📚", Lainnya:"📌",
};

const genId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const fmt = (n) => new Intl.NumberFormat("id-ID", { style: "currency", currency: "IDR", maximumFractionDigits: 0 }).format(n);

function getSyncKey() {
  if (typeof window === "undefined") return null;
  let key = localStorage.getItem("finance:syncKey");
  if (!key) {
    key = crypto.randomUUID();
    localStorage.setItem("finance:syncKey", key);
  }
  return key;
}

const WELCOME = "Halo! Saya asisten keuangan kamu 👋\n\nData tersinkron otomatis — bisa diakses dari laptop & HP dengan Kunci Sinkron yang sama.\n\nCoba ceritakan transaksimu:\n• \"Gajian 8 juta\"\n• \"Beli makan siang 45rb\"\n• \"Bayar listrik 250.000\"";

export default function Home() {
  const [syncKey, setSyncKey] = useState("");
  const [transactions, setTransactions] = useState([]);
  const [messages, setMessages] = useState([{ role: "assistant", content: WELCOME }]);
  const [input, setInput] = useState("");
  const [loading, setLoading] = useState(false);
  const [syncing, setSyncing] = useState(false);
  const [syncStatus, setSyncStatus] = useState("idle"); // idle | syncing | ok | error
  const [tab, setTab] = useState("chat");
  const [confirmClear, setConfirmClear] = useState(false);
  const [showKeyModal, setShowKeyModal] = useState(false);
  const [keyInput, setKeyInput] = useState("");
  const chatEndRef = useRef(null);
  const inputRef = useRef(null);
  const saveTimer = useRef(null);

  // Init: load sync key and fetch data
  useEffect(() => {
    const key = getSyncKey();
    setSyncKey(key);
    fetchTransactions(key);
  }, []);

  useEffect(() => {
    chatEndRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages, loading]);

  const fetchTransactions = async (key) => {
    setSyncStatus("syncing");
    try {
      const res = await fetch(`/api/transactions?syncKey=${key}`);
      const data = await res.json();
      const txs = data.transactions || [];
      setTransactions(txs);
      if (txs.length > 0) {
        setMessages(prev => [...prev, {
          role: "assistant",
          content: `Selamat datang kembali! 🎉 Ada ${txs.length} transaksi tersinkron.`
        }]);
      }
      setSyncStatus("ok");
      setTimeout(() => setSyncStatus("idle"), 2000);
    } catch {
      setSyncStatus("error");
    }
  };

  const pushTransactions = useCallback((txs) => {
    const key = localStorage.getItem("finance:syncKey");
    if (!key) return;
    if (saveTimer.current) clearTimeout(saveTimer.current);
    setSyncStatus("syncing");
    saveTimer.current = setTimeout(async () => {
      try {
        await fetch(`/api/transactions?syncKey=${key}`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ transactions: txs }),
        });
        setSyncStatus("ok");
        setTimeout(() => setSyncStatus("idle"), 2000);
      } catch {
        setSyncStatus("error");
      }
    }, 600);
  }, []);

  const updateTransactions = (updater) => {
    setTransactions(prev => {
      const next = typeof updater === "function" ? updater(prev) : updater;
      pushTransactions(next);
      return next;
    });
  };

  const sendMessage = useCallback(async () => {
    const text = input.trim();
    if (!text || loading) return;
    setInput("");
    setLoading(true);

    const newMessages = [...messages, { role: "user", content: text }];
    setMessages(newMessages);

    try {
      const apiMsgs = newMessages
        .filter((m, i) => !(i === 0 && m.role === "assistant"))
        .map(m => ({ role: m.role, content: m.content }));

      const res = await fetch("/api/chat", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          model: "claude-sonnet-4-20250514",
          max_tokens: 1000,
          system: SYSTEM_PROMPT,
          messages: apiMsgs,
        }),
      });

      const data = await res.json();
      if (data.error) throw new Error(data.error);
      const raw = data.content?.[0]?.text || "{}";

      let parsed;
      try { parsed = JSON.parse(raw.replace(/```json|```/g, "").trim()); }
      catch { parsed = { transactions: [], pesan: raw }; }

      if (parsed.transactions?.length > 0) {
        const withIds = parsed.transactions.map(t => ({ ...t, id: genId() }));
        updateTransactions(prev => [...prev, ...withIds]);
      }
      setMessages(prev => [...prev, { role: "assistant", content: parsed.pesan || "Transaksi dicatat!" }]);
    } catch (err) {
      setMessages(prev => [...prev, {
        role: "assistant",
        content: `Maaf, terjadi kesalahan: ${err.message}`
      }]);
    } finally {
      setLoading(false);
      setTimeout(() => inputRef.current?.focus(), 80);
    }
  }, [input, loading, messages]);

  const exportExcel = () => {
    const wb = XLSX.utils.book_new();
    const totalIn = transactions.filter(t => t.jenis === "pemasukan").reduce((s, t) => s + t.jumlah, 0);
    const totalOut = transactions.filter(t => t.jenis === "pengeluaran").reduce((s, t) => s + t.jumlah, 0);
    const saldo = totalIn - totalOut;

    const rows = [
      ["LAPORAN KEUANGAN"],
      [`Diekspor: ${new Date().toLocaleDateString("id-ID", { dateStyle: "full" })}`],
      [],
      ["Tanggal", "Keterangan", "Kategori", "Jenis", "Pemasukan (Rp)", "Pengeluaran (Rp)"],
      ...transactions.map(t => [
        t.tanggal, t.keterangan, t.kategori,
        t.jenis === "pemasukan" ? "Pemasukan" : "Pengeluaran",
        t.jenis === "pemasukan" ? t.jumlah : "",
        t.jenis === "pengeluaran" ? t.jumlah : "",
      ]),
      [],
      ["", "", "", "TOTAL PEMASUKAN", totalIn, ""],
      ["", "", "", "TOTAL PENGELUARAN", "", totalOut],
      ["", "", "", "SALDO AKHIR", saldo >= 0 ? saldo : "", saldo < 0 ? Math.abs(saldo) : ""],
    ];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws["!cols"] = [{ wch: 14 }, { wch: 30 }, { wch: 16 }, { wch: 14 }, { wch: 18 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, ws, "Transaksi");

    const catMap = {};
    transactions.forEach(t => {
      if (!catMap[t.kategori]) catMap[t.kategori] = { pemasukan: 0, pengeluaran: 0 };
      catMap[t.kategori][t.jenis] += t.jumlah;
    });
    const ws2 = XLSX.utils.aoa_to_sheet([
      ["RINGKASAN PER KATEGORI"], [],
      ["Kategori", "Total Pemasukan (Rp)", "Total Pengeluaran (Rp)", "Neto (Rp)"],
      ...Object.entries(catMap).map(([k, v]) => [k, v.pemasukan || "", v.pengeluaran || "", v.pemasukan - v.pengeluaran]),
      [], ["GRAND TOTAL", totalIn, totalOut, saldo],
    ]);
    ws2["!cols"] = [{ wch: 20 }, { wch: 22 }, { wch: 22 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, ws2, "Ringkasan");
    XLSX.writeFile(wb, `Keuangan_${TODAY}.xlsx`);
  };

  const applyNewKey = async () => {
    const newKey = keyInput.trim();
    if (!newKey || newKey.length < 8) return;
    localStorage.setItem("finance:syncKey", newKey);
    setSyncKey(newKey);
    setKeyInput("");
    setShowKeyModal(false);
    setMessages([{ role: "assistant", content: WELCOME }]);
    await fetchTransactions(newKey);
  };

  const totalIn = transactions.filter(t => t.jenis === "pemasukan").reduce((s, t) => s + t.jumlah, 0);
  const totalOut = transactions.filter(t => t.jenis === "pengeluaran").reduce((s, t) => s + t.jumlah, 0);
  const saldo = totalIn - totalOut;

  const syncLabel = { idle: "", syncing: "Menyinkron…", ok: "✓ Tersinkron", error: "⚠ Gagal sinkron" };
  const syncColor = { idle: "transparent", syncing: "#78716c", ok: "#16a34a", error: "#dc2626" };

  return (
    <>
      <Head>
        <title>💰 Bot Keuangan</title>
        <meta name="viewport" content="width=device-width, initial-scale=1" />
      </Head>

      <div style={css.wrap}>
        {/* Header */}
        <div style={css.header}>
          <span style={{ fontSize: 22 }}>💰</span>
          <div>
            <div style={{ fontWeight: 600, fontSize: 15 }}>Bot Keuangan</div>
            <div style={{ fontSize: 11, color: "#78716c" }}>Catat keuangan dengan AI</div>
          </div>
          <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 10 }}>
            {syncStatus !== "idle" && (
              <span style={{ fontSize: 12, color: syncColor[syncStatus] }}>{syncLabel[syncStatus]}</span>
            )}
            <button onClick={() => setShowKeyModal(true)} style={css.iconBtn} title="Kunci Sinkron">
              🔑
            </button>
          </div>
        </div>

        {/* Summary */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(3,1fr)", gap: 8 }}>
          {[
            { label: "Pemasukan", val: fmt(totalIn), col: "#16a34a", bg: "#f0fdf4" },
            { label: "Pengeluaran", val: fmt(totalOut), col: "#dc2626", bg: "#fef2f2" },
            { label: "Saldo", val: fmt(saldo), col: saldo >= 0 ? "#16a34a" : "#dc2626", bg: "#f5f5f4" },
          ].map(c => (
            <div key={c.label} style={{ background: c.bg, border: "1px solid rgba(0,0,0,.08)", borderRadius: 8, padding: "10px 12px" }}>
              <div style={{ fontSize: 11, color: "#78716c", marginBottom: 3 }}>{c.label}</div>
              <div style={{ fontSize: 13, fontWeight: 600, color: c.col }}>{c.val}</div>
            </div>
          ))}
        </div>

        {/* Tabs */}
        <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
          {["chat", "list"].map(t => (
            <button key={t} onClick={() => setTab(t)} style={css.tabBtn(tab === t)}>
              {t === "chat" ? "💬 Chat" : `📋 Transaksi (${transactions.length})`}
            </button>
          ))}
          <div style={{ marginLeft: "auto", display: "flex", gap: 8 }}>
            {transactions.length > 0 && (
              <button onClick={exportExcel} style={{ ...css.outlineBtn, color: "#16a34a" }}>⬇️ Excel</button>
            )}
            {transactions.length > 0 && !confirmClear && (
              <button onClick={() => setConfirmClear(true)} style={css.outlineBtn}>🗑️</button>
            )}
            {confirmClear && (
              <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                <span style={{ fontSize: 12, color: "#78716c" }}>Hapus semua?</span>
                <button onClick={() => { updateTransactions([]); setConfirmClear(false); }} style={{ ...css.outlineBtn, color: "#dc2626" }}>Ya</button>
                <button onClick={() => setConfirmClear(false)} style={css.outlineBtn}>Batal</button>
              </div>
            )}
          </div>
        </div>

        {/* Chat */}
        {tab === "chat" && (
          <div style={css.chatBox}>
            <div style={css.msgList}>
              {messages.map((m, i) => (
                <div key={i} style={css.bubble(m.role === "user")}>{m.content}</div>
              ))}
              {loading && (
                <div style={{ display: "flex", gap: 5, padding: "4px 0" }}>
                  {[0, 1, 2].map(i => (
                    <div key={i} style={{ width: 7, height: 7, borderRadius: "50%", background: "#a8a29e", animation: `bounce 1s ${i * 0.2}s infinite` }} />
                  ))}
                </div>
              )}
              <div ref={chatEndRef} />
            </div>
            <div style={css.inputRow}>
              <input
                ref={inputRef}
                type="text"
                value={input}
                onChange={e => setInput(e.target.value)}
                onKeyDown={e => e.key === "Enter" && !e.shiftKey && sendMessage()}
                placeholder='"Gajian 8 juta" atau "Makan siang 50rb"'
                style={css.textInput}
              />
              <button onClick={sendMessage} disabled={loading || !input.trim()} style={css.sendBtn}>Kirim</button>
            </div>
          </div>
        )}

        {/* List */}
        {tab === "list" && (
          <div style={css.listBox}>
            {transactions.length === 0 ? (
              <div style={{ textAlign: "center", padding: "40px 24px", color: "#78716c", fontSize: 14 }}>
                Belum ada transaksi. Ceritakan di tab Chat!
              </div>
            ) : (
              <div>
                {[...transactions].reverse().map(t => (
                  <div key={t.id} style={css.txRow}>
                    <span style={{ fontSize: 20 }}>{ICONS[t.kategori] || "📌"}</span>
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontSize: 14, fontWeight: 500, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{t.keterangan}</div>
                      <div style={{ fontSize: 12, color: "#78716c" }}>{t.tanggal} · {t.kategori}</div>
                    </div>
                    <div style={{ fontSize: 14, fontWeight: 600, color: t.jenis === "pemasukan" ? "#16a34a" : "#dc2626", flexShrink: 0 }}>
                      {t.jenis === "pemasukan" ? "+" : "−"}{fmt(t.jumlah)}
                    </div>
                    <button onClick={() => updateTransactions(prev => prev.filter(x => x.id !== t.id))}
                      style={{ background: "none", border: "none", cursor: "pointer", color: "#a8a29e", fontSize: 15, padding: "2px 4px" }}>✕</button>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}

        {/* Sync Key Modal */}
        {showKeyModal && (
          <div style={css.overlay} onClick={() => setShowKeyModal(false)}>
            <div style={css.modal} onClick={e => e.stopPropagation()}>
              <div style={{ fontWeight: 600, fontSize: 16, marginBottom: 8 }}>🔑 Kunci Sinkron</div>
              <p style={{ fontSize: 13, color: "#78716c", marginBottom: 12, lineHeight: 1.6 }}>
                Gunakan kunci ini untuk menyinkron data antara laptop dan HP. Salin kunci di bawah, lalu tempel di perangkat lain.
              </p>
              <div style={{ background: "#f5f5f4", borderRadius: 8, padding: "10px 12px", fontFamily: "monospace", fontSize: 12, wordBreak: "break-all", marginBottom: 16, userSelect: "all" }}>
                {syncKey}
              </div>
              <button onClick={() => { navigator.clipboard.writeText(syncKey); }} style={{ ...css.outlineBtn, width: "100%", padding: "9px", marginBottom: 16 }}>
                📋 Salin Kunci
              </button>
              <hr style={{ border: "none", borderTop: "1px solid #e5e5e5", marginBottom: 16 }} />
              <div style={{ fontWeight: 500, fontSize: 13, marginBottom: 8 }}>Masukkan kunci dari perangkat lain:</div>
              <input
                type="text"
                value={keyInput}
                onChange={e => setKeyInput(e.target.value)}
                placeholder="Tempel kunci sinkron di sini…"
                style={{ ...css.textInput, width: "100%", marginBottom: 10 }}
              />
              <div style={{ display: "flex", gap: 8 }}>
                <button onClick={() => setShowKeyModal(false)} style={{ ...css.outlineBtn, flex: 1, padding: "9px" }}>Batal</button>
                <button onClick={applyNewKey} disabled={!keyInput.trim()} style={{ ...css.sendBtn, flex: 1 }}>Terapkan</button>
              </div>
            </div>
          </div>
        )}
      </div>

      <style>{`
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, sans-serif; background: #f5f5f4; color: #1c1917; min-height: 100dvh; -webkit-font-smoothing: antialiased; }
        @keyframes bounce { 0%,100%{transform:translateY(0)} 50%{transform:translateY(-5px)} }
        @media (prefers-color-scheme: dark) {
          body { background: #171717; color: #fafaf9; }
        }
      `}</style>
    </>
  );
}

const css = {
  wrap: {
    maxWidth: 600,
    margin: "0 auto",
    padding: "1rem",
    display: "flex",
    flexDirection: "column",
    gap: 12,
    minHeight: "100dvh",
  },
  header: {
    display: "flex",
    alignItems: "center",
    gap: 10,
    paddingBottom: 4,
  },
  iconBtn: {
    background: "none",
    border: "1px solid rgba(0,0,0,.12)",
    borderRadius: 8,
    padding: "6px 10px",
    cursor: "pointer",
    fontSize: 15,
  },
  tabBtn: (active) => ({
    padding: "7px 16px",
    borderRadius: 8,
    border: "1px solid rgba(0,0,0,.15)",
    background: active ? "#1c1917" : "transparent",
    color: active ? "#fff" : "#1c1917",
    fontSize: 13,
    fontWeight: active ? 500 : 400,
    cursor: "pointer",
  }),
  outlineBtn: {
    padding: "7px 12px",
    borderRadius: 8,
    border: "1px solid rgba(0,0,0,.15)",
    background: "transparent",
    color: "#1c1917",
    fontSize: 13,
    cursor: "pointer",
  },
  chatBox: {
    background: "#fff",
    border: "1px solid rgba(0,0,0,.1)",
    borderRadius: 12,
    display: "flex",
    flexDirection: "column",
    flex: 1,
    overflow: "hidden",
  },
  msgList: {
    flex: 1,
    overflowY: "auto",
    padding: 14,
    display: "flex",
    flexDirection: "column",
    gap: 10,
    minHeight: 260,
    maxHeight: "calc(100dvh - 380px)",
  },
  bubble: (isUser) => ({
    maxWidth: "80%",
    alignSelf: isUser ? "flex-end" : "flex-start",
    padding: "10px 14px",
    borderRadius: isUser ? "14px 14px 4px 14px" : "14px 14px 14px 4px",
    background: isUser ? "#1c1917" : "#f5f5f4",
    color: isUser ? "#fff" : "#1c1917",
    fontSize: 14,
    lineHeight: 1.65,
    whiteSpace: "pre-wrap",
  }),
  inputRow: {
    borderTop: "1px solid rgba(0,0,0,.08)",
    padding: 10,
    display: "flex",
    gap: 8,
  },
  textInput: {
    flex: 1,
    padding: "9px 13px",
    fontSize: 14,
    background: "#fff",
    color: "#1c1917",
    border: "1px solid rgba(0,0,0,.2)",
    borderRadius: 8,
    outline: "none",
  },
  sendBtn: {
    padding: "9px 18px",
    borderRadius: 8,
    border: "none",
    background: "#1c1917",
    color: "#fff",
    fontSize: 14,
    fontWeight: 500,
    cursor: "pointer",
  },
  listBox: {
    background: "#fff",
    border: "1px solid rgba(0,0,0,.1)",
    borderRadius: 12,
    overflow: "hidden",
    maxHeight: "calc(100dvh - 300px)",
    overflowY: "auto",
  },
  txRow: {
    display: "flex",
    alignItems: "center",
    gap: 11,
    padding: "12px 14px",
    borderBottom: "1px solid rgba(0,0,0,.06)",
  },
  overlay: {
    position: "fixed",
    inset: 0,
    background: "rgba(0,0,0,.5)",
    display: "flex",
    alignItems: "center",
    justifyContent: "center",
    zIndex: 100,
    padding: "1rem",
  },
  modal: {
    background: "#fff",
    borderRadius: 14,
    padding: "20px",
    width: "100%",
    maxWidth: 420,
    boxShadow: "0 20px 60px rgba(0,0,0,.2)",
  },
};
