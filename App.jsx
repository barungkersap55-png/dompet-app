import { useState, useEffect } from "react";
import * as XLSX from "xlsx";

const CATEGORIES = {
  income: [
    { id: "transfer", label: "Transfer", icon: "💸" },
  ],
  expense: [
    { id: "training",      label: "Training",      icon: "🏋️" },
    { id: "servis",        label: "Servis",         icon: "🔧" },
    { id: "bensin",        label: "Bensin",         icon: "⛽" },
    { id: "halo",          label: "Halo",           icon: "📱" },
    { id: "nursery",       label: "Nursery",        icon: "🌱" },
    { id: "aqua",          label: "Aqua",           icon: "💧" },
    { id: "iuran_air",     label: "Iuran Air",      icon: "🚰" },
    { id: "token_listrik", label: "Token Listrik",  icon: "⚡" },
    { id: "others",        label: "Others",         icon: "📦" },
  ],
};

const MONTHS      = ["Jan","Feb","Mar","Apr","Mei","Jun","Jul","Agu","Sep","Okt","Nov","Des"];
const MONTHS_FULL = ["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];

function formatRupiah(n) {
  return "Rp " + Math.abs(n).toLocaleString("id-ID");
}

const STORAGE_KEY = "budgetAppData_v1";
function loadData() {
  try { const r = localStorage.getItem(STORAGE_KEY); return r ? JSON.parse(r) : []; }
  catch { return []; }
}
function saveData(t) {
  try { localStorage.setItem(STORAGE_KEY, JSON.stringify(t)); } catch {}
}

const C = {
  bg:           "#070b11",
  surface:      "#0d1520",
  surfaceHigh:  "#111d2e",
  border:       "rgba(56,189,248,0.15)",
  borderBright: "rgba(56,189,248,0.38)",
  accent:       "#38bdf8",
  accentDim:    "rgba(56,189,248,0.12)",
  accentGlow:   "rgba(56,189,248,0.07)",
  textPrimary:  "#e2eef8",
  textSub:      "#4a6a85",
  textMuted:    "#263d52",
  green:        "#34d399",
  greenDim:     "rgba(52,211,153,0.1)",
  greenBorder:  "rgba(52,211,153,0.25)",
  red:          "#f87171",
  redDim:       "rgba(248,113,113,0.1)",
  redBorder:    "rgba(248,113,113,0.25)",
};

export default function BudgetApp() {
  const [transactions, setTransactions] = useState(() => loadData());
  const [view, setView]     = useState("dashboard");
  const [form, setForm]     = useState({
    type: "expense", amount: "", category: "training",
    note: "", date: new Date().toISOString().split("T")[0],
  });
  const [filterMonth, setFilterMonth] = useState(new Date().getMonth());
  const [filterYear]                  = useState(new Date().getFullYear());
  const [deleteConfirm, setDeleteConfirm] = useState(null);
  const [downloading, setDownloading]     = useState(false);

  useEffect(() => { saveData(transactions); }, [transactions]);

  const filtered = transactions.filter(t => {
    const d = new Date(t.date);
    return d.getMonth() === filterMonth && d.getFullYear() === filterYear;
  });

  const totalIncome  = filtered.filter(t => t.type === "income") .reduce((s,t) => s+t.amount, 0);
  const totalExpense = filtered.filter(t => t.type === "expense").reduce((s,t) => s+t.amount, 0);
  const balance      = totalIncome - totalExpense;

  const expenseByCategory = CATEGORIES.expense.map(cat => ({
    ...cat,
    total: filtered.filter(t => t.type==="expense" && t.category===cat.id).reduce((s,t)=>s+t.amount,0),
  })).filter(c=>c.total>0).sort((a,b)=>b.total-a.total);

  const barMax = expenseByCategory[0]?.total || 1;

  const getCategoryInfo = (type, id) => {
    const list = type==="income" ? CATEGORIES.income : CATEGORIES.expense;
    return list.find(c=>c.id===id) || { label:"Others", icon:"📦" };
  };

  const addTransaction = () => {
    const amt = parseFloat(form.amount);
    if (!form.amount || isNaN(amt) || amt <= 0) return;
    setTransactions(prev => [{
      id: Date.now(), type: form.type, amount: amt,
      category: form.category, note: form.note.trim(), date: form.date,
    }, ...prev]);
    setForm(f => ({ ...f, amount: "", note: "" }));
    setView("dashboard");
  };

  const deleteTransaction = id => {
    setTransactions(prev => prev.filter(t=>t.id!==id));
    setDeleteConfirm(null);
  };

  const exportToExcel = () => {
    if (filtered.length === 0) return;
    setDownloading(true);

    const rows = filtered
      .slice()
      .sort((a,b) => new Date(a.date) - new Date(b.date))
      .map(t => {
        const cat = getCategoryInfo(t.type, t.category);
        return {
          "Tanggal"     : new Date(t.date).toLocaleDateString("id-ID", { day:"2-digit", month:"long", year:"numeric" }),
          "Jenis"       : t.type === "income" ? "Pemasukan" : "Pengeluaran",
          "Kategori"    : cat.label,
          "Catatan"     : t.note || "-",
          "Jumlah (Rp)" : t.amount,
        };
      });

    rows.push({ "Tanggal":"", "Jenis":"", "Kategori":"", "Catatan":"TOTAL PENGELUARAN", "Jumlah (Rp)": totalExpense });
    rows.push({ "Tanggal":"", "Jenis":"", "Kategori":"", "Catatan":"TOTAL PEMASUKAN",   "Jumlah (Rp)": totalIncome  });
    rows.push({ "Tanggal":"", "Jenis":"", "Kategori":"", "Catatan":"SALDO",              "Jumlah (Rp)": balance      });

    const ws1 = XLSX.utils.json_to_sheet(rows);
    ws1["!cols"] = [{ wch:22 }, { wch:14 }, { wch:16 }, { wch:28 }, { wch:18 }];

    const summaryRows = [
      { "Kategori": "Periode",            "Total (Rp)": `${MONTHS_FULL[filterMonth]} ${filterYear}` },
      { "Kategori": "",                   "Total (Rp)": "" },
      { "Kategori": "TOTAL PEMASUKAN",    "Total (Rp)": totalIncome  },
      { "Kategori": "TOTAL PENGELUARAN",  "Total (Rp)": totalExpense },
      { "Kategori": "SALDO",              "Total (Rp)": balance      },
      { "Kategori": "",                   "Total (Rp)": "" },
      { "Kategori": "Detail per Kategori","Total (Rp)": "" },
      ...expenseByCategory.map(c => ({ "Kategori": c.label, "Total (Rp)": c.total })),
    ];
    const ws2 = XLSX.utils.json_to_sheet(summaryRows);
    ws2["!cols"] = [{ wch:30 }, { wch:18 }];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws1, "Transaksi");
    XLSX.utils.book_append_sheet(wb, ws2, "Ringkasan");
    XLSX.writeFile(wb, `Dompet_${MONTHS[filterMonth]}_${filterYear}.xlsx`);
    setTimeout(() => setDownloading(false), 1000);
  };

  const inputStyle = {
    width:"100%", padding:"13px 14px",
    background: C.surfaceHigh, border:`1px solid ${C.border}`,
    borderRadius:12, color:C.textPrimary, fontSize:14,
    fontFamily:"inherit", outline:"none", boxSizing:"border-box",
  };

  return (
    <div style={{ fontFamily:"'Segoe UI',system-ui,sans-serif", minHeight:"100vh", background:C.bg, color:C.textPrimary, maxWidth:420, margin:"0 auto", position:"relative" }}>

      <div style={{ position:"fixed", top:-120, right:-80, width:340, height:340, background:`radial-gradient(circle, ${C.accentGlow} 0%, transparent 70%)`, pointerEvents:"none", zIndex:0 }} />

      {/* HEADER */}
      <div style={{ padding:"28px 22px 14px", position:"relative", zIndex:1 }}>
        <div style={{ display:"flex", justifyContent:"space-between", alignItems:"center" }}>
          <div>
            <div style={{ fontSize:10, letterSpacing:4, color:C.accent, textTransform:"uppercase", marginBottom:4 }}>Keuangan Pribadi</div>
            <h1 style={{ margin:0, fontSize:24, fontWeight:700, color:C.textPrimary, letterSpacing:-0.5 }}>
              Dompet<span style={{ color:C.accent }}>.</span>
            </h1>
          </div>
          <select value={filterMonth} onChange={e=>setFilterMonth(+e.target.value)}
            style={{ background:C.accentDim, border:`1px solid ${C.borderBright}`, color:C.accent, padding:"7px 13px", borderRadius:20, fontSize:12, fontFamily:"inherit", cursor:"pointer", outline:"none" }}>
            {MONTHS.map((m,i)=><option key={i} value={i} style={{ background:C.surface }}>{m} {filterYear}</option>)}
          </select>
        </div>
      </div>

      {/* BALANCE CARD */}
      <div style={{ margin:"0 18px 18px", background:`linear-gradient(135deg, ${C.surfaceHigh} 0%, ${C.surface} 100%)`, border:`1px solid ${C.borderBright}`, borderRadius:20, padding:"22px", position:"relative", overflow:"hidden", zIndex:1 }}>
        <div style={{ position:"absolute", top:-40, right:-40, width:140, height:140, background:`radial-gradient(circle, ${C.accentDim} 0%, transparent 70%)`, borderRadius:"50%" }} />
        <div style={{ fontSize:10, letterSpacing:3, color:C.textSub, textTransform:"uppercase", marginBottom:6 }}>Saldo Bulan Ini</div>
        <div style={{ fontSize:32, fontWeight:700, color:balance>=0 ? C.accent : C.red, letterSpacing:-1, marginBottom:18 }}>
          {balance<0?"-":""}{formatRupiah(balance)}
        </div>
        <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
          <div style={{ background:C.greenDim, border:`1px solid ${C.greenBorder}`, borderRadius:12, padding:"11px 13px" }}>
            <div style={{ fontSize:9, letterSpacing:2, color:C.green, textTransform:"uppercase", marginBottom:4 }}>Pemasukan</div>
            <div style={{ fontSize:15, color:C.green }}>{formatRupiah(totalIncome)}</div>
          </div>
          <div style={{ background:C.redDim, border:`1px solid ${C.redBorder}`, borderRadius:12, padding:"11px 13px" }}>
            <div style={{ fontSize:9, letterSpacing:2, color:C.red, textTransform:"uppercase", marginBottom:4 }}>Pengeluaran</div>
            <div style={{ fontSize:15, color:C.red }}>{formatRupiah(totalExpense)}</div>
          </div>
        </div>
      </div>

      {/* NAV TABS */}
      <div style={{ display:"flex", margin:"0 18px 16px", background:C.surface, borderRadius:14, padding:4, gap:2, zIndex:1, position:"relative", border:`1px solid ${C.border}` }}>
        {[["dashboard","Ikhtisar"],["add","+ Tambah"],["history","Riwayat"]].map(([key,label])=>(
          <button key={key} onClick={()=>setView(key)} style={{
            flex:1, padding:"9px 4px", borderRadius:10, border:"none", cursor:"pointer",
            fontSize:12, fontFamily:"inherit", letterSpacing:0.3, transition:"all 0.2s",
            background: view===key ? C.accentDim : "transparent",
            color: view===key ? C.accent : C.textSub,
            borderBottom: view===key ? `1px solid ${C.accent}` : "1px solid transparent",
          }}>{label}</button>
        ))}
      </div>

      {/* DASHBOARD */}
      {view==="dashboard" && (
        <div style={{ padding:"0 18px 100px", zIndex:1, position:"relative" }}>
          {totalIncome>0 && (
            <div style={{ marginBottom:18 }}>
              <div style={{ display:"flex", justifyContent:"space-between", marginBottom:7 }}>
                <span style={{ fontSize:10, letterSpacing:2, color:C.textSub, textTransform:"uppercase" }}>Rasio Tabungan</span>
                <span style={{ fontSize:12, color:C.accent }}>{Math.round(Math.max(0,balance/totalIncome)*100)}%</span>
              </div>
              <div style={{ height:5, background:"rgba(255,255,255,0.05)", borderRadius:3, overflow:"hidden" }}>
                <div style={{ height:"100%", width:`${Math.max(0,Math.min(100,(balance/totalIncome)*100))}%`, background:`linear-gradient(90deg, #0ea5e9, ${C.accent})`, borderRadius:3, transition:"width 0.5s ease" }} />
              </div>
            </div>
          )}
          {expenseByCategory.length>0 ? (
            <div style={{ background:C.surface, border:`1px solid ${C.border}`, borderRadius:16, padding:16, marginBottom:16 }}>
              <div style={{ fontSize:10, letterSpacing:3, color:C.textSub, textTransform:"uppercase", marginBottom:14 }}>Pengeluaran per Kategori</div>
              {expenseByCategory.map(cat=>(
                <div key={cat.id} style={{ marginBottom:12 }}>
                  <div style={{ display:"flex", justifyContent:"space-between", marginBottom:5 }}>
                    <span style={{ fontSize:13, color:C.textPrimary }}>{cat.icon} {cat.label}</span>
                    <span style={{ fontSize:13, color:C.red }}>{formatRupiah(cat.total)}</span>
                  </div>
                  <div style={{ height:4, background:"rgba(255,255,255,0.05)", borderRadius:2, overflow:"hidden" }}>
                    <div style={{ height:"100%", width:`${(cat.total/barMax)*100}%`, background:`linear-gradient(90deg, #7f1d1d, ${C.red})`, borderRadius:2, transition:"width 0.5s ease" }} />
                  </div>
                </div>
              ))}
            </div>
          ) : (
            <div style={{ textAlign:"center", padding:"50px 20px", color:C.textMuted }}>
              <div style={{ fontSize:40, marginBottom:12 }}>🪙</div>
              <div style={{ fontSize:14 }}>Belum ada transaksi bulan ini</div>
            </div>
          )}
          {filtered.length>0 && (
            <div>
              <div style={{ fontSize:10, letterSpacing:3, color:C.textSub, textTransform:"uppercase", marginBottom:10 }}>Transaksi Terbaru</div>
              {filtered.slice(0,5).map(t=>{
                const cat=getCategoryInfo(t.type,t.category);
                return (
                  <div key={t.id} style={{ display:"flex", alignItems:"center", gap:11, padding:"11px 13px", background:C.surface, borderRadius:12, marginBottom:7, border:`1px solid ${C.border}` }}>
                    <div style={{ width:36, height:36, borderRadius:10, background:t.type==="income"?C.greenDim:C.redDim, display:"flex", alignItems:"center", justifyContent:"center", fontSize:17, flexShrink:0 }}>{cat.icon}</div>
                    <div style={{ flex:1, minWidth:0 }}>
                      <div style={{ fontSize:13, color:C.textPrimary, whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}>{t.note||cat.label}</div>
                      <div style={{ fontSize:11, color:C.textMuted, marginTop:2 }}>{new Date(t.date).toLocaleDateString("id-ID",{day:"numeric",month:"short"})}</div>
                    </div>
                    <div style={{ fontSize:13, color:t.type==="income"?C.green:C.red, fontWeight:600 }}>
                      {t.type==="income"?"+":"-"}{formatRupiah(t.amount)}
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}

      {/* ADD TRANSACTION */}
      {view==="add" && (
        <div style={{ padding:"0 18px 100px", zIndex:1, position:"relative" }}>
          <div style={{ display:"flex", background:C.surface, borderRadius:14, padding:4, marginBottom:18, border:`1px solid ${C.border}` }}>
            {["expense","income"].map(type=>(
              <button key={type} onClick={()=>setForm(f=>({ ...f, type, category:type==="income"?"transfer":"training" }))} style={{
                flex:1, padding:"11px", borderRadius:10, border:"none", cursor:"pointer",
                fontSize:13, fontFamily:"inherit", transition:"all 0.2s",
                background: form.type===type ? (type==="income"?C.greenDim:C.redDim) : "transparent",
                color: form.type===type ? (type==="income"?C.green:C.red) : C.textSub,
              }}>{type==="income"?"💚 Pemasukan":"🔴 Pengeluaran"}</button>
            ))}
          </div>
          <div style={{ marginBottom:14 }}>
            <div style={{ fontSize:10, letterSpacing:2, color:C.textSub, textTransform:"uppercase", marginBottom:7 }}>Jumlah</div>
            <div style={{ position:"relative" }}>
              <span style={{ position:"absolute", left:14, top:"50%", transform:"translateY(-50%)", color:C.accent, fontSize:13 }}>Rp</span>
              <input type="number" placeholder="0" value={form.amount}
                onChange={e=>setForm(f=>({ ...f, amount:e.target.value }))}
                style={{ ...inputStyle, paddingLeft:42, fontSize:20, border:`1px solid ${C.borderBright}` }} />
            </div>
          </div>
          <div style={{ marginBottom:14 }}>
            <div style={{ fontSize:10, letterSpacing:2, color:C.textSub, textTransform:"uppercase", marginBottom:7 }}>Kategori</div>
            {form.type==="income" ? (
              <div style={{ padding:"14px", borderRadius:12, border:`1px solid ${C.borderBright}`, background:C.accentDim, color:C.accent, textAlign:"center", fontSize:15, fontWeight:600 }}>
                💸 Transfer
              </div>
            ) : (
              <div style={{ display:"grid", gridTemplateColumns:"repeat(3, 1fr)", gap:8 }}>
                {CATEGORIES.expense.map(cat=>(
                  <button key={cat.id} onClick={()=>setForm(f=>({ ...f, category:cat.id }))} style={{
                    padding:"10px 4px", borderRadius:10, cursor:"pointer", fontFamily:"inherit",
                    fontSize:11, textAlign:"center", transition:"all 0.15s",
                    border:`1px solid ${form.category===cat.id ? C.borderBright : C.border}`,
                    background: form.category===cat.id ? C.accentDim : C.surfaceHigh,
                    color: form.category===cat.id ? C.accent : C.textSub,
                  }}>
                    <div style={{ fontSize:20, marginBottom:3 }}>{cat.icon}</div>
                    <div style={{ lineHeight:1.2 }}>{cat.label}</div>
                  </button>
                ))}
              </div>
            )}
          </div>
          <div style={{ marginBottom:14 }}>
            <div style={{ fontSize:10, letterSpacing:2, color:C.textSub, textTransform:"uppercase", marginBottom:7 }}>Catatan (opsional)</div>
            <input type="text" placeholder="Deskripsi transaksi..." value={form.note}
              onChange={e=>setForm(f=>({ ...f, note:e.target.value }))}
              style={inputStyle} />
          </div>
          <div style={{ marginBottom:22 }}>
            <div style={{ fontSize:10, letterSpacing:2, color:C.textSub, textTransform:"uppercase", marginBottom:7 }}>Tanggal</div>
            <input type="date" value={form.date}
              onChange={e=>setForm(f=>({ ...f, date:e.target.value }))}
              style={{ ...inputStyle, colorScheme:"dark" }} />
          </div>
          <button onClick={addTransaction}
            disabled={!form.amount||isNaN(parseFloat(form.amount))||parseFloat(form.amount)<=0}
            style={{
              width:"100%", padding:"15px", borderRadius:14, border:"none", cursor:"pointer",
              fontSize:15, fontFamily:"inherit", fontWeight:700, transition:"opacity 0.2s",
              background:`linear-gradient(135deg, #0ea5e9, ${C.accent})`,
              color:"#020d18",
              opacity:(!form.amount||isNaN(parseFloat(form.amount))||parseFloat(form.amount)<=0)?0.35:1,
            }}>
            Simpan Transaksi
          </button>
        </div>
      )}

      {/* HISTORY */}
      {view==="history" && (
        <div style={{ padding:"0 18px 100px", zIndex:1, position:"relative" }}>
          <button onClick={exportToExcel} disabled={filtered.length===0||downloading}
            style={{
              width:"100%", marginBottom:14, padding:"13px 16px", borderRadius:12,
              border:`1px solid ${filtered.length===0 ? C.border : "rgba(52,211,153,0.4)"}`,
              background: filtered.length===0 ? "transparent" : "rgba(52,211,153,0.08)",
              color: filtered.length===0 ? C.textMuted : C.green,
              fontSize:13, fontFamily:"inherit", fontWeight:600,
              cursor: filtered.length===0 ? "not-allowed" : "pointer",
              display:"flex", alignItems:"center", justifyContent:"center", gap:8,
            }}>
            {downloading ? "⏳ Mengunduh..." : `⬇️ Unduh Excel — ${MONTHS[filterMonth]} ${filterYear}${filtered.length>0?` (${filtered.length} transaksi)`:""}`}
          </button>
          {filtered.length===0 ? (
            <div style={{ textAlign:"center", padding:"50px 20px", color:C.textMuted }}>
              <div style={{ fontSize:40, marginBottom:12 }}>📭</div>
              <div style={{ fontSize:14 }}>Tidak ada transaksi bulan ini</div>
            </div>
          ) : filtered.map(t=>{
            const cat=getCategoryInfo(t.type,t.category);
            return (
              <div key={t.id} style={{ display:"flex", alignItems:"center", gap:11, padding:"11px 13px", background:C.surface, borderRadius:12, marginBottom:7, border:`1px solid ${C.border}` }}>
                <div style={{ width:38, height:38, borderRadius:10, background:t.type==="income"?C.greenDim:C.redDim, display:"flex", alignItems:"center", justifyContent:"center", fontSize:18, flexShrink:0 }}>{cat.icon}</div>
                <div style={{ flex:1, minWidth:0 }}>
                  <div style={{ fontSize:13, color:C.textPrimary, whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}>{t.note||cat.label}</div>
                  <div style={{ fontSize:11, color:C.textMuted, marginTop:2 }}>{new Date(t.date).toLocaleDateString("id-ID",{day:"numeric",month:"long",year:"numeric"})}</div>
                </div>
                <div style={{ textAlign:"right" }}>
                  <div style={{ fontSize:13, color:t.type==="income"?C.green:C.red, fontWeight:600 }}>
                    {t.type==="income"?"+":"-"}{formatRupiah(t.amount)}
                  </div>
                  <button onClick={()=>setDeleteConfirm(t.id)}
                    style={{ background:"none", border:"none", color:C.textMuted, cursor:"pointer", fontSize:11, marginTop:2, padding:0, fontFamily:"inherit" }}>hapus</button>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* DELETE CONFIRM */}
      {deleteConfirm && (
        <div style={{ position:"fixed", inset:0, background:"rgba(0,0,0,0.85)", display:"flex", alignItems:"flex-end", zIndex:100 }}>
          <div style={{ width:"100%", background:C.surfaceHigh, borderRadius:"20px 20px 0 0", padding:24, border:`1px solid ${C.border}` }}>
            <div style={{ fontSize:16, color:C.textPrimary, marginBottom:6, textAlign:"center" }}>Hapus transaksi?</div>
            <div style={{ fontSize:13, color:C.textSub, textAlign:"center", marginBottom:20 }}>Tindakan ini tidak bisa dibatalkan.</div>
            <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:10 }}>
              <button onClick={()=>setDeleteConfirm(null)} style={{ padding:"13px", borderRadius:12, border:`1px solid ${C.border}`, background:"transparent", color:C.textSub, fontSize:14, fontFamily:"inherit", cursor:"pointer" }}>Batal</button>
              <button onClick={()=>deleteTransaction(deleteConfirm)} style={{ padding:"13px", borderRadius:12, border:"none", background:C.redDim, color:C.red, fontSize:14, fontFamily:"inherit", cursor:"pointer" }}>Hapus</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
