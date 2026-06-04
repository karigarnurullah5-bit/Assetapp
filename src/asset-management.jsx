import { useState, useEffect, useRef, useCallback } from "react";
import * as XLSX from "xlsx";

// ─── Firebase Config ──────────────────────────────────────────────────────────
// Uses Firebase REST API (no SDK needed) with a public demo database.
// Replace FIREBASE_URL with your own Firebase Realtime Database URL for production.
const FIREBASE_URL = "https://asset-master-demo-default-rtdb.firebaseio.com";
// NOTE: For your own project, create a free Firebase project at console.firebase.google.com
// and replace the URL above. Set database rules to allow read/write for testing.

// ─── Storage & Sync helpers ───────────────────────────────────────────────────
const STORE_KEY = "ams_assets_v2";
const HIST_KEY  = "ams_history_v2";
const SYNC_KEY  = "ams_lastpull";

const local = {
  assets:  () => { try { return JSON.parse(localStorage.getItem(STORE_KEY)) || null; } catch { return null; } },
  history: () => { try { return JSON.parse(localStorage.getItem(HIST_KEY))  || {}; } catch { return {}; } },
  save: (assets, history) => {
    localStorage.setItem(STORE_KEY, JSON.stringify(assets));
    localStorage.setItem(HIST_KEY,  JSON.stringify(history));
    localStorage.setItem(SYNC_KEY,  Date.now().toString());
    try { new BroadcastChannel("ams_sync").postMessage("sync"); } catch {}
  }
};

// Firebase REST helpers
const fb = {
  get: async (path) => {
    try {
      const r = await fetch(`${FIREBASE_URL}/${path}.json`, { cache:"no-store" });
      if (!r.ok) return null;
      return await r.json();
    } catch { return null; }
  },
  set: async (path, data) => {
    try {
      const r = await fetch(`${FIREBASE_URL}/${path}.json`, {
        method:"PUT", headers:{"Content-Type":"application/json"},
        body: JSON.stringify(data)
      });
      return r.ok;
    } catch { return false; }
  },
  patch: async (path, data) => {
    try {
      const r = await fetch(`${FIREBASE_URL}/${path}.json`, {
        method:"PATCH", headers:{"Content-Type":"application/json"},
        body: JSON.stringify(data)
      });
      return r.ok;
    } catch { return false; }
  },
  listen: (path, cb) => {
    // Firebase SSE streaming
    try {
      const es = new EventSource(`${FIREBASE_URL}/${path}.json`);
      es.addEventListener("put", (e) => { try { const d = JSON.parse(e.data); if (d?.data) cb(d.data); } catch {} });
      es.addEventListener("patch", (e) => { try { cb(null, JSON.parse(e.data)); } catch {} });
      return () => es.close();
    } catch { return () => {}; }
  }
};

// ─── Utilities ────────────────────────────────────────────────────────────────
const uid = () => `${Date.now().toString(36)}-${Math.random().toString(36).slice(2,7)}`;
const calcDue = (next) => {
  if (!next) return null;
  return Math.ceil((new Date(next) - new Date()) / 86400000);
};
const getStatusCat = (s = "") => {
  const v = s.toLowerCase().trim();
  if (v === "damaged") return "damaged";
  if (v === "store" || v === "") return "store";
  return "in-use";
};
const emptyRow = () => ({
  id:uid(), assetNo:"", tagNo:"", assetCode:"", description:"",
  brand:"", model:"", slNo:"", certNo:"", dateInspection:"",
  nextInspection:"", location:"", tprNo:"", status:""
});

const SAMPLE_DATA = [
  { id:"s1", assetNo:"001-001-001", tagNo:"001-001-A", assetCode:"MC-CMP-001", description:"Desktop Computer", brand:"Dell", model:"OptiPlex 7090", slNo:"SN123456", certNo:"CERT-2024-001", dateInspection:"2024-01-15", nextInspection:"2025-01-15", location:"IT Department", tprNo:"TPR-001", status:"John Smith" },
  { id:"s2", assetNo:"001-002-001", tagNo:"001-002-B", assetCode:"MC-PRN-002", description:"Laser Printer",    brand:"HP",      model:"LaserJet Pro", slNo:"SN789012", certNo:"CERT-2024-002", dateInspection:"2024-02-10", nextInspection:"2025-02-10", location:"Admin Office",  tprNo:"TPR-002", status:"store" },
  { id:"s3", assetNo:"002-001-001", tagNo:"002-001-C", assetCode:"MC-GEN-003", description:"Generator 5KVA",  brand:"Honda",   model:"EU5000is",     slNo:"SN345678", certNo:"CERT-2024-003", dateInspection:"2023-06-01", nextInspection:"2024-06-01", location:"Power Room",    tprNo:"TPR-003", status:"damaged" },
  { id:"s4", assetNo:"002-002-001", tagNo:"002-002-D", assetCode:"EQ-WLD-004", description:"Welding Machine",  brand:"Lincoln", model:"Power MIG 210", slNo:"SN901234", certNo:"CERT-2024-004", dateInspection:"2024-03-20", nextInspection:"2025-03-20", location:"Workshop",      tprNo:"TPR-004", status:"store" },
  { id:"s5", assetNo:"003-001-001", tagNo:"003-001-E", assetCode:"MC-LAP-005", description:"Laptop Computer",  brand:"Lenovo",  model:"ThinkPad X1",  slNo:"SN567890", certNo:"CERT-2024-005", dateInspection:"2024-04-05", nextInspection:"2025-04-05", location:"Finance Dept",  tprNo:"TPR-005", status:"Sarah Ahmed" },
];

// ─── Column config (for export headers) ──────────────────────────────────────
const COLS = [
  { key:"assetNo",        label:"Asset No" },
  { key:"tagNo",          label:"Tag No" },
  { key:"assetCode",      label:"Asset Code" },
  { key:"description",    label:"Description" },
  { key:"brand",          label:"Brand Name" },
  { key:"model",          label:"Model Name" },
  { key:"slNo",           label:"Sl. No" },
  { key:"certNo",         label:"Certificate No" },
  { key:"dateInspection", label:"Date of Inspection" },
  { key:"nextInspection", label:"Next Inspection Date" },
  { key:"location",       label:"Assigned Location / User" },
  { key:"tprNo",          label:"TPR No" },
  { key:"status",         label:"Status / Remark" },
];

// ─── Excel Export ─────────────────────────────────────────────────────────────
const exportToExcel = (assets, filename = "Asset_Register") => {
  const rows = assets.map(a => {
    const due = calcDue(a.nextInspection);
    const obj = {};
    COLS.forEach(c => { obj[c.label] = a[c.key] || ""; });
    obj["Balance Due Days"] = due === null ? "" : due < 0 ? `${Math.abs(due)} days overdue` : `${due} days`;
    return obj;
  });
  const ws = XLSX.utils.json_to_sheet(rows);
  // Column widths
  const wscols = [...COLS.map(c => ({ wch: Math.max(c.label.length, 16) })), { wch: 18 }];
  ws["!cols"] = wscols;
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Asset Register");
  XLSX.writeFile(wb, `${filename}_${new Date().toISOString().slice(0,10)}.xlsx`);
};

const exportTemplate = () => {
  const headers = COLS.map(c => c.label);
  const ws = XLSX.utils.aoa_to_sheet([headers, headers.map(() => "")]);
  ws["!cols"] = headers.map(() => ({ wch: 20 }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Import Template");
  XLSX.writeFile(wb, "Asset_Import_Template.xlsx");
};

// ─── Icons ────────────────────────────────────────────────────────────────────
const SVG = ({ d, size = 15 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none"
    stroke="currentColor" strokeWidth={2} strokeLinecap="round" strokeLinejoin="round">
    <path d={d} />
  </svg>
);
const ICONS = {
  plus:     "M12 5v14M5 12h14",
  upload:   "M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4M17 8l-5-5-5 5M12 3v12",
  download: "M21 15v4a2 2 0 01-2 2H5a2 2 0 01-2-2v-4M7 10l5 5 5-5M12 15V3",
  excel:    "M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8zM14 2v6h6M8 13h8M8 17h5",
  trash:    "M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6",
  search:   "M21 21l-4.35-4.35M17 11A6 6 0 115 11a6 6 0 0112 0z",
  edit:     "M11 4H4a2 2 0 00-2 2v14a2 2 0 002 2h14a2 2 0 002-2v-7M18.5 2.5a2.121 2.121 0 013 3L12 15l-4 1 1-4z",
  save:     "M19 21H5a2 2 0 01-2-2V5a2 2 0 012-2h11l5 5v11a2 2 0 01-2 2zM17 21v-8H7v8M7 3v5h8",
  x:        "M18 6L6 18M6 6l12 12",
  history:  "M12 8v4l3 3M3.05 11a9 9 0 109.9-8.95",
  refresh:  "M23 4v6h-6M1 20v-6h6M3.51 9a9 9 0 0114.85-3.36L23 10M1 14l4.64 4.36A9 9 0 0020.49 15",
  cloud:    "M18 10h-1.26A8 8 0 109 20h9a5 5 0 000-10z",
  check:    "M20 6L9 17l-5-5",
  copy:     "M20 9H11a2 2 0 00-2 2v9a2 2 0 002 2h9a2 2 0 002-2v-9a2 2 0 00-2-2zM5 15H4a2 2 0 01-2-2V4a2 2 0 012-2h9a2 2 0 012 2v1",
  filter:   "M22 3H2l8 9.46V19l4 2v-8.54L22 3",
  template: "M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8zM14 2v6h6M16 13H8M16 17H8M10 9H8",
  wifi:     "M1.42 9a16 16 0 0121.16 0M5 12.55a11 11 0 0114.08 0M8.53 16.11a6 6 0 016.95 0M12 20h.01",
};
const Ico = ({ n, size }) => <SVG d={ICONS[n]} size={size} />;

// ─── Status Badge ─────────────────────────────────────────────────────────────
const CAT_STYLE = {
  "damaged": { bg:"#3d1111", fg:"#ff6b6b", border:"#7f1d1d" },
  "store":   { bg:"#0f2a1a", fg:"#4ade80", border:"#14532d" },
  "in-use":  { bg:"#0f1e3d", fg:"#60a5fa", border:"#1e3a8a" },
};
const StatusBadge = ({ status }) => {
  const cat = getStatusCat(status);
  const c = CAT_STYLE[cat];
  const label = cat === "in-use" ? status : cat === "store" ? "In Store" : "Damaged";
  return (
    <span style={{ background:c.bg, color:c.fg, border:`1px solid ${c.border}`,
      padding:"2px 9px", borderRadius:"20px", fontSize:"11px", fontWeight:"700",
      letterSpacing:"0.3px", whiteSpace:"nowrap", display:"inline-block" }}>
      {label}
    </span>
  );
};

// ─── Due Badge ────────────────────────────────────────────────────────────────
const DueBadge = ({ next }) => {
  const d = calcDue(next);
  if (d === null) return <span style={{ color:"#334155" }}>—</span>;
  const c = d < 0 ? "#ef4444" : d < 30 ? "#fb923c" : d < 90 ? "#facc15" : "#4ade80";
  return <span style={{ color:c, fontWeight:"700", fontSize:"12px", fontFamily:"monospace" }}>
    {d < 0 ? `▲ ${Math.abs(d)}d overdue` : `${d}d`}
  </span>;
};

// ─── Tag Input ────────────────────────────────────────────────────────────────
const TagInput = ({ value, onChange, disabled, style }) => (
  <input value={value} disabled={disabled}
    onChange={e => onChange(e.target.value)}
    placeholder="Tag No"
    style={{ ...iStyle, ...style }} />
);

// ─── Shared input style ───────────────────────────────────────────────────────
const iStyle = {
  background:"#0a1628", border:"1px solid #1e3a5f", borderRadius:"5px",
  color:"#e2e8f0", padding:"5px 8px", fontSize:"12px", width:"100%",
  outline:"none", boxSizing:"border-box",
};

// ─── Toast ────────────────────────────────────────────────────────────────────
const TOAST_COLORS = {
  success: { bg:"#052e16", border:"#16a34a", text:"#4ade80" },
  error:   { bg:"#450a0a", border:"#dc2626", text:"#f87171" },
  info:    { bg:"#0c1a40", border:"#2563eb", text:"#93c5fd" },
  sync:    { bg:"#1a0a40", border:"#7c3aed", text:"#a78bfa" },
};
const Toast = ({ toasts, remove }) => (
  <div style={{ position:"fixed", bottom:"24px", right:"24px", zIndex:9999, display:"flex", flexDirection:"column", gap:"8px", pointerEvents:"none" }}>
    {toasts.map(t => {
      const c = TOAST_COLORS[t.type] || TOAST_COLORS.info;
      return (
        <div key={t.id} style={{ background:c.bg, border:`1px solid ${c.border}`, borderRadius:"10px",
          padding:"11px 16px", display:"flex", alignItems:"center", gap:"10px",
          fontSize:"13px", boxShadow:"0 8px 32px rgba(0,0,0,.6)", pointerEvents:"auto",
          animation:"slideIn .2s ease", maxWidth:"320px" }}>
          <span style={{ color:c.text, flex:1 }}>{t.msg}</span>
          <button onClick={() => remove(t.id)} style={{ background:"none", border:"none", color:"#475569", cursor:"pointer", padding:"0 2px" }}>
            <Ico n="x" size={12}/>
          </button>
        </div>
      );
    })}
  </div>
);

const useToast = () => {
  const [toasts, setToasts] = useState([]);
  const add = useCallback((msg, type = "success", dur = 3500) => {
    const id = uid();
    setToasts(p => [...p, { id, msg, type }]);
    setTimeout(() => setToasts(p => p.filter(t => t.id !== id)), dur);
  }, []);
  const remove = useCallback((id) => setToasts(p => p.filter(t => t.id !== id)), []);
  return { toasts, add, remove };
};

// ─── History Modal ────────────────────────────────────────────────────────────
const HistoryModal = ({ assetCode, history, onClose }) => {
  const records = (history[assetCode] || []).slice().reverse();
  return (
    <div style={mOverlay} onClick={onClose}>
      <div style={{ ...mBox, width:"min(600px,95vw)" }} onClick={e=>e.stopPropagation()}>
        <div style={mHead}>
          <div>
            <div style={mSub}>UPDATE HISTORY</div>
            <div style={mTitle}>{assetCode}</div>
          </div>
          <button onClick={onClose} style={iconBtn}><Ico n="x"/></button>
        </div>
        {records.length === 0
          ? <div style={{ padding:"48px", textAlign:"center", color:"#334155" }}>No changes recorded yet.</div>
          : <div style={{ maxHeight:"460px", overflowY:"auto" }}>
              {records.map((r, i) => (
                <div key={i} style={{ display:"flex", gap:"12px", padding:"14px 20px", borderBottom:"1px solid #0f172a" }}>
                  <div style={{ width:"8px", height:"8px", borderRadius:"50%", background:"#3b82f6", marginTop:"4px", flexShrink:0 }} />
                  <div style={{ flex:1 }}>
                    <div style={{ display:"flex", justifyContent:"space-between", marginBottom:"10px" }}>
                      <span style={{ fontSize:"11px", color:"#94a3b8" }}>{r.ts}</span>
                    </div>
                    <div style={{ display:"grid", gridTemplateColumns:"1fr 1fr", gap:"6px" }}>
                      {Object.entries(r.changes || {}).map(([k, v]) => (
                        <div key={k} style={{ background:"#020817", borderRadius:"6px", padding:"7px 10px", border:"1px solid #1e293b" }}>
                          <div style={{ fontSize:"9px", color:"#475569", letterSpacing:"1px", textTransform:"uppercase", marginBottom:"3px" }}>{k}</div>
                          <span style={{ color:"#f87171", textDecoration:"line-through", marginRight:"8px", fontSize:"12px" }}>{v.old || "—"}</span>
                          <span style={{ color:"#4ade80", fontSize:"12px" }}>{v.new || "—"}</span>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              ))}
            </div>
        }
      </div>
    </div>
  );
};

// ─── Import Modal ─────────────────────────────────────────────────────────────
const ImportModal = ({ onClose, onImport }) => {
  const [rows, setRows] = useState([]);
  const [err, setErr]   = useState("");
  const fileRef = useRef();

  const parseSheet = (wb) => {
    try {
      const ws = wb.Sheets[wb.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(ws, { defval:"" });
      const KEY_MAP = {
        "asset no":"assetNo","asset number":"assetNo",
        "tag no":"tagNo","tag number":"tagNo",
        "asset code":"assetCode","code":"assetCode",
        "description":"description","asset description":"description",
        "brand":"brand","brand name":"brand",
        "model":"model","model name":"model",
        "sl no":"slNo","serial no":"slNo","serial number":"slNo","sl. no":"slNo",
        "cert no":"certNo","certificate no":"certNo","certificate number":"certNo",
        "date of inspection":"dateInspection","inspection date":"dateInspection",
        "next inspection date":"nextInspection","next inspection":"nextInspection",
        "assigned location / user":"location","location":"location","user name":"location","assigned location":"location",
        "tpr no":"tprNo","tpr":"tprNo",
        "status / remark":"status","status":"status","remark":"status",
      };
      const parsed = data.map(row => {
        const obj = emptyRow();
        Object.entries(row).forEach(([h, v]) => {
          const mapped = KEY_MAP[h.toLowerCase().trim()];
          if (mapped) obj[mapped] = String(v).trim();
        });
        return obj;
      }).filter(r => r.assetCode || r.description);
      if (parsed.length === 0) { setErr("No valid rows found. Check column headers match the template."); setRows([]); return; }
      setRows(parsed); setErr("");
    } catch(e) { setErr("Parse failed: " + e.message); setRows([]); }
  };

  const handleFile = (file) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      const wb = XLSX.read(new Uint8Array(e.target.result), { type:"array" });
      parseSheet(wb);
    };
    reader.readAsArrayBuffer(file);
  };

  const handleDrop = (e) => { e.preventDefault(); handleFile(e.dataTransfer.files[0]); };

  return (
    <div style={mOverlay} onClick={onClose}>
      <div style={{ ...mBox, width:"min(680px,95vw)" }} onClick={e=>e.stopPropagation()}>
        <div style={mHead}>
          <div><div style={mSub}>EXCEL IMPORT</div><div style={mTitle}>Import Assets from Excel</div></div>
          <button onClick={onClose} style={iconBtn}><Ico n="x"/></button>
        </div>
        <div style={{ padding:"16px 20px" }}>
          <div style={{ display:"flex", gap:"10px", marginBottom:"14px" }}>
            <button onClick={exportTemplate} style={{ ...btnSec, gap:"6px", display:"flex", alignItems:"center" }}>
              <Ico n="template" size={13}/> Download Template
            </button>
          </div>
          <div
            onDrop={handleDrop} onDragOver={e=>e.preventDefault()}
            onClick={() => fileRef.current?.click()}
            style={{ border:"2px dashed #1e3a5f", borderRadius:"10px", padding:"32px", textAlign:"center",
              color:"#475569", cursor:"pointer", transition:"all .2s",
              background:"#0a1628", marginBottom:"12px" }}>
            <Ico n="upload" size={24}/>
            <div style={{ marginTop:"8px", fontSize:"13px" }}>Drop Excel file here or <span style={{ color:"#60a5fa" }}>click to browse</span></div>
            <div style={{ fontSize:"11px", marginTop:"4px" }}>.xlsx, .xls files</div>
            <input ref={fileRef} type="file" accept=".xlsx,.xls" style={{ display:"none" }}
              onChange={e => handleFile(e.target.files[0])} />
          </div>
          {err && <div style={{ color:"#f87171", fontSize:"12px", marginBottom:"10px" }}>⚠ {err}</div>}
          {rows.length > 0 && (
            <>
              <div style={{ color:"#4ade80", fontSize:"12px", marginBottom:"8px" }}>✓ {rows.length} rows ready to import</div>
              <div style={{ maxHeight:"200px", overflowY:"auto", border:"1px solid #1e293b", borderRadius:"6px", marginBottom:"12px" }}>
                <table style={{ width:"100%", borderCollapse:"collapse", fontSize:"11px" }}>
                  <thead><tr style={{ background:"#0a1628" }}>
                    {["Asset Code","Description","Brand","Model","Status"].map(h=>(
                      <th key={h} style={{ padding:"7px 10px", textAlign:"left", color:"#475569", letterSpacing:"1px" }}>{h}</th>
                    ))}
                  </tr></thead>
                  <tbody>{rows.map((r,i)=>(
                    <tr key={i} style={{ borderTop:"1px solid #1e293b" }}>
                      {[r.assetCode,r.description,r.brand,r.model,r.status].map((v,j)=>(
                        <td key={j} style={{ padding:"6px 10px", color:"#cbd5e1" }}>{v}</td>
                      ))}
                    </tr>
                  ))}</tbody>
                </table>
              </div>
              <button onClick={() => onImport(rows)} style={btnPrimary}>
                <Ico n="upload" size={13}/> Import {rows.length} Items
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  );
};

// ─── Add Item Modal ───────────────────────────────────────────────────────────
const AddModal = ({ onClose, onAdd }) => {
  const [row, setRow] = useState(emptyRow());
  const set = (k) => (e) => setRow(r => ({ ...r, [k]: e.target.value }));
  const FIELDS = [
    ["Asset No","assetNo","text"],["Asset Code*","assetCode","text"],
    ["Description","description","text"],["Brand Name","brand","text"],
    ["Model Name","model","text"],["Sl. No","slNo","text"],
    ["Certificate No","certNo","text"],["Date of Inspection","dateInspection","date"],
    ["Next Inspection Date","nextInspection","date"],["Assigned Location / User","location","text"],
    ["TPR No","tprNo","text"],["Status (store/damaged/username)","status","text"],
  ];
  return (
    <div style={mOverlay} onClick={onClose}>
      <div style={{ ...mBox, width:"min(660px,95vw)" }} onClick={e=>e.stopPropagation()}>
        <div style={mHead}>
          <div><div style={mSub}>NEW ASSET</div><div style={mTitle}>Add Item to Inventory</div></div>
          <button onClick={onClose} style={iconBtn}><Ico n="x"/></button>
        </div>
        <div style={{ padding:"16px 20px 8px", display:"grid", gridTemplateColumns:"1fr 1fr", gap:"12px" }}>
          <div>
            <div style={fLabel}>Tag No</div>
            <input value={row.tagNo} onChange={e => setRow(r=>({...r,tagNo:e.target.value}))} style={iStyle} placeholder="Tag No"/>
          </div>
          {FIELDS.map(([label, key, type]) => (
            <div key={key}>
              <div style={fLabel}>{label}</div>
              <input type={type} value={row[key]} onChange={set(key)} style={iStyle}/>
            </div>
          ))}
        </div>
        <div style={{ padding:"12px 20px 20px", display:"flex", justifyContent:"flex-end", gap:"10px" }}>
          <button onClick={onClose} style={btnSec}>Cancel</button>
          <button onClick={() => { if (!row.assetCode) return; onAdd(row); }} style={btnPrimary}>
            <Ico n="plus" size={13}/> Add Asset
          </button>
        </div>
      </div>
    </div>
  );
};

// ─── Confirm Modal ────────────────────────────────────────────────────────────
const Confirm = ({ title, msg, onOk, onCancel, okLabel="Confirm", okStyle={} }) => (
  <div style={mOverlay}>
    <div style={{ ...mBox, width:"340px", padding:"28px 24px", textAlign:"center" }}>
      <div style={{ fontSize:"32px", marginBottom:"12px" }}>⚠️</div>
      <div style={{ fontSize:"16px", fontWeight:"700", color:"#f1f5f9", marginBottom:"8px" }}>{title}</div>
      <div style={{ fontSize:"13px", color:"#64748b", marginBottom:"24px" }}>{msg}</div>
      <div style={{ display:"flex", gap:"10px", justifyContent:"center" }}>
        <button onClick={onCancel} style={btnSec}>Cancel</button>
        <button onClick={onOk} style={{ ...btnPrimary, ...okStyle }}>{okLabel}</button>
      </div>
    </div>
  </div>
);

// ─── Save Prompt Modal ────────────────────────────────────────────────────────
const SavePrompt = ({ onOk, onCancel }) => (
  <div style={mOverlay}>
    <div style={{ ...mBox, width:"360px", padding:"28px 24px", textAlign:"center" }}>
      <div style={{ fontSize:"36px", marginBottom:"10px" }}>💾</div>
      <div style={{ fontSize:"17px", fontWeight:"700", color:"#f1f5f9", marginBottom:"8px" }}>Update Your Data</div>
      <div style={{ fontSize:"13px", color:"#64748b", marginBottom:"6px" }}>Click <b style={{color:"#4ade80"}}>Save & Sync</b> to save your changes.</div>
      <div style={{ fontSize:"11px", color:"#475569", marginBottom:"24px" }}>This will update the record and sync to the cloud instantly.</div>
      <div style={{ display:"flex", gap:"10px", justifyContent:"center" }}>
        <button onClick={onCancel} style={btnSec}>Discard</button>
        <button onClick={onOk} style={{ ...btnPrimary, background:"#15803d", borderColor:"#16a34a" }}>
          <Ico n="cloud" size={13}/> Save &amp; Sync
        </button>
      </div>
    </div>
  </div>
);

// ─── Toolbar Button ───────────────────────────────────────────────────────────
const TBtn = ({ icon, label, onClick, color, title }) => (
  <button onClick={onClick} title={title || label}
    style={{ display:"flex", alignItems:"center", gap:"6px",
      padding:"8px 13px", borderRadius:"8px",
      background: color || "#0f2240",
      color: "#e2e8f0",
      border:`1px solid ${color ? color+"99" : "#1e3a5f"}`,
      cursor:"pointer", fontSize:"12px", fontWeight:"600",
      letterSpacing:"0.3px", whiteSpace:"nowrap",
      transition:"filter .15s",
    }}
    onMouseEnter={e => e.currentTarget.style.filter="brightness(1.3)"}
    onMouseLeave={e => e.currentTarget.style.filter="brightness(1)"}
  >
    <Ico n={icon} size={13}/> {label}
  </button>
);

// ─── Main App ─────────────────────────────────────────────────────────────────
export default function AssetMaster() {
  const [assets,  setAssetsState] = useState([]);
  const [history, setHistoryState]= useState({});
  const [loading, setLoading]     = useState(true);
  const [syncStatus, setSyncStatus]=useState("idle"); // idle | syncing | synced | error
  const [editingId,  setEditingId] = useState(null);
  const [editBuf,    setEditBuf]   = useState({});
  const [search,     setSearch]    = useState("");
  const [tab,        setTab]       = useState("all");
  const [histModal,  setHistModal] = useState(null);
  const [importModal,setImportModal]=useState(false);
  const [addModal,   setAddModal]  = useState(false);
  const [savePrompt, setSavePrompt]= useState(null);
  const [clearConfirm,setClearConfirm]=useState(false);
  const [exportMenu, setExportMenu]= useState(false);
  const exportRef = useRef();
  const { toasts, add: toast, remove: removeToast } = useToast();

  // ── Close export dropdown on outside click
  useEffect(() => {
    const h = (e) => { if (exportRef.current && !exportRef.current.contains(e.target)) setExportMenu(false); };
    document.addEventListener("mousedown", h);
    return () => document.removeEventListener("mousedown", h);
  }, []);

  // ── Load data: Firebase first, fallback to localStorage
  useEffect(() => {
    const init = async () => {
      setLoading(true);
      const data = await fb.get("assets");
      if (data && typeof data === "object") {
        const arr = Object.values(data);
        setAssetsState(arr);
        local.save(arr, history);
        setSyncStatus("synced");
      } else {
        // Fallback to localStorage or sample data
        const cached = local.assets();
        if (cached && cached.length > 0) {
          setAssetsState(cached);
        } else {
          setAssetsState(SAMPLE_DATA);
          // Push sample data to Firebase
          const obj = {};
          SAMPLE_DATA.forEach(a => { obj[a.id] = a; });
          await fb.set("assets", obj);
          toast("Sample data loaded. Firebase synced!", "sync");
        }
      }
      const hist = await fb.get("history");
      if (hist) setHistoryState(hist);
      setLoading(false);
    };
    init();
  }, []);

  // ── Firebase SSE real-time listener
  useEffect(() => {
    const unsub = fb.listen("assets", (data) => {
      if (!data) return;
      const arr = Object.values(data);
      setAssetsState(arr);
      setSyncStatus("synced");
    });
    const unsubH = fb.listen("history", (data) => {
      if (data) setHistoryState(data);
    });
    return () => { unsub(); unsubH(); };
  }, []);

  // ── Cross-tab sync
  useEffect(() => {
    let bc2;
    try {
      bc2 = new BroadcastChannel("ams_sync");
      bc2.onmessage = () => { setAssetsState(local.assets() || []); };
    } catch {}
    return () => { try { bc2?.close(); } catch {} };
  }, []);

  // ── Save assets to Firebase + localStorage
  const persistAssets = useCallback(async (arr, hist = null) => {
    setSyncStatus("syncing");
    local.save(arr, hist !== null ? hist : history);
    // Convert array to object keyed by id for Firebase
    const obj = {};
    arr.forEach(a => { obj[a.id] = a; });
    const ok = await fb.set("assets", obj);
    if (ok) {
      setSyncStatus("synced");
    } else {
      setSyncStatus("error");
      toast("Cloud sync failed. Data saved locally.", "error");
    }
    return ok;
  }, [history]);

  const persistHistory = useCallback(async (hist) => {
    setHistoryState(hist);
    localStorage.setItem(HIST_KEY, JSON.stringify(hist));
    await fb.set("history", hist);
  }, []);

  // ── Edit row
  const startEdit = (id) => {
    const row = assets.find(a => a.id === id);
    setEditBuf({ ...row });
    setEditingId(id);
  };
  const cancelEdit = () => { setEditingId(null); setEditBuf({}); };
  const requestSave = () => setSavePrompt(true);

  const confirmSave = async () => {
    const id = editingId;
    const buf = { ...editBuf };
    const old = assets.find(a => a.id === id);
    const changes = {};
    Object.keys(buf).forEach(k => {
      if (k === "id") return;
      if (String(buf[k]) !== String(old[k])) changes[k] = { old: old[k] || "", new: buf[k] || "" };
    });
    const newAssets = assets.map(a => a.id === id ? buf : a);
    setAssetsState(newAssets);
    setEditingId(null);
    setEditBuf({});
    setSavePrompt(null);
    if (Object.keys(changes).length > 0) {
      const record = { ts: new Date().toLocaleString(), changes };
      const newHist = { ...history, [buf.assetCode]: [...(history[buf.assetCode] || []), record] };
      await persistHistory(newHist);
    }
    await persistAssets(newAssets);
    toast("Asset updated & synced to cloud ☁️", "sync");
  };

  // ── Add new
  const handleAdd = async (row) => {
    const newAssets = [...assets, row];
    setAssetsState(newAssets);
    setAddModal(false);
    await persistAssets(newAssets);
    toast("Asset added & synced!", "success");
  };

  // ── Import
  const handleImport = async (rows) => {
    const newAssets = [...assets, ...rows];
    setAssetsState(newAssets);
    setImportModal(false);
    await persistAssets(newAssets);
    toast(`${rows.length} items imported & synced ☁️`, "sync");
  };

  // ── Clear all
  const handleClear = async () => {
    setAssetsState([]);
    setHistoryState({});
    setClearConfirm(false);
    local.save([], {});
    await fb.set("assets", {});
    await fb.set("history", {});
    toast("All data cleared.", "info");
  };

  // ── Delete single row
  const deleteRow = async (id) => {
    const newAssets = assets.filter(a => a.id !== id);
    setAssetsState(newAssets);
    await persistAssets(newAssets);
    toast("Asset deleted.", "info");
  };

  // ── Stats
  const stats = {
    total:   assets.length,
    store:   assets.filter(a => getStatusCat(a.status) === "store").length,
    inUse:   assets.filter(a => getStatusCat(a.status) === "in-use").length,
    damaged: assets.filter(a => getStatusCat(a.status) === "damaged").length,
  };

  // ── Filtered
  const filtered = assets.filter(a => {
    const cat = getStatusCat(a.status);
    if (tab !== "all" && cat !== tab) return false;
    if (!search) return true;
    const q = search.toLowerCase();
    return Object.values(a).some(v => String(v).toLowerCase().includes(q));
  });

  // ── Sync status indicator
  const SyncDot = () => {
    const MAP = {
      idle:    { color:"#475569", label:"Idle" },
      syncing: { color:"#facc15", label:"Syncing…" },
      synced:  { color:"#4ade80", label:"Synced" },
      error:   { color:"#f87171", label:"Sync Error" },
    };
    const s = MAP[syncStatus];
    return (
      <div style={{ display:"flex", alignItems:"center", gap:"6px", fontSize:"11px", color:s.color }}>
        <span style={{ width:"7px", height:"7px", borderRadius:"50%", background:s.color,
          boxShadow: syncStatus==="synced" ? `0 0 6px ${s.color}` : "none",
          animation: syncStatus==="syncing" ? "pulse 1s infinite" : "none" }} />
        {s.label}
      </div>
    );
  };

  if (loading) return (
    <div style={{ minHeight:"100vh", background:"#020817", display:"flex", alignItems:"center", justifyContent:"center", flexDirection:"column", gap:"16px" }}>
      <div style={{ fontSize:"28px", color:"#3b82f6" }}>▣</div>
      <div style={{ color:"#64748b", fontSize:"13px", letterSpacing:"2px" }}>LOADING ASSET DATA…</div>
    </div>
  );

  return (
    <div style={{ minHeight:"100vh", background:"#020817", color:"#e2e8f0",
      fontFamily:"'DM Sans','Segoe UI',sans-serif", position:"relative" }}>
      {/* CSS animations */}
      <style>{`
        @keyframes slideIn { from { opacity:0; transform:translateX(20px) } to { opacity:1; transform:none } }
        @keyframes pulse { 0%,100%{opacity:1} 50%{opacity:.4} }
        tr.asset-row:hover td { background: rgba(30,58,138,0.1) !important; }
        input[type=date]::-webkit-calendar-picker-indicator { filter: invert(0.6); }
        ::-webkit-scrollbar { width:6px; height:6px; }
        ::-webkit-scrollbar-track { background:#0a1628; }
        ::-webkit-scrollbar-thumb { background:#1e3a5f; border-radius:3px; }
      `}</style>

      {/* BG grid */}
      <div style={{ position:"fixed", inset:0, zIndex:0, backgroundImage:"linear-gradient(#1e293b22 1px,transparent 1px),linear-gradient(90deg,#1e293b22 1px,transparent 1px)", backgroundSize:"44px 44px", pointerEvents:"none" }} />

      {/* ── HEADER */}
      <header style={{ position:"relative", zIndex:10, display:"flex", justifyContent:"space-between", alignItems:"center",
        padding:"14px 24px", borderBottom:"1px solid #0f2240",
        background:"linear-gradient(180deg,#0a1628 0%,#020817 100%)" }}>
        <div style={{ display:"flex", alignItems:"center", gap:"14px" }}>
          <div style={{ fontSize:"26px", color:"#3b82f6" }}>▣</div>
          <div>
            <div style={{ fontSize:"17px", fontWeight:"800", color:"#f1f5f9", letterSpacing:"3px" }}>ASSET MASTER</div>
            <div style={{ fontSize:"10px", color:"#334155", letterSpacing:"2px" }}>INVENTORY MANAGEMENT SYSTEM</div>
          </div>
        </div>
        <div style={{ display:"flex", alignItems:"center", gap:"16px" }}>
          <SyncDot />
          <div style={{ display:"flex", gap:"6px" }}>
            {[
              { label:"TOTAL",    val:stats.total,   c:"#94a3b8" },
              { label:"IN USE",   val:stats.inUse,   c:"#60a5fa" },
              { label:"STORE",    val:stats.store,   c:"#4ade80" },
              { label:"DAMAGED",  val:stats.damaged, c:"#f87171" },
            ].map(s=>(
              <div key={s.label} style={{ background:"#0a1628", border:"1px solid #1e293b", borderRadius:"8px",
                padding:"6px 14px", textAlign:"center", minWidth:"58px" }}>
                <div style={{ fontSize:"18px", fontWeight:"800", color:s.c }}>{s.val}</div>
                <div style={{ fontSize:"8px", color:"#334155", letterSpacing:"1.5px" }}>{s.label}</div>
              </div>
            ))}
          </div>
        </div>
      </header>

      {/* ── TOOLBAR */}
      <div style={{ position:"relative", zIndex:10, display:"flex", alignItems:"center",
        justifyContent:"space-between", padding:"10px 24px", gap:"10px",
        background:"#020817", borderBottom:"1px solid #0f2240", flexWrap:"wrap" }}>

        {/* Left: action buttons */}
        <div style={{ display:"flex", gap:"6px", flexWrap:"wrap", alignItems:"center" }}>
          <TBtn icon="plus"    label="Add Item"        onClick={() => setAddModal(true)}    color="#1d4ed8" />
          <TBtn icon="upload"  label="Import Excel"    onClick={() => setImportModal(true)} color="#0f4c81" />

          {/* Export dropdown */}
          <div ref={exportRef} style={{ position:"relative" }}>
            <TBtn icon="download" label="Export ▾" onClick={() => setExportMenu(v=>!v)} color="#065f46" />
            {exportMenu && (
              <div style={{ position:"absolute", top:"calc(100% + 4px)", left:0, background:"#0a1628",
                border:"1px solid #1e3a5f", borderRadius:"8px", minWidth:"210px", zIndex:100,
                boxShadow:"0 8px 32px rgba(0,0,0,.6)", overflow:"hidden" }}>
                {[
                  { icon:"excel",    label:"Export All to Excel",       action:() => exportToExcel(assets, "All_Assets") },
                  { icon:"filter",   label:"Export Filtered View",      action:() => exportToExcel(filtered, `Assets_${tab}`) },
                  { icon:"excel",    label:"Export In-Use Items",       action:() => exportToExcel(assets.filter(a=>getStatusCat(a.status)==="in-use"),"In_Use_Assets") },
                  { icon:"excel",    label:"Export Store Items",        action:() => exportToExcel(assets.filter(a=>getStatusCat(a.status)==="store"),"Store_Assets") },
                  { icon:"excel",    label:"Export Damaged Items",      action:() => exportToExcel(assets.filter(a=>getStatusCat(a.status)==="damaged"),"Damaged_Assets") },
                  { icon:"template", label:"Download Blank Template",   action:exportTemplate },
                ].map(item => (
                  <button key={item.label} onClick={() => { item.action(); setExportMenu(false); }}
                    style={{ display:"flex", alignItems:"center", gap:"10px", width:"100%",
                      padding:"10px 14px", background:"none", border:"none", color:"#cbd5e1",
                      cursor:"pointer", fontSize:"12px", textAlign:"left", transition:"background .1s" }}
                    onMouseEnter={e=>e.currentTarget.style.background="#0f2240"}
                    onMouseLeave={e=>e.currentTarget.style.background="none"}>
                    <Ico n={item.icon} size={13}/> {item.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <TBtn icon="template" label="Get Template"  onClick={exportTemplate}          color="#3b1f6b" />
          <TBtn icon="refresh"  label="Refresh Sync"  onClick={async () => {
            setSyncStatus("syncing");
            const data = await fb.get("assets");
            if (data) { setAssetsState(Object.values(data)); setSyncStatus("synced"); toast("Data refreshed from cloud.", "sync"); }
            else { setSyncStatus("error"); toast("Could not reach cloud.", "error"); }
          }} color="#1a3040" />
          <TBtn icon="trash"    label="Clear All"     onClick={() => setClearConfirm(true)} color="#3d1111" />
        </div>

        {/* Right: search */}
        <div style={{ display:"flex", alignItems:"center", gap:"8px",
          background:"#0a1628", border:"1px solid #1e3a5f", borderRadius:"8px",
          padding:"7px 12px", minWidth:"240px" }}>
          <span style={{ color:"#334155" }}><Ico n="search" size={14}/></span>
          <input value={search} onChange={e=>setSearch(e.target.value)}
            placeholder="Search all fields…"
            style={{ background:"none", border:"none", outline:"none", color:"#e2e8f0", fontSize:"13px", flex:1 }}/>
          {search && <button onClick={()=>setSearch("")} style={{ background:"none",border:"none",color:"#475569",cursor:"pointer",padding:0 }}><Ico n="x" size={12}/></button>}
        </div>
      </div>

      {/* ── TABS */}
      <div style={{ position:"relative", zIndex:10, display:"flex", padding:"0 24px",
        borderBottom:"1px solid #0f2240", background:"#020817", overflowX:"auto" }}>
        {[
          { key:"all",     label:"All Assets",       count:stats.total,   activeC:"#60a5fa" },
          { key:"in-use",  label:"Currently In Use", count:stats.inUse,   activeC:"#60a5fa" },
          { key:"store",   label:"Store Available",  count:stats.store,   activeC:"#4ade80" },
          { key:"damaged", label:"Damaged Items",    count:stats.damaged, activeC:"#f87171" },
        ].map(t => (
          <button key={t.key} onClick={()=>setTab(t.key)}
            style={{ padding:"11px 16px", background:"none", border:"none",
              borderBottom: tab===t.key ? `2px solid ${t.activeC}` : "2px solid transparent",
              color: tab===t.key ? t.activeC : "#475569",
              cursor:"pointer", fontSize:"12px", fontWeight:"700",
              letterSpacing:"0.4px", display:"flex", alignItems:"center", gap:"7px",
              whiteSpace:"nowrap", transition:"color .15s" }}>
            {t.label}
            <span style={{ background: tab===t.key ? t.activeC+"33" : "#1e293b",
              color: tab===t.key ? t.activeC : "#475569",
              borderRadius:"20px", padding:"1px 7px", fontSize:"10px" }}>{t.count}</span>
          </button>
        ))}
        <div style={{ marginLeft:"auto", display:"flex", alignItems:"center", paddingRight:"4px", color:"#334155", fontSize:"11px" }}>
          {filtered.length} result{filtered.length!==1?"s":""}
        </div>
      </div>

      {/* ── TABLE */}
      <div style={{ position:"relative", zIndex:5, overflowX:"auto", padding:"0 24px 40px" }}>
        <table style={{ width:"100%", borderCollapse:"collapse", minWidth:"1500px" }}>
          <thead>
            <tr style={{ background:"#080f1e", borderBottom:"2px solid #0f2240" }}>
              {["#","Asset No","Tag No","Asset Code","Description","Brand","Model","Sl. No","Cert. No","Date Insp.","Next Insp.","Location / User","TPR No","Due Days","Status / Remark","Actions"].map(h=>(
                <th key={h} style={{ padding:"10px 12px", textAlign:"left", fontSize:"9px",
                  color:"#334155", letterSpacing:"1.5px", fontWeight:"800", textTransform:"uppercase", whiteSpace:"nowrap" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {filtered.length === 0 && (
              <tr><td colSpan={16} style={{ padding:"60px", textAlign:"center", color:"#1e3a5f" }}>
                {search ? `No results for "${search}"` : "No assets yet. Add your first item."}
              </td></tr>
            )}
            {filtered.map((row, idx) => {
              const isEditing = editingId === row.id;
              const buf = isEditing ? editBuf : row;
              const cat = getStatusCat(row.status);
              const setFE = f => e => setEditBuf(b=>({...b,[f]:e.target.value}));
              return (
                <tr key={row.id} className="asset-row"
                  style={{ borderBottom:"1px solid #080f1e", transition:"background .12s",
                    background: isEditing ? "#0a1e3d" : "transparent",
                    outline: isEditing ? "1px solid #1d4ed8" : "none",
                    borderLeft: cat==="damaged" ? "3px solid #ef4444" : cat==="in-use" ? "3px solid #3b82f6" : "3px solid transparent" }}>
                  <td style={{ ...td, color:"#1e3a5f", fontSize:"11px", fontFamily:"monospace" }}>{idx+1}</td>

                  <td style={td}>{isEditing
                    ? <input value={buf.assetNo} onChange={setFE("assetNo")} style={iStyle}/>
                    : <span style={{ fontFamily:"monospace", fontSize:"11px", color:"#475569" }}>{row.assetNo}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <TagInput value={buf.tagNo} onChange={v=>setEditBuf(b=>({...b,tagNo:v}))} style={{ minWidth:"105px" }}/>
                    : <span style={{ fontSize:"12px", color:"#94a3b8" }}>{row.tagNo}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input value={buf.assetCode} onChange={setFE("assetCode")} style={{ ...iStyle, minWidth:"100px" }}/>
                    : <button onClick={()=>setHistModal(row.assetCode)}
                        style={{ background:"none",border:"none",cursor:"pointer",color:"#60a5fa",
                          fontSize:"11px",fontFamily:"monospace",textDecoration:"underline dotted",padding:0 }}>
                        {row.assetCode}
                      </button>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input value={buf.description} onChange={setFE("description")} style={{ ...iStyle, minWidth:"150px" }}/>
                    : <span style={{ color:"#e2e8f0", fontSize:"12px" }}>{row.description}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input value={buf.brand} onChange={setFE("brand")} style={iStyle}/>
                    : <span style={{ color:"#94a3b8", fontSize:"12px" }}>{row.brand}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input value={buf.model} onChange={setFE("model")} style={iStyle}/>
                    : <span style={{ color:"#94a3b8", fontSize:"12px" }}>{row.model}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input value={buf.slNo} onChange={setFE("slNo")} style={{ ...iStyle, fontFamily:"monospace" }}/>
                    : <span style={{ fontFamily:"monospace", fontSize:"11px", color:"#475569" }}>{row.slNo}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input value={buf.certNo} onChange={setFE("certNo")} style={iStyle}/>
                    : <span style={{ fontSize:"11px", color:"#475569" }}>{row.certNo}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input type="date" value={buf.dateInspection} onChange={setFE("dateInspection")} style={iStyle}/>
                    : <span style={{ fontSize:"11px", color:"#475569" }}>{row.dateInspection}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input type="date" value={buf.nextInspection} onChange={setFE("nextInspection")} style={iStyle}/>
                    : <span style={{ fontSize:"11px", color:"#475569" }}>{row.nextInspection}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input value={buf.location} onChange={setFE("location")} style={{ ...iStyle, minWidth:"130px" }}/>
                    : <span style={{ fontSize:"12px", color:"#94a3b8" }}>{row.location}</span>}
                  </td>
                  <td style={td}>{isEditing
                    ? <input value={buf.tprNo} onChange={setFE("tprNo")} style={{ ...iStyle, fontFamily:"monospace" }}/>
                    : <span style={{ fontFamily:"monospace", fontSize:"11px", color:"#475569" }}>{row.tprNo}</span>}
                  </td>
                  <td style={td}><DueBadge next={row.nextInspection}/></td>
                  <td style={td}>{isEditing
                    ? <input value={buf.status} onChange={setFE("status")} placeholder="store / damaged / name"
                        style={{ ...iStyle, minWidth:"140px" }}/>
                    : <StatusBadge status={row.status}/>}
                  </td>
                  <td style={{ ...td, whiteSpace:"nowrap" }}>
                    {isEditing ? (
                      <div style={{ display:"flex", gap:"4px" }}>
                        <button onClick={requestSave} title="Save"
                          style={{ padding:"5px 9px", borderRadius:"6px", background:"#052e16", color:"#4ade80",
                            border:"1px solid #15803d", cursor:"pointer", display:"flex", alignItems:"center", gap:"4px", fontSize:"11px" }}>
                          <Ico n="save" size={12}/> Save
                        </button>
                        <button onClick={cancelEdit} title="Cancel"
                          style={{ padding:"5px 8px", borderRadius:"6px", background:"#1c1c1c", color:"#94a3b8",
                            border:"1px solid #334155", cursor:"pointer", display:"flex", alignItems:"center" }}>
                          <Ico n="x" size={12}/>
                        </button>
                      </div>
                    ) : (
                      <div style={{ display:"flex", gap:"4px" }}>
                        <button onClick={() => startEdit(row.id)}
                          style={{ padding:"5px 9px", borderRadius:"6px", background:"#0f2240", color:"#60a5fa",
                            border:"1px solid #1e3a5f", cursor:"pointer", display:"flex", alignItems:"center", gap:"4px", fontSize:"11px" }}>
                          <Ico n="edit" size={12}/> Update
                        </button>
                        <button onClick={() => deleteRow(row.id)} title="Delete"
                          style={{ padding:"5px 7px", borderRadius:"6px", background:"#200a0a", color:"#f87171",
                            border:"1px solid #3d1111", cursor:"pointer", display:"flex", alignItems:"center" }}>
                          <Ico n="trash" size={12}/>
                        </button>
                      </div>
                    )}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      {/* ── MODALS */}
      {savePrompt     && <SavePrompt onOk={confirmSave} onCancel={() => { setSavePrompt(false); cancelEdit(); }} />}
      {clearConfirm   && <Confirm title="Clear All Data?" msg="This permanently deletes all assets and history. Cannot be undone."
        okLabel="Delete All" okStyle={{ background:"#7f1d1d", color:"#f87171", borderColor:"#dc2626" }}
        onOk={handleClear} onCancel={() => setClearConfirm(false)} />}
      {addModal       && <AddModal onClose={() => setAddModal(false)} onAdd={handleAdd} />}
      {importModal    && <ImportModal onClose={() => setImportModal(false)} onImport={handleImport} />}
      {histModal      && <HistoryModal assetCode={histModal} history={history} onClose={() => setHistModal(null)} />}

      {/* ── TOAST */}
      <Toast toasts={toasts} remove={removeToast} />
    </div>
  );
}

// ─── Shared style objects ─────────────────────────────────────────────────────
const btnPrimary = {
  display:"flex", alignItems:"center", gap:"6px",
  padding:"8px 14px", borderRadius:"8px",
  background:"#1d4ed8", color:"#fff",
  border:"1px solid #2563eb", cursor:"pointer",
  fontSize:"12px", fontWeight:"600",
};
const btnSec = {
  display:"flex", alignItems:"center", gap:"6px",
  padding:"8px 14px", borderRadius:"8px",
  background:"#0f172a", color:"#94a3b8",
  border:"1px solid #1e293b", cursor:"pointer",
  fontSize:"12px", fontWeight:"600",
};
const mOverlay = {
  position:"fixed", inset:0, background:"rgba(2,8,23,.88)",
  backdropFilter:"blur(4px)", zIndex:1000,
  display:"flex", alignItems:"center", justifyContent:"center",
};
const mBox = {
  background:"#0a1628", border:"1px solid #1e3a5f",
  borderRadius:"14px", boxShadow:"0 24px 64px rgba(0,0,0,.8)",
  maxHeight:"90vh", overflowY:"auto",
};
const mHead = {
  display:"flex", justifyContent:"space-between", alignItems:"flex-start",
  padding:"18px 20px 12px", borderBottom:"1px solid #0f2240",
};
const mSub   = { fontSize:"10px", color:"#334155", letterSpacing:"2px", marginBottom:"3px" };
const mTitle = { fontSize:"16px", fontWeight:"700", color:"#f1f5f9" };
const iconBtn = {
  background:"#0f172a", border:"1px solid #1e293b", borderRadius:"6px",
  color:"#475569", cursor:"pointer", padding:"6px", display:"flex",
};
const fLabel = { fontSize:"10px", color:"#475569", letterSpacing:"1px", marginBottom:"4px", textTransform:"uppercase" };
const td = { padding:"8px 12px", verticalAlign:"middle" };
