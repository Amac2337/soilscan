import { useState, useEffect, useRef } from "react";

// ─── Shared seed data ────────────────────────────────────────────────────────
const DEPTHS = [0, 5, 10, 15, 20, 25, 30, 40, 50, 60, 70, 80, 90, 100, 120, 150];
const DEFAULT_TEST_TYPES = [
  { name: "Standard", from: 0, to: 10 },
  { name: "Deep N", from: 0, to: 60 },
  { name: "Surface", from: 0, to: 5 },
  { name: "Sub-surface", from: 10, to: 30 },
];
const FARM_DATA = {
  farmers: ["Adams, Bruce", "Chen, Sarah", "Kowalski, Jan", "Murphy, Pat", "Nguyen, Lan"],
  farms: {
    "Adams, Bruce": ["Highvale Station", "Riverrun East"],
    "Chen, Sarah": ["Greenfield", "Dry Creek Flat"],
    "Kowalski, Jan": ["North Block", "South Block"],
    "Murphy, Pat": ["Murphys Run"],
    "Nguyen, Lan": ["Golden Flats"],
  },
  paddocks: {
    "Highvale Station": ["Homestead", "Back 40", "Creek Flat", "Hill Block"],
    "Riverrun East": ["East 1", "East 2"],
    "Greenfield": ["A-Block", "B-Block", "Irrigation"],
    "Dry Creek Flat": ["Lower", "Upper"],
    "North Block": ["NB-1", "NB-2", "NB-3"],
    "South Block": ["SB-Main"],
    "Murphys Run": ["Front", "Middle", "Back"],
    "Golden Flats": ["GF-North", "GF-South"],
  },
};

// seed some demo samples so Admin has something to show
const DEMO_SAMPLES = [
  { barcode: "SS-2024-00481", po: "PO-2024-0001", farmer: "Adams, Bruce", farm: "Highvale Station", paddock: "Back 40", testType: "Deep N", depthFrom: 0, depthTo: 60, depthLabel: "0–60 cm", gps: "-33.86851, 151.20929", notes: "", timestamp: "2024-11-01T08:12:00.000Z", displayTime: "08:12 · 1 Nov", dateSampled: "2024-11-01", sentToLab: "2024-11-03", invoiced: true, invoiceNum: "INV-001" },
  { barcode: "SS-2024-00482", po: "PO-2024-0001", farmer: "Adams, Bruce", farm: "Highvale Station", paddock: "Creek Flat", testType: "Standard", depthFrom: 0, depthTo: 10, depthLabel: "0–10 cm", gps: "-33.86900, 151.20950", notes: "Some compaction", timestamp: "2024-11-01T08:35:00.000Z", displayTime: "08:35 · 1 Nov", dateSampled: "2024-11-01", sentToLab: "2024-11-03", invoiced: true, invoiceNum: "INV-001" },
  { barcode: "SS-2024-00483", po: "PO-2024-0001", farmer: "Chen, Sarah", farm: "Greenfield", paddock: "A-Block", testType: "Deep N", depthFrom: 0, depthTo: 60, depthLabel: "0–60 cm", gps: "-33.87000, 151.21000", notes: "", timestamp: "2024-11-02T09:00:00.000Z", displayTime: "09:00 · 2 Nov", dateSampled: "2024-11-02", sentToLab: "2024-11-04", invoiced: false, invoiceNum: "" },
  { barcode: "SS-2024-00484", po: "PO-2024-0002", farmer: "Murphy, Pat", farm: "Murphys Run", paddock: "Front", testType: "Standard", depthFrom: 0, depthTo: 10, depthLabel: "0–10 cm", gps: "-33.88000, 151.22000", notes: "", timestamp: "2024-11-05T10:00:00.000Z", displayTime: "10:00 · 5 Nov", dateSampled: "2024-11-05", sentToLab: "", invoiced: false, invoiceNum: "" },
  { barcode: "SS-2024-00485", po: "PO-2024-0002", farmer: "Murphy, Pat", farm: "Murphys Run", paddock: "Back", testType: "Sub-surface", depthFrom: 10, depthTo: 30, depthLabel: "10–30 cm", gps: "-33.88100, 151.22100", notes: "Dark colour", timestamp: "2024-11-05T10:25:00.000Z", displayTime: "10:25 · 5 Nov", dateSampled: "2024-11-05", sentToLab: "", invoiced: false, invoiceNum: "" },
];

// ─── Excel export using SheetJS ───────────────────────────────────────────────
function exportToExcel(samples) {
  // dynamically load SheetJS from CDN if not present
  if (!window.XLSX) {
    const s = document.createElement("script");
    s.src = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";
    s.onload = () => doExport(samples);
    document.head.appendChild(s);
  } else {
    doExport(samples);
  }
}

function doExport(samples) {
  const XLSX = window.XLSX;
  const wb = XLSX.utils.book_new();

  // ── Sheet 1: All samples ──
  const sampleRows = samples.map(s => ({
    "PO Number": s.po,
    "Barcode": s.barcode,
    "Farmer": s.farmer,
    "Farm": s.farm,
    "Paddock": s.paddock,
    "Test Type": s.testType,
    "Depth From (cm)": s.depthFrom,
    "Depth To (cm)": s.depthTo,
    "GPS": s.gps,
    "Date Sampled": s.dateSampled || "",
    "Sent to Lab": s.sentToLab || "",
    "Invoice #": s.invoiceNum || "",
    "Invoiced": s.invoiced ? "Yes" : "No",
    "Timestamp": s.timestamp,
    "Notes": s.notes || "",
  }));
  const ws1 = XLSX.utils.json_to_sheet(sampleRows);
  ws1["!cols"] = [14,16,18,18,14,14,14,12,22,14,12,12,10,22,30].map(w => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, ws1, "All Samples");

  // ── Sheet 2: Client breakdown ──
  const clientMap = {};
  samples.forEach(s => {
    const key = s.farmer;
    if (!clientMap[key]) clientMap[key] = { farmer: s.farmer, farms: {}, total: 0 };
    if (!clientMap[key].farms[s.farm]) clientMap[key].farms[s.farm] = 0;
    clientMap[key].farms[s.farm]++;
    clientMap[key].total++;
  });
  const breakdownRows = [];
  Object.values(clientMap).forEach(c => {
    Object.entries(c.farms).forEach(([farm, count]) => {
      breakdownRows.push({ "Farmer": c.farmer, "Farm": farm, "Number of Tests": count });
    });
    breakdownRows.push({ "Farmer": "", "Farm": "TOTAL", "Number of Tests": c.total });
    breakdownRows.push({ "Farmer": "", "Farm": "", "Number of Tests": "" });
  });
  const ws2 = XLSX.utils.json_to_sheet(breakdownRows);
  ws2["!cols"] = [20, 20, 16].map(w => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, ws2, "Client Breakdown");

  // ── Sheet 3: Invoice summary ──
  const invoiceRows = samples
    .filter(s => s.invoiceNum)
    .reduce((acc, s) => {
      const existing = acc.find(r => r["Invoice #"] === s.invoiceNum);
      if (existing) { existing["Tests"]+= 1; }
      else acc.push({ "Invoice #": s.invoiceNum, "PO Number": s.po, "Farmer": s.farmer, "Tests": 1, "Invoiced": s.invoiced ? "Yes" : "No" });
      return acc;
    }, []);
  const ws3 = XLSX.utils.json_to_sheet(invoiceRows.length ? invoiceRows : [{ "Invoice #": "No invoices yet", "PO Number": "", "Farmer": "", "Tests": "", "Invoiced": "" }]);
  ws3["!cols"] = [12, 16, 20, 10, 10].map(w => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, ws3, "Invoice Summary");

  // ── Sheet 4: PO summary ──
  const poMap = {};
  samples.forEach(s => {
    if (!poMap[s.po]) poMap[s.po] = { po: s.po, tests: 0, farmers: new Set(), dateSampled: s.dateSampled, sentToLab: s.sentToLab };
    poMap[s.po].tests++;
    poMap[s.po].farmers.add(s.farmer);
    if (s.sentToLab && (!poMap[s.po].sentToLab || s.sentToLab > poMap[s.po].sentToLab)) poMap[s.po].sentToLab = s.sentToLab;
  });
  const poRows = Object.values(poMap).map(p => ({
    "PO Number": p.po,
    "Total Tests": p.tests,
    "Farmers": [...p.farmers].join(", "),
    "Date Sampled": p.dateSampled || "",
    "Sent to Lab": p.sentToLab || "",
  }));
  const ws4 = XLSX.utils.json_to_sheet(poRows);
  ws4["!cols"] = [16, 12, 30, 14, 12].map(w => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, ws4, "PO Summary");

  XLSX.writeFile(wb, `SoilScan-Export-${new Date().toISOString().slice(0, 10)}.xlsx`);
}

// ─── Shared modal ─────────────────────────────────────────────────────────────
function Modal({ open, onClose, title, children }) {
  if (!open) return null;
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", zIndex: 200, display: "flex", alignItems: "flex-end", justifyContent: "center" }} onClick={e => e.target === e.currentTarget && onClose()}>
      <div style={{ background: "var(--color-background-primary)", borderRadius: "16px 16px 0 0", width: "100%", maxWidth: 420, padding: "16px 20px 36px", borderTop: "0.5px solid var(--color-border-tertiary)" }}>
        <div style={{ width: 36, height: 4, background: "var(--color-border-secondary)", borderRadius: 2, margin: "0 auto 16px" }} />
        <div style={{ fontSize: 17, fontWeight: 500, color: "var(--color-text-primary)", marginBottom: 14 }}>{title}</div>
        {children}
      </div>
    </div>
  );
}

function Btn({ children, onClick, variant = "ghost", style = {} }) {
  const base = { fontFamily: "inherit", fontSize: 14, fontWeight: 500, borderRadius: 10, padding: "11px 16px", cursor: "pointer", border: "0.5px solid var(--color-border-tertiary)", display: "flex", alignItems: "center", justifyContent: "center", gap: 8, transition: "opacity .12s", ...style };
  const variants = {
    ghost: { background: "var(--color-background-primary)", color: "var(--color-text-primary)" },
    primary: { background: "#5C4409", border: "none", color: "#fff" },
    blue: { background: "#0C447C", border: "none", color: "#fff" },
    danger: { background: "var(--color-background-danger)", border: "0.5px solid var(--color-border-danger)", color: "var(--color-text-danger)" },
    success: { background: "#EAF3DE", border: "0.5px solid #C0DD97", color: "#27500A" },
  };
  return <button style={{ ...base, ...variants[variant] }} onClick={onClick}>{children}</button>;
}

function Input({ value, onChange, placeholder, style = {}, type = "text" }) {
  return <input type={type} value={value} onChange={e => onChange(e.target.value)} placeholder={placeholder}
    style={{ width: "100%", padding: "11px 14px", borderRadius: 10, border: "0.5px solid var(--color-border-tertiary)", fontSize: 15, fontFamily: "inherit", color: "var(--color-text-primary)", background: "var(--color-background-primary)", outline: "none", boxSizing: "border-box", ...style }} />;
}

function FieldRow({ icon, label, value, placeholder, onClick }) {
  return (
    <div onClick={onClick} style={{ display: "flex", alignItems: "center", gap: 12, padding: "12px 14px", borderBottom: "0.5px solid var(--color-border-tertiary)", cursor: "pointer" }}>
      <i className={`ti ${icon}`} style={{ fontSize: 18, color: "var(--color-text-secondary)", flexShrink: 0 }} />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontSize: 12, color: "var(--color-text-secondary)", marginBottom: 2 }}>{label}</div>
        <div style={{ fontSize: 15, color: value ? "var(--color-text-primary)" : "var(--color-text-tertiary)", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{value || placeholder}</div>
      </div>
      <i className="ti ti-chevron-right" style={{ fontSize: 14, color: "var(--color-text-tertiary)" }} />
    </div>
  );
}

// ─── List/Add modal ────────────────────────────────────────────────────────────
function ListModal({ open, onClose, title, options, onSelect }) {
  const [newVal, setNewVal] = useState("");
  return (
    <Modal open={open} onClose={onClose} title={title}>
      <select onChange={e => setNewVal("")} style={{ width: "100%", padding: "11px 14px", borderRadius: 10, border: "0.5px solid var(--color-border-tertiary)", fontSize: 15, fontFamily: "inherit", color: "var(--color-text-primary)", background: "var(--color-background-primary)", marginBottom: 8 }}
        id="lst-select">
        {options.length === 0 && <option>— add below —</option>}
        {options.map(o => <option key={o}>{o}</option>)}
      </select>
      <div style={{ fontSize: 12, color: "var(--color-text-secondary)", margin: "4px 0 8px" }}>— or add new —</div>
      <Input value={newVal} onChange={setNewVal} placeholder="Type new name…" style={{ marginBottom: 12 }} />
      <div style={{ display: "flex", gap: 10 }}>
        <Btn onClick={onClose} style={{ flex: 1 }}>Cancel</Btn>
        <Btn variant="primary" style={{ flex: 1 }} onClick={() => {
          const sel = document.getElementById("lst-select");
          const val = newVal.trim() || (sel && sel.value);
          if (val && !val.startsWith("—")) { onSelect(val); setNewVal(""); onClose(); }
        }}>Confirm</Btn>
      </div>
    </Modal>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// AGRONOMIST INTERFACE
// ══════════════════════════════════════════════════════════════════════════════
function AgronomistApp({ samples, setSamples, testTypes, setTestTypes, farmData }) {
  const [tab, setTab] = useState("collect");
  const [screen, setScreen] = useState("collect"); // collect | scan | result
  const [currentPO, setCurrentPO] = useState("");
  const [recentPOs, setRecentPOs] = useState([]);
  const [session, setSession] = useState({ farmer: "", farm: "", paddock: "" });
  const [selectedTT, setSelectedTT] = useState(testTypes[0]);
  const [depthFrom, setDepthFrom] = useState(testTypes[0].from);
  const [depthTo, setDepthTo] = useState(testTypes[0].to);
  const [notes, setNotes] = useState("");
  const [gps, setGps] = useState("Waiting for fix…");
  const [gpsCoords, setGpsCoords] = useState(null);
  const [currentScan, setCurrentScan] = useState(null);
  const [poModalOpen, setPoModalOpen] = useState(false);
  const [poInput, setPoInput] = useState("");
  const [listModal, setListModal] = useState(null); // { mode, title, options }
  const [ttModalOpen, setTtModalOpen] = useState(false);
  const [ttName, setTtName] = useState(""); const [ttFrom, setTtFrom] = useState(""); const [ttTo, setTtTo] = useState("");
  const [dateSampled, setDateSampled] = useState(new Date().toISOString().slice(0, 10));

  useEffect(() => {
    if (navigator.geolocation) {
      navigator.geolocation.watchPosition(p => {
        const coords = { lat: p.coords.latitude.toFixed(5), lng: p.coords.longitude.toFixed(5) };
        setGpsCoords(coords);
        setGps(coords.lat + ", " + coords.lng);
      }, () => setGps("Location unavailable"));
    }
  }, []);

  const todaySamples = samples.filter(s => s.dateSampled === dateSampled || s.displayTime?.includes("today"));
  const sampleCount = samples.length;

  function openListModal(mode) {
    const titles = { farmer: "Select farmer", farm: "Select farm", paddock: "Select paddock" };
    let opts = mode === "farmer" ? farmData.farmers : mode === "farm" ? (farmData.farms[session.farmer] || []) : (farmData.paddocks[session.farm] || []);
    setListModal({ mode, title: titles[mode], options: opts });
  }

  function handleListSelect(val) {
    const mode = listModal.mode;
    if (mode === "farmer") {
      if (!farmData.farmers.includes(val)) farmData.farmers.push(val);
      if (!farmData.farms[val]) farmData.farms[val] = [];
      setSession({ farmer: val, farm: "", paddock: "" });
    } else if (mode === "farm") {
      if (!farmData.farms[session.farmer]) farmData.farms[session.farmer] = [];
      if (!farmData.farms[session.farmer].includes(val)) farmData.farms[session.farmer].push(val);
      if (!farmData.paddocks[val]) farmData.paddocks[val] = [];
      setSession(s => ({ ...s, farm: val, paddock: "" }));
    } else {
      if (!farmData.paddocks[session.farm]) farmData.paddocks[session.farm] = [];
      if (!farmData.paddocks[session.farm].includes(val)) farmData.paddocks[session.farm].push(val);
      setSession(s => ({ ...s, paddock: val }));
    }
  }

  function selectTT(tt) {
    setSelectedTT(tt);
    setDepthFrom(tt.from);
    setDepthTo(tt.to);
  }

  function startScan() {
    if (!currentPO) { setPoModalOpen(true); return; }
    if (!session.farmer || !session.farm || !session.paddock) { alert("Please select farmer, farm and paddock first."); return; }
    setScreen("scan");
  }

  function simulateScan() {
    const used = samples.map(s => s.barcode);
    let bc = "SS-2024-00481";
    for (let i = 481; i < 9999; i++) { bc = "SS-2024-" + String(i).padStart(5, "0"); if (!used.includes(bc)) break; }
    const now = new Date();
    setCurrentScan({
      barcode: bc, po: currentPO,
      farmer: session.farmer, farm: session.farm, paddock: session.paddock,
      testType: selectedTT?.name || "—", depthFrom, depthTo, depthLabel: depthFrom + "–" + depthTo + " cm",
      gps: gpsCoords ? gpsCoords.lat + ", " + gpsCoords.lng : "—",
      notes, timestamp: now.toISOString(),
      displayTime: now.toLocaleTimeString("en-AU", { hour: "2-digit", minute: "2-digit" }) + " · " + now.toLocaleDateString("en-AU", { day: "numeric", month: "short" }),
      dateSampled, sentToLab: "", invoiced: false, invoiceNum: "",
    });
    setScreen("result");
  }

  function saveScan(next = false) {
    if (!currentScan) return;
    setSamples(prev => [...prev, currentScan]);
    setCurrentScan(null); setNotes("");
    if (next) { simulateScan(); } else { setScreen("collect"); }
  }

  const SS = { // style shortcuts
    card: { background: "var(--color-background-primary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: 14, overflow: "hidden", marginBottom: 12 },
    sectionLabel: { fontSize: 11, fontWeight: 500, color: "var(--color-text-secondary)", textTransform: "uppercase", letterSpacing: "0.6px", margin: "16px 0 8px" },
  };

  // PO bar colour
  const poActive = !!currentPO;

  return (
    <div style={{ maxWidth: 420, margin: "0 auto", paddingBottom: 32 }}>
      {/* Header */}
      <div style={{ padding: "10px 16px 12px", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 2 }}>
          <div style={{ fontSize: 22, fontWeight: 500, color: "var(--color-text-primary)", letterSpacing: -0.5 }}>🌱 SoilScan</div>
          <span style={{ fontSize: 11, fontWeight: 500, padding: "3px 8px", background: "#EAF3DE", color: "#3B6D11", borderRadius: 20 }}>{sampleCount} sample{sampleCount !== 1 ? "s" : ""}</span>
        </div>
        <div style={{ fontSize: 13, color: "var(--color-text-secondary)" }}>
          {session.farmer && session.farm && session.paddock ? [session.farmer, session.farm, session.paddock].join(" › ") : "Agronomist — select session to begin"}
        </div>
      </div>

      {/* PO bar */}
      <div onClick={() => { setPoInput(currentPO); setPoModalOpen(true); }}
        style={{ padding: "10px 16px", background: poActive ? "#E6F1FB" : "var(--color-background-secondary)", borderBottom: "0.5px solid " + (poActive ? "#B5D4F4" : "var(--color-border-tertiary)"), display: "flex", alignItems: "center", gap: 10, cursor: "pointer" }}>
        <i className="ti ti-file-invoice" style={{ fontSize: 17, color: poActive ? "#185FA5" : "var(--color-text-tertiary)", flexShrink: 0 }} />
        <div style={{ flex: 1, minWidth: 0 }}>
          <div style={{ fontSize: 11, fontWeight: 500, color: poActive ? "#185FA5" : "var(--color-text-secondary)", textTransform: "uppercase", letterSpacing: "0.5px" }}>Purchase order</div>
          <div style={{ fontSize: 14, fontWeight: 500, color: poActive ? "#0C447C" : "var(--color-text-tertiary)", fontFamily: "var(--font-mono)", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{currentPO || "Tap to enter PO number…"}</div>
        </div>
        <i className="ti ti-pencil" style={{ fontSize: 14, color: poActive ? "#185FA5" : "var(--color-text-tertiary)" }} />
      </div>

      {/* Tabs */}
      <div style={{ display: "flex", padding: "10px 16px 0", gap: 4, borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
        {["collect", "samples", "export"].map(t => (
          <button key={t} onClick={() => { setTab(t); if (t === "collect") setScreen("collect"); }}
            style={{ fontSize: 13, fontWeight: 500, padding: "7px 14px", borderRadius: "8px 8px 0 0", border: "0.5px solid " + (tab === t ? "var(--color-border-tertiary)" : "transparent"), borderBottom: tab === t ? "0.5px solid var(--color-background-primary)" : "none", color: tab === t ? "var(--color-text-primary)" : "var(--color-text-secondary)", background: tab === t ? "var(--color-background-primary)" : "none", cursor: "pointer", marginBottom: tab === t ? -1 : 0, fontFamily: "inherit" }}>
            {t.charAt(0).toUpperCase() + t.slice(1)}
          </button>
        ))}
      </div>

      {/* COLLECT */}
      {tab === "collect" && screen === "collect" && (
        <div style={{ padding: 16 }}>
          <div style={SS.sectionLabel}>Date sampled</div>
          <Input value={dateSampled} onChange={setDateSampled} type="date" style={{ marginBottom: 12 }} />

          <div style={SS.sectionLabel}>Session setup</div>
          <div style={SS.card}>
            <FieldRow icon="ti-user" label="Farmer" value={session.farmer} placeholder="Select farmer…" onClick={() => openListModal("farmer")} />
            <FieldRow icon="ti-map" label="Farm" value={session.farm} placeholder="Select farm…" onClick={() => openListModal("farm")} />
            <FieldRow icon="ti-layout-grid" label="Paddock" value={session.paddock} placeholder="Select paddock…" onClick={() => openListModal("paddock")} />
          </div>

          <div style={SS.sectionLabel}>Test type</div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 8 }}>
            {testTypes.map((tt, i) => (
              <button key={i} onClick={() => selectTT(tt)}
                style={{ background: selectedTT?.name === tt.name ? "#FAEEDA" : "var(--color-background-primary)", border: selectedTT?.name === tt.name ? "2px solid #BA7517" : "0.5px solid var(--color-border-tertiary)", borderRadius: 12, padding: 12, cursor: "pointer", textAlign: "left", fontFamily: "inherit" }}>
                <div style={{ fontSize: 14, fontWeight: 500, color: selectedTT?.name === tt.name ? "#BA7517" : "var(--color-text-primary)", marginBottom: 3 }}>{tt.name}</div>
                <div style={{ fontSize: 12, color: selectedTT?.name === tt.name ? "#854F0B" : "var(--color-text-secondary)" }}>{tt.from}–{tt.to} cm</div>
              </button>
            ))}
          </div>
          <button onClick={() => setTtModalOpen(true)}
            style={{ width: "100%", padding: 11, borderRadius: 12, border: "0.5px dashed var(--color-border-tertiary)", background: "none", fontSize: 14, color: "var(--color-text-secondary)", cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: 8, marginBottom: 12, fontFamily: "inherit" }}>
            <i className="ti ti-plus" /> Add custom test type
          </button>

          <div style={SS.sectionLabel}>Sample depth</div>
          <div style={{ display: "flex", gap: 10, marginBottom: 12 }}>
            {[{ label: "Depth from", val: depthFrom, set: setDepthFrom }, { label: "Depth to", val: depthTo, set: setDepthTo }].map(({ label, val, set }) => (
              <div key={label} style={{ flex: 1, background: "var(--color-background-primary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: 12, padding: "10px 12px" }}>
                <div style={{ fontSize: 11, fontWeight: 500, color: "var(--color-text-secondary)", textTransform: "uppercase", letterSpacing: "0.5px", marginBottom: 6 }}>{label}</div>
                <select value={val} onChange={e => set(Number(e.target.value))}
                  style={{ width: "100%", fontSize: 15, color: "var(--color-text-primary)", background: "none", border: "none", outline: "none", fontFamily: "inherit", cursor: "pointer" }}>
                  {DEPTHS.map(d => <option key={d} value={d}>{d} cm</option>)}
                </select>
              </div>
            ))}
          </div>

          <div style={SS.sectionLabel}>GPS location</div>
          <div style={{ background: "#EAF3DE", border: "0.5px solid #C0DD97", borderRadius: 12, padding: "10px 14px", display: "flex", alignItems: "center", gap: 10, marginBottom: 12 }}>
            <i className="ti ti-current-location" style={{ fontSize: 18, color: "#3B6D11" }} />
            <div>
              <div style={{ fontSize: 13, color: "#3B6D11" }}>Auto-captured on scan</div>
              <div style={{ fontSize: 12, color: "#27500A", opacity: 0.75, fontFamily: "var(--font-mono)" }}>{gps}</div>
            </div>
          </div>

          <button onClick={startScan}
            style={{ width: "100%", padding: 16, borderRadius: 12, background: currentPO ? "#5C4409" : "var(--color-background-secondary)", border: "none", cursor: currentPO ? "pointer" : "default", color: currentPO ? "#fff" : "var(--color-text-secondary)", fontSize: 16, fontWeight: 500, display: "flex", alignItems: "center", justifyContent: "center", gap: 10, margin: "16px 0", fontFamily: "inherit" }}>
            <i className="ti ti-scan" style={{ fontSize: 22 }} />
            {currentPO ? "Scan bag barcode" : "Set a PO number first"}
          </button>

          <div style={SS.sectionLabel}>Notes</div>
          <div style={{ background: "var(--color-background-primary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: 12, padding: "12px 14px" }}>
            <textarea value={notes} onChange={e => setNotes(e.target.value)} placeholder="Compaction, colour, odour, crop type…" rows={3}
              style={{ resize: "none", fontSize: 14, color: "var(--color-text-primary)", lineHeight: 1.5, width: "100%", background: "none", border: "none", outline: "none", fontFamily: "inherit" }} />
          </div>
        </div>
      )}

      {/* SCAN */}
      {tab === "collect" && screen === "scan" && (
        <div style={{ padding: 16 }}>
          <div style={SS.sectionLabel}>Point camera at barcode</div>
          <div style={{ background: "#111", borderRadius: 12, marginBottom: 12, aspectRatio: "4/3", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 12, position: "relative", overflow: "hidden" }}>
            {[["tl", "3px 0 0 3px", "24px auto auto 24px"], ["tr", "3px 3px 0 0", "24px 24px auto auto"], ["bl", "0 0 3px 3px", "auto auto 24px 24px"], ["br", "0 3px 3px 0", "auto 24px 24px auto"]].map(([k, bw, inset]) => (
              <div key={k} style={{ position: "absolute", width: 28, height: 28, borderColor: "#fff", borderStyle: "solid", opacity: 0.8, borderWidth: bw, top: inset.split(" ")[0], right: inset.split(" ")[1], bottom: inset.split(" ")[2], left: inset.split(" ")[3] }} />
            ))}
            <div style={{ position: "absolute", left: 24, right: 24, height: 2, background: "linear-gradient(90deg,transparent,#C4952A,transparent)", animation: "scanLine 2s ease-in-out infinite" }} />
            <div style={{ fontSize: 14, color: "rgba(255,255,255,0.6)", zIndex: 1 }}>Scanning…</div>
            <div style={{ fontSize: 12, color: "rgba(255,255,255,0.4)", zIndex: 1 }}>Hold steady</div>
          </div>
          <style>{`@keyframes scanLine{0%,100%{top:24px}50%{top:calc(100% - 24px)}}`}</style>
          <div style={{ display: "flex", gap: 10 }}>
            <Btn style={{ flex: 1 }} onClick={() => setScreen("collect")}><i className="ti ti-x" /> Cancel</Btn>
            <Btn variant="primary" style={{ flex: 1 }} onClick={simulateScan}><i className="ti ti-bolt" /> Simulate scan</Btn>
          </div>
          <div style={{ marginTop: 12, fontSize: 12, color: "var(--color-text-tertiary)", textAlign: "center" }}>In production connects to device camera via native barcode API</div>
        </div>
      )}

      {/* RESULT */}
      {tab === "collect" && screen === "result" && currentScan && (
        <div style={{ padding: 16 }}>
          <div style={{ background: "#E6F1FB", border: "0.5px solid #B5D4F4", borderRadius: 12, padding: "10px 14px", display: "flex", alignItems: "center", gap: 10, marginBottom: 12 }}>
            <i className="ti ti-file-invoice" style={{ fontSize: 17, color: "#185FA5" }} />
            <div>
              <div style={{ fontSize: 11, fontWeight: 500, color: "#185FA5", textTransform: "uppercase", letterSpacing: "0.5px" }}>Purchase order</div>
              <div style={{ fontSize: 14, fontWeight: 500, color: "#0C447C", fontFamily: "var(--font-mono)" }}>{currentScan.po}</div>
            </div>
          </div>
          <div style={SS.card}>
            <div style={{ background: "#FAEEDA", padding: "12px 14px", borderBottom: "0.5px solid #FAC775", display: "flex", alignItems: "center", gap: 10 }}>
              <i className="ti ti-barcode" style={{ fontSize: 18, color: "#BA7517" }} />
              <div>
                <div style={{ fontSize: 15, fontWeight: 500, color: "#BA7517", fontFamily: "var(--font-mono)" }}>{currentScan.barcode}</div>
                <div style={{ fontSize: 12, color: "#854F0B", marginTop: 2 }}>{currentScan.displayTime}</div>
              </div>
            </div>
            {[["ti-user", "Farmer", currentScan.farmer], ["ti-map", "Farm", currentScan.farm], ["ti-layout-grid", "Paddock", currentScan.paddock], ["ti-flask", "Test type", currentScan.testType], ["ti-arrows-vertical", "Depth", currentScan.depthLabel], ["ti-current-location", "GPS", currentScan.gps], ...(currentScan.notes ? [["ti-notes", "Notes", currentScan.notes]] : [])].map(([icon, label, val]) => (
              <div key={label} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "9px 14px", borderBottom: "0.5px solid var(--color-border-tertiary)", fontSize: 14 }}>
                <span style={{ color: "var(--color-text-secondary)", display: "flex", alignItems: "center", gap: 8 }}><i className={`ti ${icon}`} style={{ fontSize: 15 }} />{label}</span>
                <span style={{ color: "var(--color-text-primary)", fontWeight: 500, maxWidth: 200, textAlign: "right", fontSize: label === "GPS" || label === "Notes" ? 12 : 14, fontFamily: label === "GPS" ? "var(--font-mono)" : "inherit" }}>{val}</span>
              </div>
            ))}
          </div>
          <div style={{ display: "flex", gap: 10, marginBottom: 10 }}>
            <Btn style={{ flex: 1 }} onClick={() => { setCurrentScan(null); setScreen("collect"); }}><i className="ti ti-trash" /> Discard</Btn>
            <Btn variant="primary" style={{ flex: 1 }} onClick={() => saveScan(false)}><i className="ti ti-check" /> Save sample</Btn>
          </div>
          <Btn style={{ width: "100%" }} onClick={() => saveScan(true)}><i className="ti ti-refresh" /> Save &amp; scan next</Btn>
        </div>
      )}

      {/* SAMPLES */}
      {tab === "samples" && (
        <div style={{ padding: 16 }}>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 16 }}>
            {[["stat-total", samples.length, "Total samples"], [null, [...new Set(samples.map(s => s.po))].length, "Purchase orders"]].map(([id, val, lbl]) => (
              <div key={lbl} style={{ background: "var(--color-background-secondary)", borderRadius: 10, padding: 14, textAlign: "center" }}>
                <div style={{ fontSize: 26, fontWeight: 500, color: "var(--color-text-primary)" }}>{val}</div>
                <div style={{ fontSize: 12, color: "var(--color-text-secondary)", marginTop: 3 }}>{lbl}</div>
              </div>
            ))}
          </div>
          {samples.length === 0 ? (
            <div style={{ textAlign: "center", padding: "40px 20px", color: "var(--color-text-tertiary)" }}>
              <i className="ti ti-plant-2" style={{ fontSize: 40, display: "block", marginBottom: 12 }} />
              <p style={{ fontSize: 14 }}>No samples yet. Scan your first bag.</p>
            </div>
          ) : (
            Object.entries(samples.reduce((acc, s) => { if (!acc[s.po]) acc[s.po] = []; acc[s.po].push(s); return acc; }, {})).reverse().map(([po, list]) => (
              <div key={po} style={{ marginBottom: 20 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 0", marginBottom: 8, borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
                  <i className="ti ti-file-invoice" style={{ fontSize: 15, color: "#185FA5" }} />
                  <span style={{ fontSize: 13, fontWeight: 500, color: "#0C447C", fontFamily: "var(--font-mono)", flex: 1 }}>{po}</span>
                  <span style={{ fontSize: 12, color: "var(--color-text-secondary)" }}>{list.length} sample{list.length !== 1 ? "s" : ""}</span>
                </div>
                {[...list].reverse().map(s => (
                  <div key={s.barcode} style={{ background: "var(--color-background-primary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: 12, overflow: "hidden", marginBottom: 8 }}>
                    <div style={{ display: "flex", alignItems: "center", gap: 12, padding: "12px 14px", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
                      <div style={{ width: 10, height: 10, borderRadius: "50%", background: "#C4952A", flexShrink: 0 }} />
                      <div style={{ fontSize: 14, fontWeight: 500, fontFamily: "var(--font-mono)", flex: 1 }}>{s.barcode}</div>
                      <div style={{ fontSize: 12, color: "var(--color-text-tertiary)" }}>{s.displayTime}</div>
                    </div>
                    <div style={{ display: "flex" }}>
                      {[["Test", s.testType], ["Depth", s.depthLabel], ["Paddock", s.paddock]].map(([label, val]) => (
                        <div key={label} style={{ flex: 1, padding: "8px 10px", fontSize: 12, color: "var(--color-text-secondary)", borderRight: "0.5px solid var(--color-border-tertiary)", textAlign: "center" }}>
                          <div style={{ fontSize: 13, fontWeight: 500, color: "var(--color-text-primary)" }}>{val}</div>
                          {label}
                        </div>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
            ))
          )}
        </div>
      )}

      {/* EXPORT */}
      {tab === "export" && (
        <div style={{ padding: 16 }}>
          <div style={SS.sectionLabel}>Export by PO</div>
          {[...new Set(samples.map(s => s.po))].reverse().map(po => {
            const list = samples.filter(s => s.po === po);
            return (
              <div key={po} style={{ background: "var(--color-background-primary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: 12, padding: "12px 14px", display: "flex", alignItems: "center", gap: 12, marginBottom: 8 }}>
                <i className="ti ti-file-invoice" style={{ fontSize: 16, color: "#185FA5" }} />
                <span style={{ fontSize: 14, fontWeight: 500, color: "#0C447C", fontFamily: "var(--font-mono)", flex: 1 }}>{po}</span>
                <span style={{ fontSize: 13, color: "var(--color-text-secondary)" }}>{list.length} samples</span>
                <button onClick={() => exportToExcel(list)} style={{ fontSize: 13, color: "#185FA5", cursor: "pointer", padding: "4px 10px", borderRadius: 8, border: "0.5px solid #B5D4F4", background: "#E6F1FB", fontFamily: "inherit" }}>Excel</button>
              </div>
            );
          })}
          {samples.length === 0 && <div style={{ textAlign: "center", padding: "24px 0", color: "var(--color-text-tertiary)", fontSize: 14 }}>No samples yet.</div>}
          <div style={SS.sectionLabel}>Export all</div>
          <div style={{ display: "flex", gap: 10 }}>
            <Btn variant="success" style={{ flex: 1 }} onClick={() => exportToExcel(samples)}><i className="ti ti-file-spreadsheet" />All Excel</Btn>
            <Btn style={{ flex: 1 }} onClick={() => {
              const text = samples.map(s => `[${s.po}] ${s.barcode} — ${s.testType} | ${s.paddock} (${s.depthLabel})`).join("\n");
              if (navigator.share) navigator.share({ title: "SoilScan", text });
              else navigator.clipboard.writeText(text).then(() => alert("Copied!"));
            }}><i className="ti ti-share" />Share</Btn>
          </div>
        </div>
      )}

      {/* PO Modal */}
      <Modal open={poModalOpen} onClose={() => setPoModalOpen(false)} title="Purchase order number">
        <div style={{ fontSize: 13, color: "var(--color-text-secondary)", marginBottom: 12 }}>All samples until you change this are grouped under this PO.</div>
        <Input value={poInput} onChange={setPoInput} placeholder="e.g. PO-2024-0042" style={{ marginBottom: 8 }} />
        {recentPOs.length > 0 && (
          <>
            <div style={{ fontSize: 12, color: "var(--color-text-secondary)", margin: "4px 0 6px" }}>Recent POs</div>
            {recentPOs.slice(0, 4).map(p => (
              <div key={p} onClick={() => setPoInput(p)} style={{ padding: "9px 12px", border: "0.5px solid var(--color-border-tertiary)", borderRadius: 10, cursor: "pointer", display: "flex", alignItems: "center", gap: 10, background: "var(--color-background-primary)", marginBottom: 6 }}>
                <i className="ti ti-clock" style={{ fontSize: 15, color: "var(--color-text-secondary)" }} />
                <span style={{ fontSize: 14, fontFamily: "var(--font-mono)", color: "var(--color-text-primary)" }}>{p}</span>
              </div>
            ))}
            <div style={{ marginTop: 6 }} />
          </>
        )}
        <div style={{ display: "flex", gap: 10, marginTop: 4 }}>
          <Btn style={{ flex: 1 }} onClick={() => setPoModalOpen(false)}>Cancel</Btn>
          <Btn variant="primary" style={{ flex: 1 }} onClick={() => {
            const val = poInput.trim().toUpperCase();
            if (!val) { alert("Enter a PO number."); return; }
            setCurrentPO(val);
            setRecentPOs(prev => { const next = [val, ...prev.filter(p => p !== val)].slice(0, 10); return next; });
            setPoModalOpen(false);
          }}>Set PO</Btn>
        </div>
      </Modal>

      {/* List modal */}
      {listModal && <ListModal open={!!listModal} onClose={() => setListModal(null)} title={listModal.title} options={listModal.options} onSelect={handleListSelect} />}

      {/* Add test type modal */}
      <Modal open={ttModalOpen} onClose={() => setTtModalOpen(false)} title="Add custom test type">
        <Input value={ttName} onChange={setTtName} placeholder="Test type name (e.g. Full nutrient)" style={{ marginBottom: 8 }} />
        <div style={{ fontSize: 12, color: "var(--color-text-secondary)", marginBottom: 6 }}>Default depth range</div>
        <div style={{ display: "flex", gap: 8, marginBottom: 12 }}>
          <Input value={ttFrom} onChange={setTtFrom} placeholder="From (cm)" type="number" />
          <Input value={ttTo} onChange={setTtTo} placeholder="To (cm)" type="number" />
        </div>
        <div style={{ display: "flex", gap: 10 }}>
          <Btn style={{ flex: 1 }} onClick={() => setTtModalOpen(false)}>Cancel</Btn>
          <Btn variant="primary" style={{ flex: 1 }} onClick={() => {
            const name = ttName.trim(); const from = parseInt(ttFrom); const to = parseInt(ttTo);
            if (!name || isNaN(from) || isNaN(to) || from >= to) { alert("Enter a name and valid depth range (from < to)."); return; }
            setTestTypes(prev => [...prev, { name, from, to }]);
            setTtModalOpen(false); setTtName(""); setTtFrom(""); setTtTo("");
          }}>Save</Btn>
        </div>
      </Modal>
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// ADMIN INTERFACE
// ══════════════════════════════════════════════════════════════════════════════
function AdminApp({ samples, setSamples }) {
  const [tab, setTab] = useState("overview");
  const [editSample, setEditSample] = useState(null); // sample being edited

  function updateSample(barcode, updates) {
    setSamples(prev => prev.map(s => s.barcode === barcode ? { ...s, ...updates } : s));
  }

  // aggregations
  const totalTests = samples.length;
  const uniqueClients = [...new Set(samples.map(s => s.farmer))];
  const uniquePOs = [...new Set(samples.map(s => s.po))];
  const invoiced = samples.filter(s => s.invoiced).length;
  const sentToLab = samples.filter(s => s.sentToLab).length;

  // client breakdown
  const clientBreakdown = uniqueClients.map(farmer => {
    const clientSamples = samples.filter(s => s.farmer === farmer);
    const farms = [...new Set(clientSamples.map(s => s.farm))];
    return {
      farmer,
      total: clientSamples.length,
      farms: farms.map(farm => ({
        farm,
        count: clientSamples.filter(s => s.farm === farm).length,
      })),
    };
  });

  const A = { // admin style tokens
    th: { fontSize: 11, fontWeight: 500, color: "var(--color-text-secondary)", textTransform: "uppercase", letterSpacing: "0.5px", padding: "8px 12px", textAlign: "left", borderBottom: "0.5px solid var(--color-border-tertiary)", whiteSpace: "nowrap" },
    td: { fontSize: 13, color: "var(--color-text-primary)", padding: "10px 12px", borderBottom: "0.5px solid var(--color-border-tertiary)", verticalAlign: "middle" },
    badge: (color) => ({ fontSize: 11, fontWeight: 500, padding: "3px 8px", borderRadius: 20, background: color === "green" ? "#EAF3DE" : color === "amber" ? "#FAEEDA" : "#F1EFE8", color: color === "green" ? "#3B6D11" : color === "amber" ? "#BA7517" : "#5F5E5A" }),
    card: { background: "var(--color-background-primary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: 14, overflow: "hidden", marginBottom: 16 },
    sectionLabel: { fontSize: 11, fontWeight: 500, color: "var(--color-text-secondary)", textTransform: "uppercase", letterSpacing: "0.6px", margin: "16px 0 8px" },
  };

  return (
    <div style={{ maxWidth: 820, margin: "0 auto", paddingBottom: 40 }}>
      {/* Admin header */}
      <div style={{ padding: "16px 24px 14px", borderBottom: "0.5px solid var(--color-border-tertiary)", display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div>
          <div style={{ fontSize: 22, fontWeight: 500, color: "var(--color-text-primary)", letterSpacing: -0.5 }}>🗂 SoilScan Admin</div>
          <div style={{ fontSize: 13, color: "var(--color-text-secondary)", marginTop: 2 }}>Lab management &amp; invoicing dashboard</div>
        </div>
        <Btn variant="success" onClick={() => exportToExcel(samples)} style={{ gap: 8 }}>
          <i className="ti ti-file-spreadsheet" style={{ fontSize: 18 }} /> Export Excel
        </Btn>
      </div>

      {/* Stat cards */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, minmax(0,1fr))", gap: 12, padding: "16px 24px 0" }}>
        {[["Total tests", totalTests, "ti-test-pipe", "#185FA5", "#E6F1FB"], ["Clients", uniqueClients.length, "ti-users", "#3B6D11", "#EAF3DE"], ["PO orders", uniquePOs.length, "ti-file-invoice", "#BA7517", "#FAEEDA"], ["Invoiced", invoiced + "/" + totalTests, "ti-receipt", "#3B6D11", "#EAF3DE"]].map(([label, val, icon, col, bg]) => (
          <div key={label} style={{ background: bg, borderRadius: 12, padding: "14px 16px" }}>
            <i className={`ti ${icon}`} style={{ fontSize: 18, color: col, marginBottom: 8, display: "block" }} />
            <div style={{ fontSize: 22, fontWeight: 500, color: "var(--color-text-primary)" }}>{val}</div>
            <div style={{ fontSize: 12, color: "var(--color-text-secondary)", marginTop: 2 }}>{label}</div>
          </div>
        ))}
      </div>

      {/* Tabs */}
      <div style={{ display: "flex", padding: "16px 24px 0", gap: 4, borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
        {[["overview", "Overview"], ["samples", "All Samples"], ["invoicing", "Invoicing"], ["clients", "Client Breakdown"]].map(([t, label]) => (
          <button key={t} onClick={() => setTab(t)}
            style={{ fontSize: 13, fontWeight: 500, padding: "7px 14px", borderRadius: "8px 8px 0 0", border: "0.5px solid " + (tab === t ? "var(--color-border-tertiary)" : "transparent"), borderBottom: tab === t ? "0.5px solid var(--color-background-primary)" : "none", color: tab === t ? "var(--color-text-primary)" : "var(--color-text-secondary)", background: tab === t ? "var(--color-background-primary)" : "none", cursor: "pointer", marginBottom: tab === t ? -1 : 0, fontFamily: "inherit", whiteSpace: "nowrap" }}>
            {label}
          </button>
        ))}
      </div>

      <div style={{ padding: "16px 24px" }}>

        {/* ── OVERVIEW ── */}
        {tab === "overview" && (
          <>
            <div style={A.sectionLabel}>Purchase order summary</div>
            <div style={A.card}>
              <table style={{ width: "100%", borderCollapse: "collapse" }}>
                <thead>
                  <tr>
                    {["PO Number", "Farmer(s)", "Tests", "Date sampled", "Sent to lab", "Status"].map(h => <th key={h} style={A.th}>{h}</th>)}
                  </tr>
                </thead>
                <tbody>
                  {uniquePOs.length === 0 ? (
                    <tr><td colSpan={6} style={{ ...A.td, textAlign: "center", color: "var(--color-text-tertiary)" }}>No data yet</td></tr>
                  ) : uniquePOs.map(po => {
                    const list = samples.filter(s => s.po === po);
                    const farmers = [...new Set(list.map(s => s.farmer))].join(", ");
                    const dateSampled = list[0]?.dateSampled || "—";
                    const sentToLab = list.find(s => s.sentToLab)?.sentToLab || "—";
                    const allInvoiced = list.every(s => s.invoiced);
                    return (
                      <tr key={po}>
                        <td style={{ ...A.td, fontFamily: "var(--font-mono)", fontWeight: 500 }}>{po}</td>
                        <td style={A.td}>{farmers}</td>
                        <td style={A.td}>{list.length}</td>
                        <td style={A.td}>{dateSampled}</td>
                        <td style={A.td}>{sentToLab}</td>
                        <td style={A.td}><span style={A.badge(allInvoiced ? "green" : "gray")}>{allInvoiced ? "Invoiced" : "Pending"}</span></td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </>
        )}

        {/* ── ALL SAMPLES ── */}
        {tab === "samples" && (
          <>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={A.sectionLabel}>All samples ({samples.length})</div>
              <Btn variant="success" onClick={() => exportToExcel(samples)} style={{ padding: "7px 14px", fontSize: 13 }}><i className="ti ti-file-spreadsheet" />Excel</Btn>
            </div>
            <div style={{ ...A.card, overflowX: "auto" }}>
              <table style={{ width: "100%", borderCollapse: "collapse", minWidth: 700 }}>
                <thead>
                  <tr>{["Barcode", "PO", "Farmer", "Farm", "Paddock", "Test type", "Depth", "Date sampled", "Sent to lab", "Invoiced", ""].map(h => <th key={h} style={A.th}>{h}</th>)}</tr>
                </thead>
                <tbody>
                  {samples.length === 0 ? (
                    <tr><td colSpan={11} style={{ ...A.td, textAlign: "center", color: "var(--color-text-tertiary)" }}>No samples yet</td></tr>
                  ) : samples.map(s => (
                    <tr key={s.barcode}>
                      <td style={{ ...A.td, fontFamily: "var(--font-mono)", fontSize: 12 }}>{s.barcode}</td>
                      <td style={{ ...A.td, fontFamily: "var(--font-mono)", fontSize: 12 }}>{s.po}</td>
                      <td style={A.td}>{s.farmer}</td>
                      <td style={A.td}>{s.farm}</td>
                      <td style={A.td}>{s.paddock}</td>
                      <td style={A.td}>{s.testType}</td>
                      <td style={{ ...A.td, whiteSpace: "nowrap" }}>{s.depthLabel}</td>
                      <td style={A.td}>{s.dateSampled || "—"}</td>
                      <td style={A.td}>
                        {s.sentToLab ? <span style={A.badge("green")}>{s.sentToLab}</span> : (
                          <input type="date" defaultValue="" onChange={e => updateSample(s.barcode, { sentToLab: e.target.value })}
                            style={{ fontSize: 12, border: "0.5px solid var(--color-border-tertiary)", borderRadius: 6, padding: "3px 6px", fontFamily: "inherit", color: "var(--color-text-primary)", background: "var(--color-background-primary)" }} />
                        )}
                      </td>
                      <td style={A.td}>
                        <span style={{ ...A.badge(s.invoiced ? "green" : "amber"), cursor: "pointer" }} onClick={() => updateSample(s.barcode, { invoiced: !s.invoiced })}>
                          {s.invoiced ? "✓ Yes" : "Mark"}
                        </span>
                      </td>
                      <td style={A.td}>
                        <button onClick={() => setEditSample(s)} style={{ fontSize: 12, color: "#185FA5", background: "none", border: "none", cursor: "pointer", fontFamily: "inherit" }}>Edit</button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        )}

        {/* ── INVOICING ── */}
        {tab === "invoicing" && (
          <>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={A.sectionLabel}>Invoice tracker</div>
              <div style={{ display: "flex", gap: 10 }}>
                <Btn variant="success" onClick={() => exportToExcel(samples)} style={{ padding: "7px 14px", fontSize: 13 }}><i className="ti ti-file-spreadsheet" />Excel</Btn>
              </div>
            </div>

            {/* Summary stats */}
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 10, marginBottom: 16 }}>
              {[["Pending invoice", samples.filter(s => !s.invoiced).length, "#FAEEDA", "#BA7517"], ["Invoiced", samples.filter(s => s.invoiced).length, "#EAF3DE", "#3B6D11"], ["Sent to lab", samples.filter(s => s.sentToLab).length, "#E6F1FB", "#185FA5"]].map(([label, val, bg, col]) => (
                <div key={label} style={{ background: bg, borderRadius: 12, padding: "12px 14px", textAlign: "center" }}>
                  <div style={{ fontSize: 24, fontWeight: 500, color: col }}>{val}</div>
                  <div style={{ fontSize: 12, color: col, marginTop: 2, opacity: 0.8 }}>{label}</div>
                </div>
              ))}
            </div>

            <div style={A.card}>
              <table style={{ width: "100%", borderCollapse: "collapse" }}>
                <thead>
                  <tr>{["Farmer", "Farm", "PO", "Tests", "Date sampled", "Sent to lab", "Invoice #", "Invoiced"].map(h => <th key={h} style={A.th}>{h}</th>)}</tr>
                </thead>
                <tbody>
                  {samples.length === 0 ? (
                    <tr><td colSpan={8} style={{ ...A.td, textAlign: "center", color: "var(--color-text-tertiary)" }}>No samples</td></tr>
                  ) : Object.entries(
                    samples.reduce((acc, s) => {
                      const key = s.farmer + "|" + s.farm + "|" + s.po;
                      if (!acc[key]) acc[key] = { farmer: s.farmer, farm: s.farm, po: s.po, tests: 0, dateSampled: s.dateSampled, sentToLab: s.sentToLab, invoiced: s.invoiced, invoiceNum: s.invoiceNum, barcodes: [] };
                      acc[key].tests++;
                      acc[key].barcodes.push(s.barcode);
                      if (s.sentToLab) acc[key].sentToLab = s.sentToLab;
                      if (!s.invoiced) acc[key].invoiced = false;
                      return acc;
                    }, {})
                  ).map(([key, row]) => (
                    <tr key={key} style={{ background: row.invoiced ? "transparent" : "#FFFBF5" }}>
                      <td style={A.td}>{row.farmer}</td>
                      <td style={A.td}>{row.farm}</td>
                      <td style={{ ...A.td, fontFamily: "var(--font-mono)", fontSize: 12 }}>{row.po}</td>
                      <td style={A.td}>{row.tests}</td>
                      <td style={A.td}>{row.dateSampled || "—"}</td>
                      <td style={A.td}>{row.sentToLab || <span style={{ color: "var(--color-text-tertiary)" }}>Not sent</span>}</td>
                      <td style={A.td}>
                        <input type="text" defaultValue={row.invoiceNum} placeholder="INV-…" onChange={e => row.barcodes.forEach(bc => updateSample(bc, { invoiceNum: e.target.value }))}
                          style={{ fontSize: 12, border: "0.5px solid var(--color-border-tertiary)", borderRadius: 6, padding: "3px 8px", width: 90, fontFamily: "var(--font-mono)", color: "var(--color-text-primary)", background: "var(--color-background-primary)" }} />
                      </td>
                      <td style={A.td}>
                        <span style={{ ...A.badge(row.invoiced ? "green" : "amber"), cursor: "pointer" }} onClick={() => row.barcodes.forEach(bc => updateSample(bc, { invoiced: !row.invoiced }))}>
                          {row.invoiced ? "✓ Invoiced" : "Mark invoiced"}
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        )}

        {/* ── CLIENT BREAKDOWN ── */}
        {tab === "clients" && (
          <>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={A.sectionLabel}>Client breakdown</div>
              <Btn variant="success" onClick={() => exportToExcel(samples)} style={{ padding: "7px 14px", fontSize: 13 }}><i className="ti ti-file-spreadsheet" />Excel</Btn>
            </div>

            {clientBreakdown.length === 0 ? (
              <div style={{ textAlign: "center", padding: "40px 0", color: "var(--color-text-tertiary)", fontSize: 14 }}>No client data yet.</div>
            ) : clientBreakdown.map(client => (
              <div key={client.farmer} style={{ ...A.card }}>
                <div style={{ padding: "12px 16px", borderBottom: "0.5px solid var(--color-border-tertiary)", display: "flex", alignItems: "center", gap: 12, background: "var(--color-background-secondary)" }}>
                  <div style={{ width: 36, height: 36, borderRadius: "50%", background: "#E6F1FB", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 13, fontWeight: 500, color: "#0C447C", flexShrink: 0 }}>
                    {client.farmer.split(",")[0].slice(0, 2).toUpperCase()}
                  </div>
                  <div style={{ flex: 1 }}>
                    <div style={{ fontSize: 15, fontWeight: 500, color: "var(--color-text-primary)" }}>{client.farmer}</div>
                    <div style={{ fontSize: 12, color: "var(--color-text-secondary)" }}>{client.farms.length} farm{client.farms.length !== 1 ? "s" : ""}</div>
                  </div>
                  <div style={{ textAlign: "right" }}>
                    <div style={{ fontSize: 22, fontWeight: 500, color: "var(--color-text-primary)" }}>{client.total}</div>
                    <div style={{ fontSize: 11, color: "var(--color-text-secondary)" }}>total tests</div>
                  </div>
                </div>
                <table style={{ width: "100%", borderCollapse: "collapse" }}>
                  <thead>
                    <tr>
                      <th style={A.th}>Farm</th>
                      <th style={{ ...A.th, textAlign: "right" }}>Tests</th>
                      <th style={{ ...A.th, textAlign: "right" }}>% of client total</th>
                    </tr>
                  </thead>
                  <tbody>
                    {client.farms.map(f => (
                      <tr key={f.farm}>
                        <td style={A.td}>{f.farm}</td>
                        <td style={{ ...A.td, textAlign: "right", fontWeight: 500 }}>{f.count}</td>
                        <td style={{ ...A.td, textAlign: "right" }}>
                          <div style={{ display: "flex", alignItems: "center", gap: 8, justifyContent: "flex-end" }}>
                            <div style={{ height: 6, background: "#E6F1FB", borderRadius: 3, width: 80, overflow: "hidden" }}>
                              <div style={{ height: "100%", background: "#185FA5", borderRadius: 3, width: Math.round((f.count / client.total) * 100) + "%" }} />
                            </div>
                            <span style={{ fontSize: 12, minWidth: 32, textAlign: "right" }}>{Math.round((f.count / client.total) * 100)}%</span>
                          </div>
                        </td>
                      </tr>
                    ))}
                    <tr style={{ background: "var(--color-background-secondary)" }}>
                      <td style={{ ...A.td, fontWeight: 500 }}>Total</td>
                      <td style={{ ...A.td, textAlign: "right", fontWeight: 500 }}>{client.total}</td>
                      <td style={{ ...A.td, textAlign: "right", fontWeight: 500 }}>100%</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            ))}

            {/* Running total */}
            {clientBreakdown.length > 0 && (
              <>
                <div style={A.sectionLabel}>Running total — all clients</div>
                <div style={A.card}>
                  <table style={{ width: "100%", borderCollapse: "collapse" }}>
                    <thead>
                      <tr><th style={A.th}>Client</th><th style={{ ...A.th, textAlign: "right" }}>Tests</th><th style={{ ...A.th, textAlign: "right" }}>Share</th></tr>
                    </thead>
                    <tbody>
                      {clientBreakdown.sort((a, b) => b.total - a.total).map((c, i) => (
                        <tr key={c.farmer}>
                          <td style={A.td}>
                            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                              <span style={{ fontSize: 11, fontWeight: 500, color: "var(--color-text-tertiary)", minWidth: 16 }}>#{i + 1}</span>
                              {c.farmer}
                            </div>
                          </td>
                          <td style={{ ...A.td, textAlign: "right", fontWeight: 500 }}>{c.total}</td>
                          <td style={{ ...A.td, textAlign: "right" }}>
                            <div style={{ display: "flex", alignItems: "center", gap: 8, justifyContent: "flex-end" }}>
                              <div style={{ height: 6, background: "#E6F1FB", borderRadius: 3, width: 100, overflow: "hidden" }}>
                                <div style={{ height: "100%", background: "#185FA5", borderRadius: 3, width: Math.round((c.total / totalTests) * 100) + "%" }} />
                              </div>
                              <span style={{ fontSize: 12, minWidth: 32, textAlign: "right" }}>{Math.round((c.total / totalTests) * 100)}%</span>
                            </div>
                          </td>
                        </tr>
                      ))}
                      <tr style={{ background: "var(--color-background-secondary)" }}>
                        <td style={{ ...A.td, fontWeight: 500 }}>Grand total</td>
                        <td style={{ ...A.td, textAlign: "right", fontWeight: 500 }}>{totalTests}</td>
                        <td style={{ ...A.td, textAlign: "right", fontWeight: 500 }}>100%</td>
                      </tr>
                    </tbody>
                  </table>
                </div>
              </>
            )}
          </>
        )}

      </div>

      {/* Edit sample modal */}
      {editSample && (
        <Modal open={!!editSample} onClose={() => setEditSample(null)} title={"Edit · " + editSample.barcode}>
          <div style={{ fontSize: 12, color: "var(--color-text-secondary)", marginBottom: 8 }}>Date sampled</div>
          <Input type="date" value={editSample.dateSampled || ""} onChange={v => setEditSample(s => ({ ...s, dateSampled: v }))} style={{ marginBottom: 10 }} />
          <div style={{ fontSize: 12, color: "var(--color-text-secondary)", marginBottom: 8 }}>Sent to lab</div>
          <Input type="date" value={editSample.sentToLab || ""} onChange={v => setEditSample(s => ({ ...s, sentToLab: v }))} style={{ marginBottom: 10 }} />
          <div style={{ fontSize: 12, color: "var(--color-text-secondary)", marginBottom: 8 }}>Invoice number</div>
          <Input value={editSample.invoiceNum || ""} onChange={v => setEditSample(s => ({ ...s, invoiceNum: v }))} placeholder="INV-001" style={{ marginBottom: 12 }} />
          <div style={{ display: "flex", gap: 10 }}>
            <Btn style={{ flex: 1 }} onClick={() => setEditSample(null)}>Cancel</Btn>
            <Btn variant="primary" style={{ flex: 1 }} onClick={() => { updateSample(editSample.barcode, { dateSampled: editSample.dateSampled, sentToLab: editSample.sentToLab, invoiceNum: editSample.invoiceNum }); setEditSample(null); }}>Save</Btn>
          </div>
        </Modal>
      )}
    </div>
  );
}

// ══════════════════════════════════════════════════════════════════════════════
// ROOT — role switcher
// ══════════════════════════════════════════════════════════════════════════════
export default function App() {
  const [role, setRole] = useState(null); // null | "agro" | "admin"
  const [samples, setSamples] = useState(DEMO_SAMPLES);
  const [testTypes, setTestTypes] = useState(DEFAULT_TEST_TYPES);
  const [farmData] = useState(FARM_DATA);

  if (!role) {
    return (
      <div style={{ minHeight: 500, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: 32, gap: 16 }}>
        <div style={{ fontSize: 40, marginBottom: 4 }}>🌱</div>
        <div style={{ fontSize: 24, fontWeight: 500, color: "var(--color-text-primary)", letterSpacing: -0.5 }}>SoilScan</div>
        <div style={{ fontSize: 14, color: "var(--color-text-secondary)", marginBottom: 16 }}>Select your interface to continue</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, width: "100%", maxWidth: 380 }}>
          {[["agro", "ti-plant-2", "Agronomist", "Field data collection\n& barcode scanning", "#5C4409", "#FAEEDA"], ["admin", "ti-building-estate", "Admin", "Lab tracking, invoicing\n& client reporting", "#0C447C", "#E6F1FB"]].map(([r, icon, label, desc, col, bg]) => (
            <button key={r} onClick={() => setRole(r)}
              style={{ background: bg, border: "0.5px solid " + (r === "agro" ? "#FAC775" : "#B5D4F4"), borderRadius: 16, padding: 20, cursor: "pointer", textAlign: "left", fontFamily: "inherit", transition: "transform .12s" }}
              onMouseEnter={e => e.currentTarget.style.transform = "scale(1.02)"}
              onMouseLeave={e => e.currentTarget.style.transform = "scale(1)"}>
              <i className={`ti ${icon}`} style={{ fontSize: 28, color: col, display: "block", marginBottom: 10 }} />
              <div style={{ fontSize: 16, fontWeight: 500, color: col, marginBottom: 4 }}>{label}</div>
              <div style={{ fontSize: 12, color: col, opacity: 0.8, lineHeight: 1.5 }}>{desc.replace("\\n", "\n")}</div>
            </button>
          ))}
        </div>
        <div style={{ fontSize: 11, color: "var(--color-text-tertiary)", marginTop: 8 }}>Demo data pre-loaded • {DEMO_SAMPLES.length} sample records</div>
      </div>
    );
  }

  return (
    <div>
      {/* Role switcher bar */}
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "8px 16px", background: "var(--color-background-secondary)", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
        <span style={{ fontSize: 12, color: "var(--color-text-secondary)" }}>
          <i className={`ti ${role === "agro" ? "ti-plant-2" : "ti-building-estate"}`} style={{ marginRight: 6 }} />
          {role === "agro" ? "Agronomist" : "Admin"} interface
        </span>
        <div style={{ display: "flex", gap: 6 }}>
          {["agro", "admin"].map(r => (
            <button key={r} onClick={() => setRole(r)}
              style={{ fontSize: 12, padding: "4px 12px", borderRadius: 20, border: "0.5px solid " + (role === r ? (r === "agro" ? "#FAC775" : "#B5D4F4") : "var(--color-border-tertiary)"), background: role === r ? (r === "agro" ? "#FAEEDA" : "#E6F1FB") : "none", color: role === r ? (r === "agro" ? "#BA7517" : "#185FA5") : "var(--color-text-secondary)", cursor: "pointer", fontFamily: "inherit", fontWeight: role === r ? 500 : 400 }}>
              {r === "agro" ? "Agronomist" : "Admin"}
            </button>
          ))}
        </div>
      </div>
      {role === "agro"
        ? <AgronomistApp samples={samples} setSamples={setSamples} testTypes={testTypes} setTestTypes={setTestTypes} farmData={farmData} />
        : <AdminApp samples={samples} setSamples={setSamples} />
      }
    </div>
  );
}
