import React, { useState, useMemo, useEffect, useRef } from "react";
import {
  LayoutDashboard, ClipboardList, BarChart3, CheckCircle2, ShieldCheck,
  HardHat, Users, AlertTriangle, TrendingUp, FileSpreadsheet, FileText,
  Check, X, Plus, Filter, Trash2, Send, Pencil, ChevronDown, Gauge, UserCog,
  Boxes, UserPlus, PackageCheck, MapPin, Power, PowerOff, CalendarRange,
} from "lucide-react";
import {
  ResponsiveContainer, BarChart, Bar, LineChart, Line, XAxis, YAxis,
  CartesianGrid, Tooltip, Legend, ReferenceLine,
} from "recharts";
import * as XLSX from "xlsx";

/* ---------- Industrial HSE palette ---------- */
const C = {
  petrol: "#0B2A30", petrolLo: "#103943", steel: "#16505B",
  canvas: "#F2F4F3", panel: "#FFFFFF", line: "#E2E7E6",
  ink: "#0E1C20", sub: "#5C6B6C", amber: "#E68A0B", amberDeep: "#C2740A", amberSoft: "#FBE8C9",
  hire: "#DC2626", ok: "#15803D", surplus: "#2563EB",
};
const tint = (hex, alpha = "1A") => hex + alpha; // 8-digit hex tint of a base color
const mono = { fontFamily: "ui-monospace, SFMono-Regular, Menlo, monospace", fontVariantNumeric: "tabular-nums" };

const ROLES = [
  { key: "so",  name: "Safety Officer",        short: "SO"  },
  { key: "sso", name: "Senior Safety Officer", short: "SSO" },
  { key: "ss",  name: "Safety Supervisor",     short: "SS"  },
  { key: "sc",  name: "Safety Coordinator",    short: "SC"  },
  { key: "sm",  name: "Safety Manager",        short: "SM"  },
];
const ROLE_COLORS = { so: "#E68A0B", sso: "#16505B", ss: "#7C3AED", sc: "#0891B2", sm: "#475569" };
const AREAS = ["Area A", "Area B", "Area C"]; // used for seeding only
/* Settings catalog — managed in the Areas tab; active entries feed the New Distribution dropdown */
const AREA_CATALOG_DEFAULT = [
  { id: 1, name: "Area A", code: "AR-A", description: "Process / main construction area", status: "Active" },
  { id: 2, name: "Area B", code: "AR-B", description: "Civil works zone", status: "Active" },
  { id: 3, name: "Area C", code: "AR-C", description: "E&I works zone", status: "Active" },
];
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const MON_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const YEARS = [2024, 2025, 2026, 2027, 2028, 2029, 2030];
const ROLE_LIST = ["Project Manager", "Safety Manager", "Admin"];
const blank = () => ROLES.reduce((o, r) => ((o[r.key] = 0), o), {});
const monthLabel = (year, monthIdx) => `${MON_SHORT[monthIdx]} ${year}`;

/* ---------- Date / week helpers (weeks generated dynamically when needed) ---------- */
const daysInMonth = (year, monthIdx) => new Date(year, monthIdx + 1, 0).getDate();
/* Dynamic calendar weeks for a month — NOT a fixed 1..8. Used only if weekly planning is added later. */
function weeksOfMonth(year, monthIdx) {
  const last = daysInMonth(year, monthIdx);
  const weeks = []; let start = 1;
  while (start <= last) {
    const startDow = new Date(year, monthIdx, start).getDay(); // 0=Sun
    const end = Math.min(start + (6 - startDow), last);        // end on Saturday or month end
    weeks.push({ label: `${MON_SHORT[monthIdx]} ${start}–${end}`, start, end });
    start = end + 1;
  }
  return weeks;
}

/* ---------- Seed: full-year monthly distribution (year + month, no fixed weeks) ---------- */
const POOL_DEFAULT = { so: 40, sso: 12, ss: 5, sc: 2, sm: 1 };
function seedDistributions() {
  const base = {
    "Area A": { so: 15, sso: 4, ss: 1, sc: 1, sm: 1 },
    "Area B": { so: 12, sso: 3, ss: 1, sc: 0, sm: 0 },
    "Area C": { so: 18, sso: 6, ss: 2, sc: 1, sm: 0 },
  };
  // monthly intensity curve across the year — June (idx 5) is the peak (1.0)
  const monthMult = [0.35, 0.45, 0.6, 0.75, 0.9, 1.0, 0.92, 0.8, 0.66, 0.5, 0.4, 0.3];
  const year = 2026, today = new Date(2026, 5, 16); // project "now"
  let id = 1; const recs = [];
  for (let m = 0; m < 12; m++) {
    const ref = new Date(year, m, 1);
    const status = ref < new Date(today.getFullYear(), today.getMonth(), 1) ? "Approved"
      : m === today.getMonth() ? "Submitted" : "Draft";
    AREAS.forEach((area) => {
      const required = {};
      ROLES.forEach((r) => { required[r.key] = Math.round(base[area][r.key] * monthMult[m]); });
      recs.push({
        id: id++, year, month: m, area,
        required, notes: "", status,
        submittedBy: status === "Draft" ? null : "Project Manager",
        approvedBy: status === "Approved" ? "Safety Manager" : null,
      });
    });
  }
  return recs;
}

/* ---------- Permissions ---------- */
const canEditPool = (role) => role === "Admin" || role === "Safety Manager";
const canEditReq = (role, st) => role === "Admin" || (role === "Project Manager" && (st === "Draft" || st === "Rejected"));
const canSubmit = (role, st) => (role === "Admin" || role === "Project Manager") && (st === "Draft" || st === "Rejected");
const canApprove = (role, st) => (role === "Admin" || role === "Safety Manager") && st === "Submitted";
const canDelete = (role) => role === "Admin";
const canManageAreas = (role) => role === "Admin";

/* ============================================================
   BACKEND ADAPTER — single integration point.
   The module updates local state optimistically for instant UI;
   these methods persist each change to YOUR existing backend/DB.
   Replace each body with your app's API/data layer (examples shown).
   While bodies are empty it runs purely in-memory (preview mode).
   ============================================================ */
const db = {
  async load() {
    // return await api.get("/smp/state"); // -> { pool, areas, records }
    return null; // null => keep seeded demo data
  },
  async saveDistribution(rec) { /* await api[rec._new ? "post" : "put"]("/smp/distributions", rec); */ },
  async deleteDistribution(id) { /* await api.delete(`/smp/distributions/${id}`); */ },
  async savePool(pool) { /* await api.put("/smp/available-manpower", pool); */ },
  async saveArea(a) { /* await api[a._new ? "post" : "put"]("/smp/areas", a); */ },
  async deleteArea(id) { /* await api.delete(`/smp/areas/${id}`); */ },
};

/* ---------- Status: Available vs Required ---------- */
function gapState(gap) {
  if (gap < 0) return { label: "Need Hiring", color: C.hire, bg: "#FCE9E9" };
  if (gap === 0) return { label: "OK", color: C.ok, bg: "#E6F4EA" };
  return { label: "Surplus", color: C.surplus, bg: "#E7EEFC" };
}
const resultText = (gap) => (gap < 0 ? `Hire ${-gap}` : gap > 0 ? `Surplus ${gap}` : "Balanced");
const sum = (arr, f) => arr.reduce((a, x) => a + f(x), 0);

/* ===================================================================== */
export default function SafetyManpowerPlanning() {
  const [role, setRole] = useState("Safety Manager");
  const [pool, setPool] = useState(POOL_DEFAULT);
  const [records, setRecords] = useState(seedDistributions);
  const [areas, setAreas] = useState(AREA_CATALOG_DEFAULT);
  const [areaForm, setAreaForm] = useState(null);
  const [view, setView] = useState("dashboard");
  const [filters, setFilters] = useState({ year: 2026, month: "All", area: [], role: "All" });
  const [form, setForm] = useState(null);
  const [toast, setToast] = useState(null);
  const [roleMenu, setRoleMenu] = useState(false);

  const ping = (m) => { setToast(m); setTimeout(() => setToast(null), 2200); };
  const set = (k, v) => setFilters((f) => ({ ...f, [k]: v }));
  const shownRoles = filters.role === "All" ? ROLES : ROLES.filter((r) => r.name === filters.role);
  const yearsPresent = useMemo(() => Array.from(new Set(records.map((r) => r.year))).sort((a, b) => a - b), [records]);

  /* scope = year/area (month drives the comparison, like the old week dimension) */
  const scope = useMemo(() => records.filter((r) =>
    (filters.year === "All" || r.year === Number(filters.year)) &&
    (filters.area.length === 0 || filters.area.includes(r.area))
  ), [records, filters.year, filters.area]);

  /* required per role for each month-in-scope, keyed "year-monthIdx" */
  const monthlyReq = useMemo(() => {
    const map = {};
    scope.forEach((r) => {
      const k = `${r.year}-${r.month}`;
      map[k] = map[k] || { year: r.year, month: r.month, ...blank() };
      ROLES.forEach((ro) => { map[k][ro.key] += r.required[ro.key]; });
    });
    return map;
  }, [scope]);
  const monthsInScope = useMemo(() => Object.values(monthlyReq).sort((a, b) => (a.year - b.year) || (a.month - b.month)), [monthlyReq]);
  const peakMode = filters.month === "All";

  /* Requirement per role = chosen month, or PEAK monthly demand across the year */
  const hiringRows = useMemo(() => ROLES.map((r) => {
    let required = 0, when = "—";
    if (peakMode) {
      monthsInScope.forEach((m) => { if (m[r.key] > required) { required = m[r.key]; when = monthLabel(m.year, m.month); } });
    } else {
      const yr = filters.year === "All" ? null : Number(filters.year);
      monthsInScope.forEach((m) => { if (m.month === Number(filters.month) && (yr == null || m.year === yr) && m[r.key] > required) { required = m[r.key]; when = monthLabel(m.year, m.month); } });
      if (when === "—") when = monthLabel(yr || (yearsPresent[0] || 2026), Number(filters.month));
    }
    const available = pool[r.key];
    return { ...r, available, required, when, gap: available - required };
  }), [monthsInScope, peakMode, filters.month, filters.year, pool, yearsPresent]);

  const rowsShown = filters.role === "All" ? hiringRows : hiringRows.filter((r) => r.name === filters.role);
  const totalAvailable = sum(rowsShown, (r) => r.available);
  const totalRequired = sum(rowsShown, (r) => r.required);
  const totalHiring = sum(rowsShown, (r) => Math.max(0, -r.gap));
  const totalSurplus = sum(rowsShown, (r) => Math.max(0, r.gap));
  const netGap = totalAvailable - totalRequired;
  const pending = scope.filter((r) => r.status === "Submitted").length;

  /* distribution by area (within scope; selected month if any, else whole year) */
  const byArea = useMemo(() => {
    const mi = peakMode ? null : Number(filters.month);
    const map = {};
    scope.forEach((r) => {
      if (mi != null && r.month !== mi) return;
      map[r.area] = map[r.area] || { area: r.area, total: 0 };
      shownRoles.forEach((ro) => { map[r.area][ro.key] = (map[r.area][ro.key] || 0) + r.required[ro.key]; map[r.area].total += r.required[ro.key]; });
    });
    return Object.values(map);
  }, [scope, peakMode, filters.month, shownRoles]);

  /* monthly trend across the year vs available pool capacity */
  const poolTotal = sum(shownRoles, (r) => pool[r.key]);
  const trend = useMemo(() => {
    const byMonth = {};
    scope.forEach((r) => { byMonth[r.month] = byMonth[r.month] || 0; byMonth[r.month] += sum(shownRoles, (ro) => r.required[ro.key]); });
    return MON_SHORT.map((m, i) => ({ month: m, Required: byMonth[i] || 0 }));
  }, [scope, shownRoles]);

  const reqVsAvl = rowsShown.map((r) => ({ name: r.short, Available: r.available, Required: r.required }));

  /* mutations */
  const upd = (id, patch) => setRecords((rs) => rs.map((r) => (r.id === id ? { ...r, ...patch } : r)));
  const submit = (id) => { upd(id, { status: "Submitted", submittedBy: role }); db.saveDistribution({ id, status: "Submitted" }); ping("Distribution submitted"); };
  const approve = (id) => { upd(id, { status: "Approved", approvedBy: role }); db.saveDistribution({ id, status: "Approved" }); ping("Distribution approved"); };
  const reject = (id) => { upd(id, { status: "Rejected" }); db.saveDistribution({ id, status: "Rejected" }); ping("Returned to planner"); };
  const remove = (id) => { setRecords((rs) => rs.filter((r) => r.id !== id)); db.deleteDistribution(id); ping("Record deleted"); };
  const openNew = () => setForm({ id: null, year: (filters.year === "All" ? 2026 : Number(filters.year)), month: (filters.month === "All" ? new Date(2026, 5, 16).getMonth() : Number(filters.month)), area: (activeAreas[0]?.name) || AREAS[0], required: blank(), notes: "" });
  const openEdit = (r) => setForm({ ...r, required: { ...r.required }, notes: r.notes || "" });
  const saveForm = () => {
    if (form.id == null) {
      const nid = Math.max(0, ...records.map((r) => r.id)) + 1;
      const rec = { ...form, id: nid, status: "Draft", submittedBy: null, approvedBy: null };
      setRecords((rs) => [...rs, rec]); db.saveDistribution({ ...rec, _new: true }); ping("Distribution created");
    } else {
      const patch = { year: form.year, month: form.month, area: form.area, required: form.required, notes: form.notes };
      upd(form.id, patch); db.saveDistribution({ id: form.id, ...patch }); ping("Distribution updated");
    }
    setForm(null);
  };

  /* area catalog (Settings) */
  const activeAreas = useMemo(() => areas.filter((a) => a.status === "Active"), [areas]);
  const openNewArea = () => setAreaForm({ id: null, name: "", code: "", description: "", status: "Active" });
  const openEditArea = (a) => setAreaForm({ ...a });
  const saveArea = () => {
    const name = areaForm.name.trim(), code = areaForm.code.trim();
    if (!name || !code) { ping("Area name and code are required"); return; }
    if (areaForm.id == null) {
      const nid = Math.max(0, ...areas.map((a) => a.id)) + 1;
      const a = { ...areaForm, id: nid, name, code };
      setAreas((as) => [...as, a]); db.saveArea({ ...a, _new: true }); ping("Area added");
    } else {
      const a = { ...areaForm, name, code };
      setAreas((as) => as.map((x) => (x.id === a.id ? a : x))); db.saveArea(a); ping("Area updated");
    }
    setAreaForm(null);
  };
  const toggleArea = (id) => setAreas((as) => as.map((a) => { if (a.id !== id) return a; const u = { ...a, status: a.status === "Active" ? "Inactive" : "Active" }; db.saveArea(u); return u; }));
  const deleteArea = (id) => { setAreas((as) => as.filter((a) => a.id !== id)); db.deleteArea(id); ping("Area deleted"); };

  /* load from backend on mount (keeps seed if db.load returns null) */
  useEffect(() => { (async () => { const s = await db.load(); if (s) { s.pool && setPool(s.pool); s.areas && setAreas(s.areas); s.records && setRecords(s.records); } })(); }, []);
  /* persist available pool when it changes (skips initial mount) */
  const mounted = useRef(false);
  useEffect(() => { if (mounted.current) db.savePool(pool); }, [pool]);
  useEffect(() => { mounted.current = true; }, []);

  const exportExcel = () => {
    try {
      const rows = hiringRows.map((r) => ({
        Role: r.name,
        "Available (pool)": r.available,
        Scope: peakMode ? `Peak ${r.when}` : r.when,
        Required: r.required,
        Gap: r.gap,
        Status: gapState(r.gap).label,
        Action: resultText(r.gap),
      }));
      const ws = XLSX.utils.json_to_sheet(rows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Hiring Analysis");
      XLSX.writeFile(wb, "Safety_Manpower_Hiring_Analysis.xlsx");
      ping("Exported to Excel");
    } catch (e) { ping("Excel export unavailable in preview"); }
  };
  const exportPDF = () => { ping("Use print dialog → Save as PDF"); setTimeout(() => window.print(), 400); };

  const scopeLabel = peakMode ? "Peak monthly demand" : `${MONTHS[Number(filters.month)]} ${filters.year === "All" ? "" : filters.year}`.trim();

  return (
    <div style={{ background: C.canvas, color: C.ink, minHeight: "100vh", fontFamily: "Inter, system-ui, sans-serif" }}>
      <style>{`
        @media print { .no-print{display:none !important;} .print-full{box-shadow:none !important;} }
        select:focus,input:focus,textarea:focus,button:focus-visible{outline:2px solid ${C.amber};outline-offset:1px;}
        @media (prefers-reduced-motion: reduce){*{transition:none !important;}}
        .smp-icon-btn,.smp-btn,.smp-tab,.smp-nav-btn{transition:background .15s ease,border-color .15s ease,color .15s ease,box-shadow .15s ease;}
        .smp-icon-btn:hover{background:${C.canvas} !important;border-color:#C7D0CF !important;}
        .smp-btn:hover{filter:brightness(.95);}
        .smp-row:hover{background:#FAFBFB;}
        select.smp-select,input.smp-input,textarea.smp-input{transition:border-color .15s ease,box-shadow .15s ease;}
        select.smp-select:hover,input.smp-input:hover{border-color:#C7D0CF;}
        @media (max-width: 720px){
          .smp-main{padding:14px !important;}
          .smp-rail{padding-left:14px !important;padding-right:14px !important;}
          .smp-brand-sub{display:none;}
        }
      `}</style>

      {/* command rail */}
      <header className="no-print" style={{ background: C.petrol, color: "#EAF1F0" }}>
        <div style={{ maxWidth: 1280, margin: "0 auto", padding: "0 20px" }} className="smp-rail flex items-center justify-between h-16">
          <div className="flex items-center gap-3">
            <div className="flex items-center justify-center rounded-lg" style={{ width: 38, height: 38, background: C.amber }}><HardHat size={22} color={C.petrol} /></div>
            <div className="leading-tight">
              <div style={{ fontSize: 15, fontWeight: 700, letterSpacing: -0.2 }}>Safety Manpower Planning</div>
              <div className="smp-brand-sub" style={{ fontSize: 11, color: "#8FB0AE", letterSpacing: 1.5, textTransform: "uppercase" }}>Available → Distribute → Hire</div>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <button onClick={exportExcel} className="smp-btn flex items-center gap-2 rounded-lg" style={{ background: C.petrolLo, color: "#DCE8E7", padding: "8px 13px", fontSize: 13, fontWeight: 500, cursor: "pointer" }}><FileSpreadsheet size={15} /> Excel</button>
            <button onClick={exportPDF} className="smp-btn flex items-center gap-2 rounded-lg" style={{ background: C.petrolLo, color: "#DCE8E7", padding: "8px 13px", fontSize: 13, fontWeight: 500, cursor: "pointer" }}><FileText size={15} /> PDF</button>
            <div className="relative">
              <button onClick={() => setRoleMenu((v) => !v)} className="smp-btn flex items-center gap-2 rounded-lg" style={{ background: C.amber, color: C.petrol, padding: "8px 13px", fontSize: 13, fontWeight: 600, cursor: "pointer" }}><UserCog size={15} /> {role} <ChevronDown size={14} /></button>
              {roleMenu && (
                <div className="absolute right-0 mt-1 rounded-md overflow-hidden z-20" style={{ background: "#fff", border: `1px solid ${C.line}`, minWidth: 190, boxShadow: "0 10px 30px rgba(0,0,0,.18)" }}>
                  {ROLE_LIST.map((r) => <button key={r} onClick={() => { setRole(r); setRoleMenu(false); ping(`Signed in as ${r}`); }} className="block w-full text-left" style={{ padding: "9px 13px", fontSize: 13, color: r === role ? C.amber : C.ink, fontWeight: r === role ? 700 : 500 }}>{r}</button>)}
                </div>
              )}
            </div>
          </div>
        </div>
        <nav style={{ borderTop: "1px solid rgba(255,255,255,.08)" }}>
          <div style={{ maxWidth: 1280, margin: "0 auto", padding: "0 12px" }} className="smp-rail flex gap-1 flex-wrap">
            {[
              { k: "dashboard", label: "Dashboard", icon: LayoutDashboard },
              { k: "pool", label: "Available Manpower", icon: Boxes },
              { k: "distribution", label: "Distribution", icon: ClipboardList },
              { k: "hiring", label: "Hiring Analysis", icon: UserPlus },
              { k: "year", label: "Year View", icon: CalendarRange },
              { k: "approvals", label: "Approvals", icon: CheckCircle2, badge: pending },
              { k: "areas", label: "Areas", icon: MapPin },
            ].map((t) => {
              const on = view === t.k;
              return <button key={t.k} onClick={() => setView(t.k)} className="smp-nav-btn flex items-center gap-2" style={{ padding: "13px 15px", fontSize: 13.5, fontWeight: on ? 700 : 500, color: on ? "#fff" : "#9FBAB8", borderBottom: on ? `2px solid ${C.amber}` : "2px solid transparent" }}>
                <t.icon size={16} /> {t.label}{t.badge ? <span style={{ background: C.amber, color: C.petrol, fontSize: 10, fontWeight: 800, borderRadius: 9, padding: "1px 6px" }}>{t.badge}</span> : null}
              </button>;
            })}
          </div>
        </nav>
      </header>

      <main style={{ maxWidth: 1280, margin: "0 auto", padding: 24 }} className="smp-main">
        {/* scope filters */}
        <div className="no-print rounded-xl flex flex-wrap items-end gap-3 mb-6" style={{ background: C.panel, border: `1px solid ${C.line}`, padding: "14px 16px", boxShadow: "0 1px 2px rgba(16,40,45,.04)" }}>
          <div className="flex items-center gap-1.5 self-center" style={{ color: C.petrol, fontSize: 11, fontWeight: 700, letterSpacing: 0.6, textTransform: "uppercase", marginRight: 2 }}><Filter size={14} color={C.amber} /> Scope</div>
          {[
            { k: "year", label: "Year", opts: ["All", ...(yearsPresent.length ? yearsPresent : [2026])], numeric: true },
            { k: "month", label: "Month", opts: ["All", 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11], numeric: true, monthLabels: true },
            { k: "role", label: "Role", opts: ["All", ...ROLES.map((r) => r.name)] },
          ].map((f) => (
            <label key={f.k} className="flex flex-col gap-1">
              <span style={{ fontSize: 10.5, fontWeight: 700, color: C.sub, textTransform: "uppercase", letterSpacing: 0.5 }}>{f.label}</span>
              <select value={filters[f.k]} onChange={(e) => set(f.k, e.target.value === "All" ? "All" : (f.numeric ? Number(e.target.value) : e.target.value))} className="smp-select rounded-lg" style={{ border: `1px solid ${C.line}`, background: "#fff", padding: "8px 10px", fontSize: 13, color: C.ink, minWidth: 120 }}>
                {f.opts.map((o) => <option key={o} value={o}>{o === "All" ? (f.k === "month" ? "All (peak)" : f.k === "year" ? "All years" : "All") : f.monthLabels ? MONTHS[o] : o}</option>)}
              </select>
            </label>
          ))}
          <label className="flex flex-col gap-1">
            <span style={{ fontSize: 10.5, fontWeight: 700, color: C.sub, textTransform: "uppercase", letterSpacing: 0.5 }}>Areas</span>
            <MultiSelect label="Areas" options={areas.map((a) => a.name)} selected={filters.area}
              onToggle={(name) => setFilters((f) => ({ ...f, area: f.area.includes(name) ? f.area.filter((x) => x !== name) : [...f.area, name] }))}
              onClear={() => setFilters((f) => ({ ...f, area: [] }))} />
          </label>
          {(filters.area.length > 0 || ["year", "month", "role"].some((k) => filters[k] !== "All")) && <button onClick={() => setFilters({ year: "All", month: "All", area: [], role: "All" })} className="self-center" style={{ fontSize: 12, color: C.amber, fontWeight: 700, padding: "8px 4px" }}>Clear all</button>}
          <span className="ml-auto self-center" style={{ fontSize: 12, color: C.sub }}>Comparing pool against <strong style={{ color: C.petrol }}>{scopeLabel}</strong></span>
        </div>

        {view === "dashboard" && <Dashboard {...{ totalAvailable, totalRequired, totalHiring, totalSurplus, netGap, pending, reqVsAvl, trend, poolTotal, byArea, rowsShown, scopeLabel, peakMode }} />}
        {view === "pool" && <PoolEditor {...{ pool, setPool, role, ping, hiringRows: rowsShown }} />}
        {view === "distribution" && <Distribution {...{ records: scope, role, openNew, openEdit, submit, remove, shownRoles, filters, byArea }} />}
        {view === "hiring" && <Hiring {...{ rows: rowsShown, totalAvailable, totalRequired, totalHiring, totalSurplus, netGap, scopeLabel, peakMode, byArea, shownRoles }} />}
        {view === "year" && <YearView {...{ records, areas, filters }} />}
        {view === "approvals" && <Approvals {...{ records: scope, role, approve, reject, submit }} />}
        {view === "areas" && <AreasSettings {...{ areas, role, records, openNewArea, openEditArea, toggleArea, deleteArea }} />}
      </main>

      {form && <DistributionEditor form={form} setForm={setForm} role={role} pool={pool} activeAreas={activeAreas} onSave={saveForm} onClose={() => setForm(null)} />}
      {areaForm && <AreaEditor form={areaForm} setForm={setAreaForm} onSave={saveArea} onClose={() => setAreaForm(null)} />}
      {toast && <div className="no-print" style={{ position: "fixed", bottom: 22, left: "50%", transform: "translateX(-50%)", background: C.petrol, color: "#fff", padding: "11px 18px", borderRadius: 8, fontSize: 13.5, boxShadow: "0 8px 30px rgba(0,0,0,.25)", zIndex: 60 }}>{toast}</div>}
    </div>
  );
}

/* ===================== Dashboard ===================== */
function Dashboard({ totalAvailable, totalRequired, totalHiring, totalSurplus, netGap, pending, reqVsAvl, trend, poolTotal, byArea, rowsShown, scopeLabel, peakMode }) {
  const net = gapState(netGap);
  const cards = [
    { label: "Total Available", value: totalAvailable, sub: "project pool", icon: Boxes, accent: C.steel },
    { label: "Total Required", value: totalRequired, sub: scopeLabel.toLowerCase(), icon: ClipboardList, accent: C.amber },
    { label: "Total Hiring Need", value: totalHiring, sub: "people to recruit", icon: UserPlus, accent: C.hire },
    { label: "Total Surplus", value: totalSurplus, sub: "spare capacity", icon: PackageCheck, accent: C.surplus },
    { label: "Net Position", value: (netGap > 0 ? "+" : "") + netGap, sub: net.label, icon: Gauge, accent: net.color },
    { label: "Pending Approvals", value: pending, sub: "awaiting review", icon: ShieldCheck, accent: C.amber },
  ];
  return (
    <div>
      <div className="grid gap-4 mb-6" style={{ gridTemplateColumns: "repeat(auto-fit,minmax(190px,1fr))" }}>
        {cards.map((c) => (
          <div key={c.label} className="rounded-xl print-full" style={{ background: C.panel, border: `1px solid ${C.line}`, padding: 18, position: "relative", overflow: "hidden", boxShadow: "0 1px 2px rgba(16,40,45,.04)" }}>
            <div style={{ position: "absolute", left: 0, top: 0, bottom: 0, width: 4, background: c.accent }} />
            <div className="flex items-start justify-between">
              <span style={{ fontSize: 11, fontWeight: 700, letterSpacing: 0.5, textTransform: "uppercase", color: C.sub, maxWidth: 120, lineHeight: 1.3 }}>{c.label}</span>
              <span className="flex items-center justify-center rounded-lg" style={{ width: 34, height: 34, background: tint(c.accent, "16"), flexShrink: 0 }}><c.icon size={17} color={c.accent} /></span>
            </div>
            <div style={{ ...mono, fontSize: 32, fontWeight: 700, color: c.accent, marginTop: 12, lineHeight: 1 }}>{c.value}</div>
            <div style={{ fontSize: 12, color: C.sub, marginTop: 6 }}>{c.sub}</div>
          </div>
        ))}
      </div>

      <div className="grid gap-5" style={{ gridTemplateColumns: "repeat(auto-fit,minmax(320px,1fr))" }}>
        <Panel title="Available vs Required by Role" icon={BarChart3}>
          <ResponsiveContainer width="100%" height={290}>
            <BarChart data={reqVsAvl} margin={{ top: 8, right: 8, left: -10, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.line} vertical={false} />
              <XAxis dataKey="name" tick={{ fontSize: 12, fill: C.sub }} /><YAxis tick={{ fontSize: 12, fill: C.sub }} />
              <Tooltip contentStyle={{ borderRadius: 8, border: `1px solid ${C.line}`, fontSize: 13 }} /><Legend wrapperStyle={{ fontSize: 12 }} />
              <Bar dataKey="Available" fill={C.steel} radius={[3, 3, 0, 0]} />
              <Bar dataKey="Required" fill={C.amber} radius={[3, 3, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </Panel>
        <Panel title="Monthly Manpower Trend" icon={TrendingUp}>
          <ResponsiveContainer width="100%" height={290}>
            <LineChart data={trend} margin={{ top: 8, right: 12, left: -10, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.line} vertical={false} />
              <XAxis dataKey="month" tick={{ fontSize: 12, fill: C.sub }} /><YAxis tick={{ fontSize: 12, fill: C.sub }} />
              <Tooltip contentStyle={{ borderRadius: 8, border: `1px solid ${C.line}`, fontSize: 13 }} /><Legend wrapperStyle={{ fontSize: 12 }} />
              <ReferenceLine y={poolTotal} stroke={C.steel} strokeDasharray="6 4" label={{ value: "Available capacity", fontSize: 11, fill: C.steel, position: "insideTopRight" }} />
              <Line type="monotone" dataKey="Required" stroke={C.amber} strokeWidth={2.5} dot={{ r: 3 }} />
            </LineChart>
          </ResponsiveContainer>
        </Panel>
      </div>

      <div className="grid gap-5 mt-5" style={{ gridTemplateColumns: "repeat(auto-fit,minmax(320px,1fr))" }}>
        <Panel title={`Hiring Need by Role — ${scopeLabel}`} icon={UserPlus}>
          <HiringTable rows={rowsShown} peakMode={peakMode} compact />
        </Panel>
        <Panel title="Distribution by Area" icon={Boxes}>
          <ResponsiveContainer width="100%" height={250}>
            <BarChart data={byArea} margin={{ top: 8, right: 8, left: -10, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.line} vertical={false} />
              <XAxis dataKey="area" tick={{ fontSize: 12, fill: C.sub }} /><YAxis tick={{ fontSize: 12, fill: C.sub }} />
              <Tooltip contentStyle={{ borderRadius: 8, border: `1px solid ${C.line}`, fontSize: 13 }} /><Legend wrapperStyle={{ fontSize: 12 }} />
              {ROLES.map((r) => <Bar key={r.key} dataKey={r.key} name={r.short} stackId="a" fill={ROLE_COLORS[r.key]} />)}
            </BarChart>
          </ResponsiveContainer>
        </Panel>
      </div>
    </div>
  );
}

/* ===================== Available pool editor ===================== */
function PoolEditor({ pool, setPool, role, ping, hiringRows }) {
  const editable = canEditPool(role);
  const total = ROLES.reduce((a, r) => a + pool[r.key], 0);
  return (
    <Panel title="Total Available Safety Manpower" icon={Boxes} desc="Step 1 — set the project's actual headcount per role. Every hiring calculation starts here."
      action={<span className="no-print" style={{ fontSize: 11, fontWeight: 600, color: editable ? C.ok : C.sub, background: editable ? "#E7F5EC" : "#EEF1F0", padding: "5px 11px", borderRadius: 999 }}>{editable ? `Editable as ${role}` : "Read-only for your role"}</span>}>
      <div className="grid gap-3" style={{ gridTemplateColumns: "repeat(auto-fit,minmax(160px,1fr))" }}>
        {ROLES.map((r) => (
          <div key={r.key} className="rounded-xl" style={{ border: `1px solid ${C.line}`, padding: 16, background: editable ? "#fff" : "#FAFBFB" }}>
            <div className="flex items-center gap-2" style={{ fontSize: 12.5, fontWeight: 600, color: C.ink }}><span style={{ width: 8, height: 8, borderRadius: 2, background: ROLE_COLORS[r.key], flexShrink: 0 }} />{r.name}</div>
            <input type="number" min={0} disabled={!editable} value={pool[r.key]}
              onChange={(e) => setPool((p) => ({ ...p, [r.key]: Math.max(0, Number(e.target.value) || 0) }))}
              className="smp-input" style={{ width: "100%", marginTop: 10, textAlign: "center", border: `1px solid ${C.line}`, borderRadius: 10, padding: "10px", fontSize: 24, ...mono, fontWeight: 700, background: editable ? "#fff" : "#F1F3F2", color: editable ? C.ink : C.sub }} />
          </div>
        ))}
      </div>
      <div className="rounded-xl mt-4 flex items-center justify-between" style={{ background: C.petrol, color: "#fff", padding: "16px 20px" }}>
        <span style={{ fontSize: 13.5, fontWeight: 600 }}>Total available safety personnel</span>
        <span style={{ ...mono, fontSize: 28, fontWeight: 700, color: C.amber }}>{total}</span>
      </div>
    </Panel>
  );
}

/* ===================== Distribution ===================== */
function Distribution({ records, role, openNew, openEdit, submit, remove, shownRoles, filters, byArea }) {
  return (
    <div>
      <Panel title="Monthly Manpower Distribution" icon={ClipboardList} desc="Step 2 — distribute required manpower by year, month and area. Rolled up into the monthly requirement."
        action={(canEditReq(role, "Draft") || role === "Admin") && <button onClick={openNew} className="smp-btn no-print flex items-center gap-1.5 rounded-lg" style={{ background: C.amber, color: C.petrol, padding: "9px 14px", fontSize: 13, fontWeight: 600, cursor: "pointer" }}><Plus size={16} /> New distribution</button>}>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse" }}>
            <thead><tr>
              <Th>Month</Th><Th>Area</Th>
              {shownRoles.map((r) => <Th key={r.key} center title={r.name}>{r.short}</Th>)}
              <Th center>Total</Th><Th center>Status</Th><Th center>Actions</Th>
            </tr></thead>
            <tbody>
              {records.length === 0 && <tr><td colSpan={shownRoles.length + 5} style={{ padding: 28, textAlign: "center", color: C.sub, fontSize: 13 }}>No distributions match the current scope.</td></tr>}
              {[...records].sort((a, b) => (a.year - b.year) || (a.month - b.month)).map((r) => {
                const tot = ROLES.reduce((a, x) => a + r.required[x.key], 0);
                return (
                  <tr key={r.id} className="smp-row" style={{ borderTop: `1px solid ${C.line}` }}>
                    <Td mono><strong>{MON_SHORT[r.month]} {r.year}</strong>{r.notes ? <div style={{ fontSize: 11, color: C.sub, fontFamily: "Inter, system-ui, sans-serif", fontWeight: 400, marginTop: 2 }}>{r.notes}</div> : null}</Td>
                    <Td>{r.area}</Td>
                    {shownRoles.map((ro) => <td key={ro.key} style={{ padding: "12px 14px", textAlign: "center", ...mono, fontWeight: 600, color: r.required[ro.key] ? C.ink : "#C2CCCB" }}>{r.required[ro.key] || "·"}</td>)}
                    <Td center mono><strong>{tot}</strong></Td>
                    <Td center><StatusPill status={r.status} /></Td>
                    <Td center>
                      <div className="no-print flex items-center justify-center gap-1.5">
                        {canEditReq(role, r.status) && <IconBtn icon={Pencil} onClick={() => openEdit(r)} title="Edit" />}
                        {canSubmit(role, r.status) && <IconBtn icon={Send} onClick={() => submit(r.id)} title="Submit" color={C.surplus} />}
                        {canDelete(role) && <IconBtn icon={Trash2} onClick={() => remove(r.id)} title="Delete" color={C.hire} />}
                        {!canEditReq(role, r.status) && !canSubmit(role, r.status) && !canDelete(role) && <span style={{ color: C.sub }}>—</span>}
                      </div>
                    </Td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </Panel>
    </div>
  );
}

/* ===================== Hiring analysis ===================== */
function Hiring({ rows, totalAvailable, totalRequired, totalHiring, totalSurplus, netGap, scopeLabel, peakMode, byArea, shownRoles }) {
  return (
    <div>
      <div className="grid gap-3 mb-4" style={{ gridTemplateColumns: "repeat(auto-fit,minmax(200px,1fr))" }}>
        {[
          { l: "Available", v: totalAvailable, c: C.steel }, { l: "Required (" + scopeLabel.toLowerCase() + ")", v: totalRequired, c: C.amber },
          { l: "Need to hire", v: totalHiring, c: C.hire }, { l: "Surplus", v: totalSurplus, c: C.surplus },
        ].map((s) => (
          <div key={s.l} className="rounded-lg" style={{ background: C.panel, border: `1px solid ${C.line}`, borderLeft: `4px solid ${s.c}`, padding: 14 }}>
            <div style={{ fontSize: 11.5, fontWeight: 700, color: C.sub, textTransform: "uppercase", letterSpacing: 0.5 }}>{s.l}</div>
            <div style={{ ...mono, fontSize: 26, fontWeight: 700, color: s.c, marginTop: 4 }}>{s.v}</div>
          </div>
        ))}
      </div>
      <Panel title={`Hiring Analysis — Available vs ${scopeLabel}`} icon={UserPlus}>
        {peakMode && <div className="flex items-start gap-2 rounded-md mb-3" style={{ background: C.amberSoft, border: `1px solid ${C.amber}`, padding: "9px 12px", fontSize: 12.5, color: "#7A4A05" }}><AlertTriangle size={15} style={{ marginTop: 1, flexShrink: 0 }} />Showing <strong>peak monthly demand</strong> across the year — the headcount needed to cover the busiest month per role. Pick a specific month in the scope bar to evaluate a single month.</div>}
        <HiringTable rows={rows} peakMode={peakMode} />
      </Panel>
      <Panel title="Distribution by Area" icon={Boxes}>
        <ResponsiveContainer width="100%" height={280}>
          <BarChart data={byArea} margin={{ top: 8, right: 8, left: -10, bottom: 0 }}>
            <CartesianGrid strokeDasharray="3 3" stroke={C.line} vertical={false} />
            <XAxis dataKey="area" tick={{ fontSize: 12, fill: C.sub }} /><YAxis tick={{ fontSize: 12, fill: C.sub }} />
            <Tooltip contentStyle={{ borderRadius: 8, border: `1px solid ${C.line}`, fontSize: 13 }} /><Legend wrapperStyle={{ fontSize: 12 }} />
            {ROLES.map((r) => <Bar key={r.key} dataKey={r.key} name={r.short} stackId="a" fill={ROLE_COLORS[r.key]} />)}
          </BarChart>
        </ResponsiveContainer>
      </Panel>
    </div>
  );
}

function HiringTable({ rows, peakMode, compact }) {
  return (
    <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13.5 }}>
      <thead><tr style={{ background: C.canvas }}>
        <Th>Role</Th><Th center>Available</Th><Th center>Required{peakMode ? " (peak month)" : ""}</Th><Th center>Gap</Th>
        {!compact && <Th center>Action</Th>}<Th center>Status</Th>
      </tr></thead>
      <tbody>
        {rows.map((r) => {
          const s = gapState(r.gap);
          return (
            <tr key={r.key} style={{ borderTop: `1px solid ${C.line}` }}>
              <Td><strong>{r.name}</strong></Td>
              <Td center mono>{r.available}</Td>
              <Td center mono>{r.required}{peakMode && r.required > 0 ? <span style={{ fontSize: 10.5, color: C.sub }}> {r.when}</span> : null}</Td>
              <td style={{ textAlign: "center", ...mono, fontWeight: 700, color: s.color }}>{r.gap > 0 ? "+" : ""}{r.gap}</td>
              {!compact && <Td center><span style={{ ...mono, fontSize: 12.5, fontWeight: 700, color: s.color }}>{resultText(r.gap)}</span></Td>}
              <Td center><StatusPill status={s.label} /></Td>
            </tr>
          );
        })}
      </tbody>
    </table>
  );
}

/* ===================== Approvals ===================== */
function Approvals({ records, role, approve, reject, submit }) {
  const order = { Submitted: 0, Rejected: 1, Draft: 2, Approved: 3 };
  const sorted = [...records].sort((a, b) => order[a.status] - order[b.status] || (a.year - b.year) || (a.month - b.month));
  return (
    <Panel title="Approval Workflow" icon={CheckCircle2}>
      <p style={{ fontSize: 13, color: C.sub, marginBottom: 14 }}>Project Managers submit distributions; Safety Managers approve. Admins may override. Signed in as <strong style={{ color: C.amber }}>{role}</strong>.</p>
      <div className="grid gap-2.5">
        {sorted.map((r) => {
          const tot = ROLES.reduce((a, x) => a + r.required[x.key], 0);
          return (
            <div key={r.id} className="rounded-lg flex items-center justify-between flex-wrap gap-3" style={{ border: `1px solid ${C.line}`, padding: "13px 15px", background: C.panel }}>
              <div className="flex items-center gap-4">
                <div style={{ ...mono, fontSize: 15, fontWeight: 700, color: C.petrol, minWidth: 70 }}>{MON_SHORT[r.month]} {r.year}</div>
                <div><div style={{ fontSize: 13.5, fontWeight: 600 }}>{r.area}</div><div style={{ fontSize: 12, color: C.sub, ...mono }}>{tot} required</div></div>
              </div>
              <div className="flex items-center gap-3">
                <StatusPill status={r.status} />
                <div className="no-print flex gap-2">
                  {canSubmit(role, r.status) && <Btn onClick={() => submit(r.id)} icon={Send} label="Submit" tone="info" />}
                  {canApprove(role, r.status) && <Btn onClick={() => approve(r.id)} icon={Check} label="Approve" tone="ok" />}
                  {canApprove(role, r.status) && <Btn onClick={() => reject(r.id)} icon={X} label="Reject" tone="bad" />}
                  {!canSubmit(role, r.status) && !canApprove(role, r.status) && <span style={{ fontSize: 12, color: C.sub }}>No action</span>}
                </div>
              </div>
            </div>
          );
        })}
      </div>
    </Panel>
  );
}

/* ===================== Settings · Areas / Locations ===================== */
function AreasSettings({ areas, role, records, openNewArea, openEditArea, toggleArea, deleteArea }) {
  const admin = canManageAreas(role);
  const usage = (name) => records.filter((r) => r.area === name).length; // distributions referencing this area
  return (
    <Panel title="Areas / Locations" icon={MapPin} desc="Manage project work areas. Only Active areas appear in New Distribution."
      action={admin ? <button onClick={openNewArea} className="smp-btn no-print flex items-center gap-1.5 rounded-lg" style={{ background: C.amber, color: C.petrol, padding: "9px 14px", fontSize: 13, fontWeight: 600, cursor: "pointer" }}><Plus size={15} /> New area</button>
        : <span className="no-print" style={{ fontSize: 11, fontWeight: 600, color: C.sub, background: "#EEF1F0", padding: "5px 11px", borderRadius: 999 }}>Read-only — Admin manages areas</span>}>
      <div style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr>
            <Th>Area name</Th><Th>Code</Th><Th>Description</Th><Th center>In use</Th><Th center>Status</Th><Th center>Actions</Th>
          </tr></thead>
          <tbody>
            {areas.length === 0 && <tr><td colSpan={6} style={{ padding: 28, textAlign: "center", color: C.sub, fontSize: 13 }}>No areas defined yet. Click “New area” to add one.</td></tr>}
            {areas.map((a) => {
              const used = usage(a.name);
              return (
                <tr key={a.id} className="smp-row" style={{ borderTop: `1px solid ${C.line}` }}>
                  <Td><strong>{a.name}</strong></Td>
                  <Td mono>{a.code}</Td>
                  <Td><span style={{ color: C.sub }}>{a.description || "—"}</span></Td>
                  <Td center mono>{used || "·"}</Td>
                  <Td center><StatusPill status={a.status} /></Td>
                  <Td center>
                    <div className="no-print flex items-center justify-center gap-1.5">
                      {admin ? (
                        <>
                          <IconBtn icon={Pencil} onClick={() => openEditArea(a)} title="Edit" />
                          <IconBtn icon={a.status === "Active" ? PowerOff : Power} onClick={() => toggleArea(a.id)} title={a.status === "Active" ? "Deactivate" : "Activate"} color={a.status === "Active" ? C.amber : C.ok} />
                          <IconBtn icon={Trash2} onClick={() => { if (used) { if (!window.confirm(`${a.name} is used by ${used} distribution(s). Delete anyway?`)) return; } deleteArea(a.id); }} title="Delete" color={C.hire} />
                        </>
                      ) : <span style={{ color: C.sub }}>—</span>}
                    </div>
                  </Td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </Panel>
  );
}

function AreaEditor({ form, setForm, onSave, onClose }) {
  const f = (k, v) => setForm((s) => ({ ...s, [k]: v }));
  return (
    <div className="no-print" style={{ position: "fixed", inset: 0, background: "rgba(8,20,22,.5)", zIndex: 50, display: "flex", justifyContent: "flex-end" }} onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} style={{ width: 420, maxWidth: "100%", height: "100%", background: C.canvas, overflowY: "auto", boxShadow: "-10px 0 40px rgba(0,0,0,.2)" }}>
        <div style={{ background: C.petrol, color: "#fff", padding: "16px 20px" }} className="flex items-center justify-between">
          <div style={{ fontWeight: 700, fontSize: 15 }}>{form.id == null ? "New area" : `Edit ${form.name || "area"}`}</div>
          <button onClick={onClose}><X size={20} color="#fff" /></button>
        </div>
        <div style={{ padding: 20 }} className="grid gap-4">
          <Field label="Area name"><input value={form.name} onChange={(e) => f("name", e.target.value)} placeholder="e.g. Tank Farm" style={selStyle} /></Field>
          <Field label="Area code"><input value={form.code} onChange={(e) => f("code", e.target.value)} placeholder="e.g. TF-01" style={{ ...selStyle, ...mono }} /></Field>
          <Field label="Description"><textarea value={form.description} onChange={(e) => f("description", e.target.value)} rows={3} placeholder="Optional notes about this area / location" style={{ ...selStyle, resize: "vertical" }} /></Field>
          <Field label="Status">
            <div className="flex gap-2">
              {["Active", "Inactive"].map((s) => (
                <button key={s} onClick={() => f("status", s)} style={{ flex: 1, padding: "9px", borderRadius: 8, fontSize: 13.5, fontWeight: 600, border: `1px solid ${form.status === s ? (s === "Active" ? C.ok : C.sub) : C.line}`, background: form.status === s ? (s === "Active" ? "#E6F4EA" : "#EEF1F0") : "#fff", color: form.status === s ? (s === "Active" ? C.ok : C.sub) : C.ink }}>{s}</button>
              ))}
            </div>
          </Field>
          <div className="flex gap-2 mt-1">
            <button onClick={onSave} style={{ flex: 1, background: C.amber, color: C.petrol, fontWeight: 700, padding: 11, borderRadius: 8, fontSize: 14 }}>Save area</button>
            <button onClick={onClose} style={{ background: "#fff", border: `1px solid ${C.line}`, color: C.ink, padding: "11px 18px", borderRadius: 8, fontSize: 14 }}>Cancel</button>
          </div>
        </div>
      </div>
    </div>
  );
}

/* ===================== Distribution editor (required only) ===================== */
function DistributionEditor({ form, setForm, role, pool, activeAreas = [], onSave, onClose }) {
  const editReq = canEditReq(role, form.id == null ? "Draft" : (form.status || "Draft"));
  const upRow = (key, val) => setForm((f) => ({ ...f, required: { ...f.required, [key]: Math.max(0, Number(val) || 0) } }));
  const total = ROLES.reduce((a, r) => a + form.required[r.key], 0);
  // active areas, plus the record's current area if it has since been deactivated
  const areaOpts = Array.from(new Set([...activeAreas.map((a) => a.name), form.area].filter(Boolean)));
  return (
    <div className="no-print" style={{ position: "fixed", inset: 0, background: "rgba(8,20,22,.5)", zIndex: 50, display: "flex", justifyContent: "flex-end" }} onClick={onClose}>
      <div onClick={(e) => e.stopPropagation()} style={{ width: 440, maxWidth: "100%", height: "100%", background: C.canvas, overflowY: "auto", boxShadow: "-10px 0 40px rgba(0,0,0,.2)" }}>
        <div style={{ background: C.petrol, color: "#fff", padding: "16px 20px" }} className="flex items-center justify-between">
          <div style={{ fontWeight: 700, fontSize: 15 }}>{form.id == null ? "New distribution" : `Edit ${MONTHS[form.month]} ${form.year} · ${form.area}`}</div>
          <button onClick={onClose}><X size={20} color="#fff" /></button>
        </div>
        <div style={{ padding: 20 }}>
          <div className="grid gap-3 mb-4" style={{ gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))" }}>
            <Field label="Year"><select value={form.year} onChange={(e) => setForm((f) => ({ ...f, year: Number(e.target.value) }))} style={selStyle}>{YEARS.map((y) => <option key={y} value={y}>{y}</option>)}</select></Field>
            <Field label="Month"><select value={form.month} onChange={(e) => setForm((f) => ({ ...f, month: Number(e.target.value) }))} style={selStyle}>{MONTHS.map((m, i) => <option key={m} value={i}>{m}</option>)}</select></Field>
            <div style={{ gridColumn: "1 / -1" }}><Field label="Area"><select value={form.area} onChange={(e) => setForm((f) => ({ ...f, area: e.target.value }))} style={selStyle}>{areaOpts.map((a) => <option key={a}>{a}</option>)}</select></Field></div>
          </div>
          <SectionLabel>Required manpower by role {!editReq && <Locked />}</SectionLabel>
          <div className="rounded-lg mb-4" style={{ background: "#fff", border: `1px solid ${C.line}` }}>
            {ROLES.map((r, i) => (
              <div key={r.key} className="flex items-center justify-between" style={{ padding: "9px 13px", borderTop: i ? `1px solid ${C.line}` : "none" }}>
                <span style={{ fontSize: 13.5 }}>{r.name} <span style={{ fontSize: 11, color: C.sub, ...mono }}>· pool {pool[r.key]}</span></span>
                <input type="number" min={0} disabled={!editReq} value={form.required[r.key]} onChange={(e) => upRow(r.key, e.target.value)} style={numStyle(!editReq)} />
              </div>
            ))}
          </div>
          <div className="rounded-lg mb-4 flex items-center justify-between" style={{ background: C.amberSoft, padding: "11px 14px" }}>
            <span style={{ fontSize: 13, fontWeight: 600, color: "#7A4A05" }}>Total this distribution</span>
            <span style={{ ...mono, fontSize: 20, fontWeight: 700, color: C.amber }}>{total}</span>
          </div>
          <Field label="Notes"><textarea value={form.notes || ""} disabled={!editReq} onChange={(e) => setForm((f) => ({ ...f, notes: e.target.value }))} rows={2} placeholder="Optional notes for this month / area" style={{ ...selStyle, resize: "vertical", marginBottom: 14, background: editReq ? "#fff" : "#F1F3F2" }} /></Field>
          <div className="flex gap-2">
            <button onClick={onSave} style={{ flex: 1, background: C.amber, color: C.petrol, fontWeight: 700, padding: 11, borderRadius: 8, fontSize: 14 }}>Save distribution</button>
            <button onClick={onClose} style={{ background: "#fff", border: `1px solid ${C.line}`, color: C.ink, padding: "11px 18px", borderRadius: 8, fontSize: 14 }}>Cancel</button>
          </div>
        </div>
      </div>
    </div>
  );
}

/* ===================== Multi-select filter (areas) ===================== */
function MultiSelect({ label, options, selected, onToggle, onClear }) {
  const [open, setOpen] = useState(false);
  const text = selected.length === 0 ? `All ${label.toLowerCase()}` : selected.length === 1 ? selected[0] : `${selected.length} ${label.toLowerCase()}`;
  return (
    <div className="relative">
      <button onClick={() => setOpen((v) => !v)} className="flex items-center gap-2 rounded-md" style={{ border: `1px solid ${selected.length ? C.amber : C.line}`, background: "#fff", padding: "7px 9px", fontSize: 13, color: C.ink }}>
        <MapPin size={13} color={selected.length ? C.amber : C.sub} /> {text} <ChevronDown size={13} />
      </button>
      {open && (
        <>
          <div style={{ position: "fixed", inset: 0, zIndex: 30 }} onClick={() => setOpen(false)} />
          <div className="absolute mt-1 rounded-md overflow-hidden z-40" style={{ background: "#fff", border: `1px solid ${C.line}`, minWidth: 200, boxShadow: "0 10px 30px rgba(0,0,0,.16)" }}>
            <button onClick={onClear} className="block w-full text-left" style={{ padding: "8px 12px", fontSize: 12.5, fontWeight: 600, color: selected.length === 0 ? C.amber : C.ink, borderBottom: `1px solid ${C.line}` }}>All {label.toLowerCase()}</button>
            <div style={{ maxHeight: 240, overflowY: "auto" }}>
              {options.map((o) => {
                const on = selected.includes(o);
                return (
                  <button key={o} onClick={() => onToggle(o)} className="flex items-center gap-2 w-full text-left" style={{ padding: "8px 12px", fontSize: 13 }}>
                    <span style={{ width: 15, height: 15, borderRadius: 4, border: `1.5px solid ${on ? C.amber : C.line}`, background: on ? C.amber : "#fff", display: "inline-flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>{on && <Check size={11} color="#fff" />}</span>
                    {o}
                  </button>
                );
              })}
            </div>
          </div>
        </>
      )}
    </div>
  );
}

/* ===================== Full Year View ===================== */
function YearView({ records, areas, filters }) {
  const yearsPresent = Array.from(new Set(records.map((r) => r.year))).sort((a, b) => a - b);
  const [year, setYear] = useState(yearsPresent[0] || 2026);
  const [groupBy, setGroupBy] = useState("area"); // 'area' | 'role'
  // respect the global area scope (but span all months)
  const base = records.filter((r) =>
    r.year === year &&
    (filters.area.length === 0 || filters.area.includes(r.area)));

  const rowKeys = groupBy === "area" ? Array.from(new Set(base.map((r) => r.area))) : ROLES.map((r) => r.name);
  // matrix[rowKey][monthIdx] = total required
  const cell = (rowKey, mi) => base.filter((r) => r.month === mi && (groupBy === "area" ? r.area === rowKey : true))
    .reduce((a, r) => a + (groupBy === "area" ? ROLES.reduce((s, x) => s + r.required[x.key], 0) : r.required[ROLES.find((x) => x.name === rowKey).key]), 0);
  const colTotal = (mi) => rowKeys.reduce((a, k) => a + cell(k, mi), 0);
  const rowTotal = (k) => MON_SHORT.reduce((a, _, mi) => a + cell(k, mi), 0);
  const grand = MON_SHORT.reduce((a, _, mi) => a + colTotal(mi), 0);

  return (
    <Panel title="Full Year View — Required Manpower" icon={CalendarRange}
      action={
        <div className="no-print flex items-center gap-2">
          <select value={groupBy} onChange={(e) => setGroupBy(e.target.value)} style={{ ...selStyle, width: "auto" }}>
            <option value="area">By Area</option><option value="role">By Role</option>
          </select>
          <select value={year} onChange={(e) => setYear(Number(e.target.value))} style={{ ...selStyle, width: "auto" }}>
            {(yearsPresent.length ? yearsPresent : [year]).map((y) => <option key={y} value={y}>{y}</option>)}
          </select>
        </div>
      }>
      <p style={{ fontSize: 13, color: C.sub, marginBottom: 12 }}>Total required manpower per month for {year}, summed from existing distribution records (no duplicate data entry). Switch between area and role breakdowns above.</p>
      <div style={{ overflowX: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12.5 }}>
          <thead>
            <tr style={{ background: C.canvas }}>
              <Th>{groupBy === "area" ? "Area" : "Role"}</Th>
              {MON_SHORT.map((m) => <Th key={m} center>{m}</Th>)}
              <Th center>Total</Th>
            </tr>
          </thead>
          <tbody>
            {rowKeys.length === 0 && <tr><td colSpan={14} style={{ padding: 24, textAlign: "center", color: C.sub }}>No distribution records for {year} in the current scope.</td></tr>}
            {rowKeys.map((k) => (
              <tr key={k} style={{ borderTop: `1px solid ${C.line}` }}>
                <Td><strong>{k}</strong></Td>
                {MON_SHORT.map((m, mi) => { const v = cell(k, mi); return <td key={m} style={{ textAlign: "center", ...mono, color: v ? C.ink : "#C2CCCB" }}>{v || "·"}</td>; })}
                <Td center mono><strong>{rowTotal(k)}</strong></Td>
              </tr>
            ))}
            {rowKeys.length > 0 && (
              <tr style={{ borderTop: `2px solid ${C.petrol}`, background: C.canvas }}>
                <Td><strong>TOTAL</strong></Td>
                {MON_SHORT.map((m, mi) => <td key={m} style={{ textAlign: "center", ...mono, fontWeight: 700, color: C.petrol }}>{colTotal(mi) || "·"}</td>)}
                <td style={{ textAlign: "center", ...mono, fontWeight: 800, color: C.amber }}>{grand}</td>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </Panel>
  );
}

/* ===================== Shared UI ===================== */
function Panel({ title, icon: Icon, action, children, desc }) {
  return (
    <section className="rounded-xl print-full" style={{ background: C.panel, border: `1px solid ${C.line}`, marginBottom: 20, boxShadow: "0 1px 2px rgba(16,40,45,.04)" }}>
      <div className="flex items-center justify-between flex-wrap gap-3" style={{ padding: "16px 20px", borderBottom: `1px solid ${C.line}` }}>
        <div className="flex items-center gap-2.5">
          {Icon && <span className="flex items-center justify-center rounded-lg" style={{ width: 32, height: 32, background: "#FBEAD2" }}><Icon size={17} color={C.amberDeep || C.amber} /></span>}
          <div>
            <div style={{ fontSize: 15, fontWeight: 700, color: C.petrol, letterSpacing: -0.2 }}>{title}</div>
            {desc && <div style={{ fontSize: 12, color: C.sub, marginTop: 1 }}>{desc}</div>}
          </div>
        </div>
        {action}
      </div>
      <div style={{ padding: 20 }}>{children}</div>
    </section>
  );
}
const Th = ({ children, center, title }) => <th title={title} style={{ textAlign: center ? "center" : "left", padding: "11px 14px", fontSize: 11, fontWeight: 700, color: C.sub, textTransform: "uppercase", letterSpacing: 0.6, background: "#F7F9F8", borderBottom: `1px solid ${C.line}` }}>{children}</th>;
const Td = ({ children, center, mono: m }) => <td style={{ padding: "12px 14px", textAlign: center ? "center" : "left", fontSize: 13.5, ...(m ? mono : {}) }}>{children}</td>;
const STATUS_MAP = {
  "Need Hiring": { c: C.hire, b: "#FDECEC" }, OK: { c: C.ok, b: "#E7F5EC" }, Surplus: { c: C.surplus, b: "#E8EFFC" },
  Draft: { c: C.sub, b: "#EEF1F0" }, Submitted: { c: C.amberDeep || C.amber, b: "#FBEAD2" }, Approved: { c: C.ok, b: "#E7F5EC" },
  Rejected: { c: C.hire, b: "#FDECEC" }, Active: { c: C.ok, b: "#E7F5EC" }, Inactive: { c: C.sub, b: "#EEF1F0" },
};
function StatusPill({ status }) {
  const s = STATUS_MAP[status] || STATUS_MAP.Draft;
  return <span style={{ display: "inline-flex", alignItems: "center", gap: 6, background: s.b, color: s.c, fontSize: 11, fontWeight: 700, padding: "4px 11px", borderRadius: 999, whiteSpace: "nowrap", border: `1px solid ${s.c}33`, letterSpacing: 0.2 }}>
    <span style={{ width: 6, height: 6, borderRadius: "50%", background: s.c, flexShrink: 0 }} />{status}
  </span>;
}
const IconBtn = ({ icon: Icon, onClick, title, color = C.steel }) => <button onClick={onClick} title={title} className="smp-icon-btn flex items-center justify-center" style={{ width: 32, height: 32, borderRadius: 8, border: `1px solid ${C.line}`, background: "#fff", cursor: "pointer" }}><Icon size={15} color={color} /></button>;
function Btn({ onClick, icon: Icon, label, tone }) {
  const t = { ok: { b: C.ok }, bad: { b: C.hire }, info: { b: C.surplus } }[tone];
  return <button onClick={onClick} className="smp-btn flex items-center gap-1.5" style={{ background: t.b, color: "#fff", padding: "8px 14px", borderRadius: 8, fontSize: 12.5, fontWeight: 600, cursor: "pointer" }}><Icon size={14} /> {label}</button>;
}
const Field = ({ label, children }) => <label className="block"><span style={{ fontSize: 11, fontWeight: 700, color: C.sub, textTransform: "uppercase", letterSpacing: 0.5 }}>{label}</span><div style={{ marginTop: 5 }}>{children}</div></label>;
const SectionLabel = ({ children }) => <div className="flex items-center gap-2 mb-2.5" style={{ fontSize: 12, fontWeight: 700, color: C.petrol, textTransform: "uppercase", letterSpacing: 0.6 }}>{children}</div>;
const Locked = () => <span style={{ fontSize: 10.5, fontWeight: 600, color: C.sub, background: "#EEF1F0", padding: "2px 8px", borderRadius: 5, textTransform: "none", letterSpacing: 0 }}>read-only for your role</span>;
const selStyle = { width: "100%", border: `1px solid ${C.line}`, borderRadius: 8, padding: "9px 11px", fontSize: 13.5, background: "#fff", color: C.ink };
const numStyle = (d) => ({ width: 68, textAlign: "center", border: `1px solid ${C.line}`, borderRadius: 7, padding: "7px", fontSize: 14, ...mono, fontWeight: 700, background: d ? "#F1F3F2" : "#fff", color: d ? C.sub : C.ink });
