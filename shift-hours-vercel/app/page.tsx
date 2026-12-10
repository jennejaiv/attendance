 "use client";

import { useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { Upload, FileSpreadsheet, Clock3, Users, Timer, Download, Trash2, CircleHelp, CheckCircle2, AlertCircle } from "lucide-react";

type Entry = {
  id: string; employee: string; employeeNo: string; date: string;
  shift: "Morning" | "Night"; timeIn: string; timeOut: string;
  lateMinutes: number; actualMinutes: number; creditedMinutes: number;
  status: string;
};
type Settings = { morningStart: string; nightStart: string; morningMax: number; nightMax: number };

const DEFAULTS: Settings = { morningStart: "08:00", nightStart: "17:00", morningMax: 9, nightMax: 15 };

function excelTime(value: unknown): string {
  if (value === null || value === undefined || value === "") return "";
  if (value instanceof Date) return `${String(value.getHours()).padStart(2,"0")}:${String(value.getMinutes()).padStart(2,"0")}`;
  if (typeof value === "number") {
    const mins = Math.round((value % 1) * 1440);
    return `${String(Math.floor(mins / 60) % 24).padStart(2,"0")}:${String(mins % 60).padStart(2,"0")}`;
  }
  const s = String(value).trim();
  const match = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (match) return `${match[1].padStart(2,"0")}:${match[2]}`;
  return "";
}
function mins(t: string) { const [h,m] = t.split(":").map(Number); return h*60+m; }
function dayLabel(v: unknown): number | null {
  const m = String(v ?? "").trim().match(/^(\d{1,2})\s/);
  return m ? Number(m[1]) : null;
}
function dateString(year: number, month: number, day: number) {
  return `${year}-${String(month).padStart(2,"0")}-${String(day).padStart(2,"0")}`;
}
function parsePeriod(ws: XLSX.WorkSheet) {
  const values = Object.values(ws).filter((v: any) => v && typeof v.v === "string").map((v: any) => v.v);
  const raw = values.find((v: string) => /\d{4}\/\d{2}\/\d{2}\s*~/.test(v));
  const m = raw?.match(/(\d{4})\/(\d{2})\/\d{2}/);
  return m ? { year: Number(m[1]), month: Number(m[2]) } : { year: new Date().getFullYear(), month: new Date().getMonth()+1 };
}
function cell(ws: XLSX.WorkSheet, r: number, c: number) {
  const a = XLSX.utils.encode_cell({ r: r-1, c: c-1 });
  return ws[a]?.v;
}
function parseWorkbook(data: ArrayBuffer, settings: Settings): Entry[] {
  const workbook = XLSX.read(data, { type: "array", cellDates: true });
  const output: Entry[] = [];
  for (const ws of workbook.SheetNames.map(n => workbook.Sheets[n])) {
    const { year, month } = parsePeriod(ws);
    // Each printed page contains two employee panels: A:O and P:AD.
    const panels = [
      { nameCol: 10, noCol: 10, dateCol: 1, amIn: 2, amOut: 4, pmIn: 7, pmOut: 9 },
      { nameCol: 25, noCol: 25, dateCol: 16, amIn: 17, amOut: 19, pmIn: 22, pmOut: 24 }
    ];
    for (const p of panels) {
      const employee = String(cell(ws, 3, p.nameCol) ?? "").trim();
      if (!employee || employee.toLowerCase() === "undefined") continue;
      const employeeNo = String(cell(ws, 4, p.noCol) ?? "").trim();
      const rows: { row: number; day: number; amIn: string; amOut: string; pmIn: string; pmOut: string }[] = [];
      for (let r=12; r<=42; r++) {
        const day = dayLabel(cell(ws, r, p.dateCol));
        if (!day) continue;
        rows.push({ row:r, day,
          amIn:excelTime(cell(ws,r,p.amIn)), amOut:excelTime(cell(ws,r,p.amOut)),
          pmIn:excelTime(cell(ws,r,p.pmIn)), pmOut:excelTime(cell(ws,r,p.pmOut)) });
      }
      const add = (day:number, shift:"Morning"|"Night", start:string, end:string, endDay:number) => {
        if (!start || !end) return;
        const date = dateString(year,month,day);
        const startM = mins(start), endM = mins(end);
        let actual = endM - startM + (endDay > day ? 1440 : 0);
        if (actual < 0) actual += 1440;
        const scheduled = mins(shift === "Morning" ? settings.morningStart : settings.nightStart);
        const late = Math.max(0, startM - scheduled);
        const cap = (shift === "Morning" ? settings.morningMax : settings.nightMax) * 60;
        const credited = Math.min(Math.max(0, actual), cap);
        output.push({
          id: `${ws["!ref"] || "sheet"}-${employee}-${date}-${shift}-${output.length}`,
          employee, employeeNo, date, shift, timeIn:start, timeOut:end,
          lateMinutes:late, actualMinutes:Math.max(0,actual), creditedMinutes:credited,
          status: late > 0 ? "Late" : "On time"
        });
      };
      for (let i=0; i<rows.length; i++) {
        const cur = rows[i];
        // Day shift: AM IN to AM OUT on the same date.
        if (cur.amIn && cur.amOut) add(cur.day,"Morning",cur.amIn,cur.amOut,cur.day);
        // Night shift: PM IN to the next day's AM OUT. PM OUT is used only as a same-day fallback.
        if (cur.pmIn) {
          const next = rows[i+1];
          if (next && next.day === cur.day+1 && next.amOut) add(cur.day,"Night",cur.pmIn,next.amOut,next.day);
          else if (cur.pmOut) add(cur.day,"Night",cur.pmIn,cur.pmOut,cur.day);
        }
      }
    }
  }
  return output.sort((a,b)=>a.date.localeCompare(b.date)||a.employee.localeCompare(b.employee));
}
function duration(n:number) { const h=Math.floor(n/60), m=n%60; return `${h}h ${String(m).padStart(2,"0")}m`; }
function exportExcel(entries:Entry[]) {
  const rows = entries.map(e => ({
    "Employee":e.employee, "Employee No.":e.employeeNo, "Date":e.date, "Shift":e.shift,
    "Time In":e.timeIn, "Time Out":e.timeOut, "Late (minutes)":e.lateMinutes,
    "Actual Duty":duration(e.actualMinutes), "Credited Duty":duration(e.creditedMinutes)
  }));
  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,"Duty Summary");
  XLSX.writeFile(wb,"shift-hours-summary.xlsx");
}

export default function Home() {
  const [entries,setEntries] = useState<Entry[]>([]);
  const [fileName,setFileName] = useState("");
  const [error,setError] = useState("");
  const [search,setSearch] = useState("");
  const [shiftFilter,setShiftFilter] = useState("All");
  const [settings,setSettings] = useState(DEFAULTS);
  const inputRef = useRef<HTMLInputElement>(null);

  const filtered = useMemo(()=>entries.filter(e =>
    (e.employee.toLowerCase().includes(search.toLowerCase()) || e.employeeNo.toLowerCase().includes(search.toLowerCase())) &&
    (shiftFilter==="All" || e.shift===shiftFilter)
  ),[entries,search,shiftFilter]);
  const totalCredited = filtered.reduce((s,e)=>s+e.creditedMinutes,0);
  const totalLate = filtered.reduce((s,e)=>s+e.lateMinutes,0);
  const employeeCount = new Set(filtered.map(e=>e.employee)).size;

  async function handleFile(file?:File) {
    if (!file) return;
    setError("");
    try {
      const data = await file.arrayBuffer();
      const parsed = parseWorkbook(data, settings);
      if (!parsed.length) throw new Error("No attendance entries were detected. Please check that this is the same DTR template.");
      setEntries(parsed); setFileName(file.name);
    } catch (e) { setError(e instanceof Error ? e.message : "Unable to read this workbook."); }
  }
  function updateSetting(key:keyof Settings,value:string) {
    setSettings(s=>({...s,[key]:key.endsWith("Max") ? Number(value) : value}));
  }

  return <main className="shell">
    <header className="topbar">
      <div className="brand"><div className="brandIcon"><Clock3 size={21}/></div><div><div className="brandName">ShiftHours</div><div className="brandSub">DUTY TIME CALCULATOR</div></div></div>
      <div className="topTag">LOCAL WORKBOOK PROCESSING <span className="greenDot"/></div>
    </header>
    <section className="hero">
      <div className="eyebrow">ATTENDANCE MANAGEMENT</div>
      <h1>Know the hours.<br/><span>Skip the manual math.</span></h1>
      <p>Upload your DTR workbook to calculate credited duty hours and late minutes for every employee.</p>
    </section>

    <section className="uploadCard">
      <div className="uploadIcon"><FileSpreadsheet size={24}/></div>
      <div className="uploadText"><h2>{fileName ? "Workbook loaded" : "Upload your DTR workbook"}</h2><p>{fileName || "Excel files (.xlsx, .xls) using your current attendance template are supported."}</p></div>
      <button className="primaryBtn" onClick={()=>inputRef.current?.click()}><Upload size={17}/>{fileName ? "Replace file" : "Choose Excel file"}</button>
      <input ref={inputRef} type="file" accept=".xlsx,.xls" hidden onChange={e=>handleFile(e.target.files?.[0])}/>
      {fileName && <button className="iconBtn" title="Clear workbook" onClick={()=>{setEntries([]);setFileName("");setSearch("");}}><Trash2 size={17}/></button>}
      {error && <div className="errorLine"><AlertCircle size={16}/>{error}</div>}
    </section>

    <section className="settingsCard">
      <div className="sectionHead"><div><div className="eyebrow">CALCULATION RULES</div><h2>Shift settings</h2></div><span className="mutedPill">Editable</span></div>
      <div className="settingsGrid">
        <label><span>Morning shift starts</span><input type="time" value={settings.morningStart} onChange={e=>updateSetting("morningStart",e.target.value)}/></label>
        <label><span>Morning maximum hours</span><input type="number" min="1" max="24" value={settings.morningMax} onChange={e=>updateSetting("morningMax",e.target.value)}/></label>
        <label><span>Night shift starts</span><input type="time" value={settings.nightStart} onChange={e=>updateSetting("nightStart",e.target.value)}/></label>
        <label><span>Night maximum hours</span><input type="number" min="1" max="24" value={settings.nightMax} onChange={e=>updateSetting("nightMax",e.target.value)}/></label>
      </div>
      <p className="ruleNote"><CircleHelp size={15}/> Early arrivals do not increase credited hours. Late minutes are measured from the scheduled start. Overtime is excluded.</p>
    </section>

    <section className="statsGrid">
      <div className="statCard"><div className="statLabel"><Users size={16}/> EMPLOYEES</div><div className="statValue">{employeeCount}</div><div className="statHint">In current results</div></div>
      <div className="statCard"><div className="statLabel"><Clock3 size={16}/> CREDITED DUTY</div><div className="statValue">{duration(totalCredited)}</div><div className="statHint">Total credited hours</div></div>
      <div className="statCard"><div className="statLabel"><Timer size={16}/> LATE MINUTES</div><div className="statValue">{totalLate.toLocaleString()}</div><div className="statHint">Combined late minutes</div></div>
    </section>

    <section className="resultsCard">
      <div className="sectionHead resultsHead"><div><div className="eyebrow">ATTENDANCE BREAKDOWN</div><h2>Calculated records <span className="countPill">{filtered.length}</span></h2></div><button className="exportBtn" disabled={!filtered.length} onClick={()=>exportExcel(filtered)}><Download size={16}/> Export Excel</button></div>
      <div className="filters"><input className="searchInput" placeholder="Search employee name or ID..." value={search} onChange={e=>setSearch(e.target.value)}/><select value={shiftFilter} onChange={e=>setShiftFilter(e.target.value)}><option>All</option><option>Morning</option><option>Night</option></select></div>
      <div className="tableWrap"><table><thead><tr><th>EMPLOYEE</th><th>DATE</th><th>SHIFT</th><th>TIME IN</th><th>TIME OUT</th><th>LATE</th><th>ACTUAL</th><th>CREDITED</th></tr></thead>
      <tbody>{filtered.length ? filtered.map(e=><tr key={e.id}><td><strong>{e.employee}</strong><small>{e.employeeNo}</small></td><td>{e.date}</td><td><span className={`shiftPill ${e.shift.toLowerCase()}`}>{e.shift}</span></td><td>{e.timeIn}</td><td>{e.timeOut}</td><td><span className={e.lateMinutes ? "lateText":"okText"}>{e.lateMinutes} min</span></td><td>{duration(e.actualMinutes)}</td><td><strong>{duration(e.creditedMinutes)}</strong></td></tr>) : <tr><td colSpan={8} className="empty">{entries.length ? "No records match your filters." : "Upload a DTR workbook to see calculated records here."}</td></tr>}</tbody></table></div>
      <div className="tableFoot"><span>Showing {filtered.length} of {entries.length} records</span><span><CheckCircle2 size={14}/> Processed in your browser</span></div>
    </section>
    <footer><span>ShiftHours Calculator</span><span>No employee data is uploaded to a server.</span></footer>
  </main>;
}