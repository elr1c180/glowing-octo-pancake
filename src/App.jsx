import { useState, useMemo, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  PieChart, Pie, Cell, LineChart, Line,
  XAxis, YAxis, Tooltip, ResponsiveContainer,
  BarChart, Bar, CartesianGrid
} from "recharts";

const C = {
  amber:     "#E8A020",
  amberBg:   "#FEF3DA",
  amberText: "#7A4E0A",
  teal:      "#1D9E75",
  tealBg:    "#E1F5EE",
  tealText:  "#085041",
  brownBg:   "#F5EBD9",
  brownText: "#6B3B0A",
  red:       "#E24B4A",
  green:     "#3E9B2F",
  muted:     "#888780",
  border:    "rgba(0,0,0,0.09)",
  cardBg:    "#FFFFFF",
  pageBg:    "#F7F5F0",
};
const PIE_COLORS = ["#E8A020","#C4852A","#1D9E75","#8B5A2B","#D85A30"];
const BAR_PALETTE = ["#E8A020","#1D9E75","#8B5A2B","#D85A30","#378ADD","#63991F","#C4852A","#5DCAA5","#9B59B6","#E67E22","#2ECC71","#E74C3C"];

const pct = v => isNaN(v) ? "—" : `${Number(v).toFixed(1)}%`;
const avg = arr => arr.length ? arr.reduce((a,b) => a+b, 0) / arr.length : 0;
const scoreColor = s => s >= 75 ? C.green : s >= 60 ? C.amber : C.red;

function groupBy(arr, key) {
  return arr.reduce((acc, row) => {
    const k = row[key] ?? "—";
    if (!acc[k]) acc[k] = [];
    acc[k].push(row);
    return acc;
  }, {});
}

function parseWorkbook(wb) {
  const sheetName = wb.SheetNames[0];
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: null });
  if (!rows.length) return null;

  const keys = Object.keys(rows[0]);
  const scoreKey    = keys.find(k => k === "Оценка") || keys.find(k => k.toLowerCase().includes("оценк")) || keys[5];
  const locationKey = keys.find(k => k.toLowerCase().includes("название точки")) || keys[2];
  const dateKey     = keys.find(k => k.toLowerCase().includes("дата")) || keys[4];
  const questionKey = keys.find(k => k.toLowerCase().includes("анкета")) || keys[3];
  const sectionKeys  = keys.filter(k => k.includes("(Раздел)"));
  const subsecKeys   = keys.filter(k => k.includes("(Подраздел)"));

  return rows.map(r => ({
    score:         parseFloat(r[scoreKey]),
    location:      String(r[locationKey] ?? "").trim(),
    date:          r[dateKey] ? new Date(r[dateKey]) : null,
    questionnaire: String(r[questionKey] ?? "").trim(),
    sections: sectionKeys.reduce((acc, k) => {
      const v = parseFloat(r[k]);
      if (!isNaN(v)) acc[k.replace("(Раздел) ","").trim()] = v;
      return acc;
    }, {}),
    subsections: subsecKeys.reduce((acc, k) => {
      const v = parseFloat(r[k]);
      if (!isNaN(v)) acc[k.replace("(Подраздел) ","").trim()] = v;
      return acc;
    }, {}),
  })).filter(r => !isNaN(r.score));
}

function computeStats(records) {
  if (!records.length) return null;
  const scores = records.map(r => r.score);
  const byLoc = groupBy(records, "location");
  const locationStats = Object.entries(byLoc)
    .map(([name, rows]) => ({ name, score: parseFloat(avg(rows.map(r=>r.score)).toFixed(1)), count: rows.length }))
    .sort((a,b) => b.score - a.score);

  const byWeek = {};
  records.filter(r => r.date && !isNaN(r.date)).forEach(r => {
    const d = new Date(r.date); d.setHours(0,0,0,0);
    const day = d.getDay(); d.setDate(d.getDate() + (day===0?-6:1-day));
    const key = d.toISOString().slice(0,10);
    if (!byWeek[key]) byWeek[key] = [];
    byWeek[key].push(r.score);
  });
  const weeklyTrend = Object.entries(byWeek)
    .sort(([a],[b]) => a.localeCompare(b))
    .map(([ds, vals]) => {
      const d = new Date(ds);
      return { label:`${String(d.getDate()).padStart(2,"0")}.${String(d.getMonth()+1).padStart(2,"0")}`, value: parseFloat(avg(vals).toFixed(1)) };
    });

  const allSecNames  = [...new Set(records.flatMap(r => Object.keys(r.sections)))];
  const sections = allSecNames.map(name => {
    const vals = records.map(r=>r.sections[name]).filter(v=>v!==undefined&&!isNaN(v));
    return { name, value: parseFloat(avg(vals).toFixed(1)) };
  }).sort((a,b)=>b.value-a.value);

  const allSubNames = [...new Set(records.flatMap(r => Object.keys(r.subsections)))];
  const subsections = allSubNames.map(name => {
    const vals = records.map(r=>r.subsections[name]).filter(v=>v!==undefined&&!isNaN(v));
    return { name, value: parseFloat(avg(vals).toFixed(1)) };
  }).sort((a,b)=>b.value-a.value);

  const sorted = [...scores].sort((a,b)=>a-b);
  const mid = Math.floor(sorted.length/2);
  const median = sorted.length%2===0 ? (sorted[mid-1]+sorted[mid])/2 : sorted[mid];

  return {
    avgScore:       parseFloat(avg(scores).toFixed(1)),
    median:         parseFloat(median.toFixed(1)),
    maxScore:       Math.max(...scores),
    minScore:       Math.min(...scores),
    totalChecks:    records.length,
    totalLocations: Object.keys(byLoc).length,
    weeklyTrend,
    locationStats,
    sections,
    subsections,
  };
}

// ── TOOLTIP ──────────────────────────────────────────────────────────────────
function ChartTooltip({ active, payload, label }) {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background:"#fff", border:`1px solid ${C.border}`, borderRadius:8, padding:"8px 14px", fontSize:13, boxShadow:"0 2px 12px rgba(0,0,0,0.1)" }}>
      <div style={{ fontWeight:600, marginBottom:2 }}>{label}</div>
      <div style={{ color:C.amber }}>{pct(payload[0].value)}</div>
    </div>
  );
}

// ── DROPDOWN ─────────────────────────────────────────────────────────────────
function Dropdown({ label, options, value, onChange }) {
  const [open, setOpen] = useState(false);
  const ref = useRef();

  const handleBlur = useCallback(e => {
    if (!ref.current?.contains(e.relatedTarget)) setOpen(false);
  }, []);

  return (
    <div ref={ref} style={{ position:"relative" }} onBlur={handleBlur}>
      <button
        onClick={() => setOpen(o => !o)}
        style={{ display:"flex", alignItems:"center", gap:8, padding:"8px 14px", border:`1px solid ${C.border}`, borderRadius:10, background:"#fafafa", cursor:"pointer", fontSize:13, fontFamily:"inherit", minWidth:150 }}
      >
        <div style={{ textAlign:"left", flex:1 }}>
          <div style={{ fontSize:11, color:C.muted }}>{label}</div>
          <div style={{ fontWeight:500, maxWidth:160, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{value}</div>
        </div>
        <span style={{ fontSize:10, color:C.muted }}>▾</span>
      </button>
      {open && (
        <div style={{ position:"absolute", top:"calc(100% + 6px)", left:0, background:"#fff", border:`1px solid ${C.border}`, borderRadius:10, zIndex:200, minWidth:220, maxHeight:300, overflowY:"auto", boxShadow:"0 6px 24px rgba(0,0,0,0.14)" }}>
          {options.map(opt => (
            <div
              key={opt}
              tabIndex={0}
              onClick={() => { onChange(opt); setOpen(false); }}
              onKeyDown={e => e.key==="Enter" && (onChange(opt), setOpen(false))}
              style={{ padding:"9px 16px", fontSize:13, cursor:"pointer", background:value===opt?C.amberBg:"transparent", fontWeight:value===opt?600:400, borderBottom:`0.5px solid ${C.border}` }}
            >
              {opt}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}

// ── SMALL COMPONENTS ─────────────────────────────────────────────────────────
function MetricCard({ label, value, sub, bg, textColor }) {
  return (
    <div style={{ background:bg, borderRadius:14, padding:"16px 18px", display:"flex", flexDirection:"column", gap:5 }}>
      <div style={{ fontSize:12, fontWeight:500, color:textColor, opacity:0.8, lineHeight:1.3 }}>{label}</div>
      <div style={{ fontSize:26, fontWeight:700, color:textColor, letterSpacing:"-0.5px" }}>{value}</div>
      {sub && <div style={{ fontSize:12, color:textColor, opacity:0.6 }}>{sub}</div>}
    </div>
  );
}

function LocationRow({ name, score, count, rank, isBottom }) {
  const color = isBottom ? C.red : C.green;
  return (
    <div style={{ display:"flex", alignItems:"center", gap:8, padding:"6px 0", borderBottom:`0.5px solid ${C.border}` }}>
      <span style={{ width:18, fontSize:12, color:C.muted, flexShrink:0 }}>{rank}</span>
      <span style={{ flex:1, fontSize:12, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }} title={name}>{name}</span>
      {count !== undefined && <span style={{ fontSize:11, color:C.muted, flexShrink:0 }}>{count} пр.</span>}
      <span style={{ fontSize:13, fontWeight:700, color, flexShrink:0 }}>{pct(score)}</span>
    </div>
  );
}

function SectionRow({ name, value, rank }) {
  const color = scoreColor(value);
  const short = name.includes(".") ? name.split(".").slice(1).join(".").trim() : name;
  return (
    <div style={{ display:"flex", alignItems:"center", gap:8, padding:"6px 0", borderBottom:`0.5px solid ${C.border}` }}>
      <span style={{ width:18, fontSize:12, color:C.muted, flexShrink:0 }}>{rank}</span>
      <span style={{ flex:1, fontSize:12, lineHeight:1.3, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }} title={short}>{short}</span>
      <div style={{ width:72, height:5, background:"#f0ede6", borderRadius:3, flexShrink:0 }}>
        <div style={{ width:`${Math.min(value,100)}%`, height:"100%", background:color, borderRadius:3 }} />
      </div>
      <span style={{ width:40, textAlign:"right", fontSize:12, fontWeight:700, color, flexShrink:0 }}>{pct(value)}</span>
    </div>
  );
}

function Card({ children, style }) {
  return (
    <div style={{ background:C.cardBg, borderRadius:14, padding:"16px 16px 10px", border:`1px solid ${C.border}`, ...style }}>
      {children}
    </div>
  );
}

function CardTitle({ children }) {
  return <div style={{ fontSize:14, fontWeight:600, marginBottom:12, color:"#1a1208" }}>{children}</div>;
}

function ShowMoreBtn({ onClick, expanded, total }) {
  return (
    <button onClick={onClick} style={{ width:"100%", marginTop:8, padding:"7px 0", background:"none", border:"none", color:C.muted, fontSize:12, cursor:"pointer", display:"flex", alignItems:"center", justifyContent:"center", gap:4, fontFamily:"inherit" }}>
      {expanded ? "Свернуть ▲" : `Смотреть все (${total}) ›`}
    </button>
  );
}

// ── UPLOAD SCREEN ────────────────────────────────────────────────────────────
function UploadScreen({ onData }) {
  const [dragging, setDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const inputRef = useRef();

  const process = useCallback(file => {
    if (!file) return;
    setLoading(true); setError("");
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const wb = XLSX.read(e.target.result, { type:"array", cellDates:true });
        const records = parseWorkbook(wb);
        if (!records?.length) throw new Error("Не удалось найти строки с данными");
        onData(records);
      } catch(err) {
        setError(err.message || "Ошибка чтения файла");
        setLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
  }, [onData]);

  return (
    <div style={{ minHeight:"100vh", background:C.pageBg, display:"flex", alignItems:"center", justifyContent:"center", padding:20 }}>
      <div style={{ maxWidth:480, width:"100%", textAlign:"center" }}>
        <div style={{ fontSize:22, fontWeight:700, marginBottom:6, color:"#1a1208" }}>Аналитика по проверкам</div>
        <div style={{ fontSize:14, color:C.muted, marginBottom:28 }}>Загрузите файл Excel для построения дашборда</div>

        <div
          onDragOver={e=>{e.preventDefault();setDragging(true);}}
          onDragLeave={()=>setDragging(false)}
          onDrop={e=>{e.preventDefault();setDragging(false);process(e.dataTransfer.files[0]);}}
          onClick={()=>inputRef.current?.click()}
          style={{ border:`2px dashed ${dragging?C.amber:C.border}`, borderRadius:16, padding:"44px 24px", cursor:"pointer", background:dragging?C.amberBg:"#fff", transition:"all 0.2s" }}
        >
          <div style={{ fontSize:32, marginBottom:10, color:C.amber }}>↑</div>
          <div style={{ fontSize:15, fontWeight:500, marginBottom:6 }}>{loading?"Обработка...":"Перетащите файл сюда"}</div>
          <div style={{ fontSize:13, color:C.muted }}>или нажмите для выбора (.xls, .xlsx)</div>
        </div>
        <input ref={inputRef} type="file" accept=".xls,.xlsx" style={{display:"none"}} onChange={e=>process(e.target.files[0])} />

        {error && <div style={{ marginTop:14, color:C.red, fontSize:13, padding:"10px 14px", background:"#FCEBEB", borderRadius:10 }}>{error}</div>}

        <div style={{ marginTop:20, padding:"14px 18px", background:C.amberBg, borderRadius:12, fontSize:13, color:C.amberText, textAlign:"left", lineHeight:1.7 }}>
          <strong>Ожидаемые столбцы:</strong><br/>
          Оценка · Полное название точки · Дата визита · Название анкеты<br/>
          Колонки <strong>(Раздел) …</strong> и <strong>(Подраздел) …</strong>
        </div>
      </div>
    </div>
  );
}

// ── MAIN APP ─────────────────────────────────────────────────────────────────
export default function App() {
  const [rawRecords, setRawRecords] = useState(null);
  const [filterQ, setFilterQ] = useState("Все анкеты");
  const [filterL, setFilterL] = useState("Все локации");
  const [showAllTop, setShowAllTop] = useState(false);
  const [showAllBot, setShowAllBot] = useState(false);
  const [showAllSec, setShowAllSec] = useState(false);
  const [showAllSub, setShowAllSub] = useState(false);

  const questionnaires = useMemo(() => {
    if (!rawRecords) return [];
    return ["Все анкеты",...[...new Set(rawRecords.map(r=>r.questionnaire))].filter(Boolean).sort()];
  }, [rawRecords]);

  const allLocations = useMemo(() => {
    if (!rawRecords) return [];
    return ["Все локации",...[...new Set(rawRecords.map(r=>r.location))].filter(Boolean).sort()];
  }, [rawRecords]);

  const filtered = useMemo(() => {
    if (!rawRecords) return [];
    return rawRecords.filter(r => {
      if (filterQ !== "Все анкеты" && r.questionnaire !== filterQ) return false;
      if (filterL !== "Все локации" && r.location !== filterL) return false;
      return true;
    });
  }, [rawRecords, filterQ, filterL]);

  const stats = useMemo(() => filtered.length ? computeStats(filtered) : null, [filtered]);

  const reset = () => { setFilterQ("Все анкеты"); setFilterL("Все локации"); };

  if (!rawRecords) return <UploadScreen onData={setRawRecords} />;

  if (!stats) return (
    <div style={{ minHeight:"100vh", background:C.pageBg, display:"flex", alignItems:"center", justifyContent:"center" }}>
      <div style={{ textAlign:"center", color:C.muted }}>
        <div style={{ fontSize:16, marginBottom:12 }}>Нет данных для выбранных фильтров</div>
        <button onClick={reset} style={{ padding:"9px 18px", background:C.amber, color:"#fff", border:"none", borderRadius:10, cursor:"pointer", fontFamily:"inherit", fontSize:14 }}>Сбросить фильтры</button>
      </div>
    </div>
  );

  const topDisplayed  = stats.locationStats.slice(0, showAllTop ? 9999 : 5);
  const botDisplayed  = [...stats.locationStats].reverse().slice(0, showAllBot ? 9999 : 5);
  const secDisplayed  = stats.sections.slice(0, showAllSec ? 9999 : 5);
  const subTopDisplay = stats.subsections.slice(0, showAllSub ? 9999 : 5);
  const subBotDisplay = [...stats.subsections].reverse().slice(0, showAllSub ? 9999 : 5);
  const barData       = stats.locationStats.slice(0, 15).map(l => ({ name: l.name.replace(/^\d+\s*/,""), score: l.score }));

  const distBuckets = [
    { label:"90–100%", min:90, max:101, color:C.green },
    { label:"80–89%",  min:80, max:90,  color:"#5BB840" },
    { label:"70–79%",  min:70, max:80,  color:C.amber },
    { label:"60–69%",  min:60, max:70,  color:"#C4852A" },
    { label:"< 60%",   min:0,  max:60,  color:C.red },
  ];

  return (
    <div style={{ fontFamily:"system-ui,-apple-system,sans-serif", background:C.pageBg, minHeight:"100vh", paddingBottom:40 }}>

      {/* HEADER */}
      <div style={{ background:"#fff", borderBottom:`1px solid ${C.border}`, padding:"12px 16px", position:"sticky", top:0, zIndex:50 }}>
        <div style={{ maxWidth:1400, margin:"0 auto" }}>
          <div style={{ display:"flex", flexWrap:"wrap", alignItems:"center", gap:10 }}>
            <div style={{ marginRight:"auto" }}>
              <div style={{ fontSize:18, fontWeight:700, color:"#1a1208", lineHeight:1.2 }}>Обзор</div>
              <div style={{ fontSize:12, color:C.muted }}>Аналитика по проверкам · {filtered.length} записей</div>
            </div>
            <div style={{ display:"flex", flexWrap:"wrap", gap:8, alignItems:"center" }}>
              <Dropdown label="Анкета" options={questionnaires} value={filterQ} onChange={setFilterQ} />
              <Dropdown label="Локация" options={allLocations} value={filterL} onChange={setFilterL} />
              <button onClick={reset} style={{ padding:"8px 14px", background:C.amber, color:"#fff", border:"none", borderRadius:10, fontWeight:600, fontSize:13, cursor:"pointer", fontFamily:"inherit", whiteSpace:"nowrap" }}>
                Сбросить фильтры
              </button>
              <button onClick={() => setRawRecords(null)} style={{ padding:"8px 12px", background:"none", color:C.muted, border:`1px solid ${C.border}`, borderRadius:10, fontSize:13, cursor:"pointer", fontFamily:"inherit", whiteSpace:"nowrap" }}>
                Другой файл
              </button>
            </div>
          </div>
        </div>
      </div>

      <div style={{ maxWidth:1400, margin:"0 auto", padding:"16px 14px 0" }}>

        {/* METRIC CARDS */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(180px,1fr))", gap:12, marginBottom:16 }}>
          <MetricCard label="Средняя оценка"       value={pct(stats.avgScore)}   bg={C.amberBg}  textColor={C.amberText} sub={`Медиана: ${pct(stats.median)}`} />
          <MetricCard label="Количество проверок"  value={stats.totalChecks.toLocaleString("ru")} bg="#FEF0D9" textColor={C.amberText} sub="за период" />
          <MetricCard label="Локаций"              value={stats.totalLocations}  bg={C.brownBg}  textColor={C.brownText} sub={`Макс: ${pct(stats.maxScore)}`} />
          <MetricCard label="Разделов в анкете"    value={stats.sections.length} bg={C.tealBg}   textColor={C.tealText}  sub={`Мин оценка: ${pct(stats.minScore)}`} />
        </div>

        {/* CHARTS */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(280px,1fr))", gap:14, marginBottom:14 }}>

          {/* Trend line */}
          <Card style={{ gridColumn: stats.weeklyTrend.length > 1 ? "span 2" : "span 1" }}>
            <CardTitle>Динамика оценки по неделям</CardTitle>
            {stats.weeklyTrend.length > 1 ? (
              <ResponsiveContainer width="100%" height={190}>
                <LineChart data={stats.weeklyTrend} margin={{ top:6, right:14, left:-18, bottom:0 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#f0ede6" vertical={false} />
                  <XAxis dataKey="label" tick={{ fontSize:11, fill:C.muted }} axisLine={false} tickLine={false} />
                  <YAxis domain={["auto","auto"]} tick={{ fontSize:11, fill:C.muted }} axisLine={false} tickLine={false} tickFormatter={v=>`${v}%`} width={42} />
                  <Tooltip content={<ChartTooltip />} />
                  <Line type="monotone" dataKey="value" stroke={C.amber} strokeWidth={2.5} dot={{ r:4, fill:C.amber, strokeWidth:0 }} activeDot={{ r:6 }} />
                </LineChart>
              </ResponsiveContainer>
            ) : (
              <div style={{ height:190, display:"flex", alignItems:"center", justifyContent:"center", color:C.muted, fontSize:13 }}>Недостаточно данных</div>
            )}
          </Card>

          {/* Donut */}
          <Card>
            <CardTitle>Оценка по разделам</CardTitle>
            <div style={{ display:"flex", justifyContent:"center", position:"relative" }}>
              <PieChart width={148} height={148}>
                <Pie data={stats.sections} cx={69} cy={69} innerRadius={46} outerRadius={66} dataKey="value" paddingAngle={2}>
                  {stats.sections.map((_,i)=><Cell key={i} fill={PIE_COLORS[i%PIE_COLORS.length]} />)}
                </Pie>
              </PieChart>
              <div style={{ position:"absolute", top:"50%", left:"50%", transform:"translate(-50%,-50%)", textAlign:"center", pointerEvents:"none" }}>
                <div style={{ fontSize:14, fontWeight:700 }}>{pct(stats.avgScore)}</div>
                <div style={{ fontSize:10, color:C.muted }}>общая</div>
              </div>
            </div>
            <div style={{ display:"flex", flexDirection:"column", gap:4, marginTop:8 }}>
              {stats.sections.map((s,i)=>(
                <div key={i} style={{ display:"flex", alignItems:"center", gap:6, fontSize:11 }}>
                  <div style={{ width:8, height:8, borderRadius:2, background:PIE_COLORS[i%PIE_COLORS.length], flexShrink:0 }} />
                  <span style={{ flex:1, color:C.muted, overflow:"hidden", textOverflow:"ellipsis", whiteSpace:"nowrap" }}>{s.name}</span>
                  <span style={{ fontWeight:700, color:scoreColor(s.value), flexShrink:0 }}>{pct(s.value)}</span>
                </div>
              ))}
            </div>
          </Card>
        </div>

        {/* BAR: locations */}
        {barData.length > 1 && (
          <Card style={{ marginBottom:14 }}>
            <CardTitle>Средняя оценка по локациям (топ-15 по количеству проверок)</CardTitle>
            <div style={{ overflowX:"auto", WebkitOverflowScrolling:"touch" }}>
              <div style={{ minWidth: Math.max(barData.length * 72, 400) }}>
                <ResponsiveContainer width="100%" height={200}>
                  <BarChart data={barData} margin={{ top:6, right:8, left:-18, bottom:48 }}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#f0ede6" vertical={false} />
                    <XAxis dataKey="name" tick={{ fontSize:9, fill:C.muted }} axisLine={false} tickLine={false} angle={-35} textAnchor="end" interval={0} height={60} />
                    <YAxis domain={[0,100]} tick={{ fontSize:10, fill:C.muted }} axisLine={false} tickLine={false} tickFormatter={v=>`${v}%`} width={40} />
                    <Tooltip content={<ChartTooltip />} />
                    <Bar dataKey="score" radius={[4,4,0,0]}>
                      {barData.map((_,i)=><Cell key={i} fill={BAR_PALETTE[i%BAR_PALETTE.length]} />)}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          </Card>
        )}

        {/* TOP/BOT LOCATIONS */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(260px,1fr))", gap:14, marginBottom:14 }}>
          <Card>
            <CardTitle>Топ локаций</CardTitle>
            {topDisplayed.map((l,i)=><LocationRow key={i} name={l.name} score={l.score} count={l.count} rank={i+1} isBottom={false} />)}
            <ShowMoreBtn onClick={()=>setShowAllTop(v=>!v)} expanded={showAllTop} total={stats.locationStats.length} />
          </Card>

          <Card>
            <CardTitle>Анти-топ локаций</CardTitle>
            {botDisplayed.map((l,i)=><LocationRow key={i} name={l.name} score={l.score} count={l.count} rank={i+1} isBottom={true} />)}
            <ShowMoreBtn onClick={()=>setShowAllBot(v=>!v)} expanded={showAllBot} total={stats.locationStats.length} />
          </Card>

          <Card>
            <CardTitle>Топ подразделов</CardTitle>
            {subTopDisplay.map((s,i)=><SectionRow key={i} name={s.name} value={s.value} rank={i+1} />)}
            <ShowMoreBtn onClick={()=>setShowAllSub(v=>!v)} expanded={showAllSub} total={stats.subsections.length} />
          </Card>

          <Card>
            <CardTitle>Анти-топ подразделов</CardTitle>
            {subBotDisplay.map((s,i)=><SectionRow key={i} name={s.name} value={s.value} rank={i+1} />)}
          </Card>
        </div>

        {/* DISTRIBUTION + SUMMARY + ALL SECTIONS */}
        <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fit,minmax(260px,1fr))", gap:14 }}>

          <Card>
            <CardTitle>Распределение оценок</CardTitle>
            {distBuckets.map((b,bi)=>{
              const cnt = filtered.filter(r=>r.score>=b.min&&r.score<b.max).length;
              const share = filtered.length ? cnt/filtered.length*100 : 0;
              return (
                <div key={bi} style={{ display:"flex", alignItems:"center", gap:8, marginBottom:9 }}>
                  <span style={{ width:58, fontSize:12, flexShrink:0, color:"#1a1208" }}>{b.label}</span>
                  <div style={{ flex:1, height:14, background:"#f0ede6", borderRadius:4, overflow:"hidden" }}>
                    <div style={{ width:`${share}%`, height:"100%", background:b.color, borderRadius:4, transition:"width 0.5s" }} />
                  </div>
                  <span style={{ width:26, fontSize:12, fontWeight:600, color:b.color, textAlign:"right", flexShrink:0 }}>{cnt}</span>
                  <span style={{ width:34, fontSize:11, color:C.muted, textAlign:"right", flexShrink:0 }}>{share.toFixed(0)}%</span>
                </div>
              );
            })}
          </Card>

          <Card>
            <CardTitle>Сводная статистика</CardTitle>
            {[
              { label:"Средняя оценка",    value:pct(stats.avgScore),    color:scoreColor(stats.avgScore) },
              { label:"Медиана",           value:pct(stats.median),      color:C.amber },
              { label:"Максимальная",      value:pct(stats.maxScore),    color:C.green },
              { label:"Минимальная",       value:pct(stats.minScore),    color:C.red },
              { label:"Выше 75%",          value:filtered.filter(r=>r.score>=75).length, color:C.green },
              { label:"60–75%",            value:filtered.filter(r=>r.score>=60&&r.score<75).length, color:C.amber },
              { label:"Ниже 60%",          value:filtered.filter(r=>r.score<60).length, color:C.red },
              { label:"Всего локаций",     value:stats.totalLocations,   color:"#1a1208" },
              { label:"Всего проверок",    value:stats.totalChecks,      color:"#1a1208" },
            ].map((item,i)=>(
              <div key={i} style={{ display:"flex", justifyContent:"space-between", fontSize:13, padding:"5px 0", borderBottom:`0.5px solid ${C.border}` }}>
                <span style={{ color:C.muted }}>{item.label}</span>
                <span style={{ fontWeight:700, color:item.color }}>{typeof item.value==="number"?item.value.toLocaleString("ru"):item.value}</span>
              </div>
            ))}
          </Card>

          <Card>
            <CardTitle>Все разделы анкеты</CardTitle>
            {secDisplayed.map((s,i)=><SectionRow key={i} name={s.name} value={s.value} rank={i+1} />)}
            {stats.sections.length > 5 && (
              <ShowMoreBtn onClick={()=>setShowAllSec(v=>!v)} expanded={showAllSec} total={stats.sections.length} />
            )}
          </Card>
        </div>

      </div>
    </div>
  );
}
