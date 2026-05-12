import { useState, useMemo, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer,
  LineChart, Line, CartesianGrid, Legend,
  RadarChart, Radar, PolarGrid, PolarAngleAxis, PolarRadiusAxis,
  Cell
} from "recharts";

// ── PALETTE ──────────────────────────────────────────────────────────────────
const C = {
  amber: "#E8A020", amberBg: "#FEF3DA", amberText: "#7A4E0A",
  teal: "#1D9E75",  tealBg: "#E1F5EE",  tealText: "#085041",
  brown: "#8B5A2B", brownBg: "#F5EBD9", brownText: "#6B3B0A",
  blue: "#3B82F6",  blueBg: "#EFF6FF",  blueText: "#1E3A8A",
  red: "#E24B4A", green: "#3E9B2F",
  muted: "#888780", border: "rgba(0,0,0,0.08)", card: "#fff", page: "#F7F5F0",
};
const SCENARIO_COLORS = { "МП2 ВИП": C.amber, "МП4": C.teal, "МП2": C.blue };
const REGION_COLORS = ["#E8A020","#1D9E75","#8B5A2B","#3B82F6","#D85A30","#9333EA","#10B981","#F59E0B"];

// ── HELPERS ──────────────────────────────────────────────────────────────────
const pct = v => (isNaN(v) || v == null) ? "—" : `${Number(v).toFixed(1)}%`;
const avg = arr => arr.length ? arr.reduce((a, b) => a + b, 0) / arr.length : 0;
const scoreColor = s => s >= 75 ? C.green : s >= 60 ? C.amber : C.red;

// City → Region mapping
const SPB  = new Set(["Санкт-Петербург","Санкт-Петербург (Выборгское)","Санкт-Петербург (Московское)","Санкт-Петербург (Парашютная)","Санкт-Петербург (Петергофское)","Санкт-Петербург (Руставели)","Санкт-Петербург (Таллинское)","Спб Испытателей","Спб Уральская"]);
const MSK  = new Set(["ЗИЛ","Рязанский","Домодедово","Выхино","Зеленоград","Люберцы","Алтуфьево","Химки","Киевская","Варшавское шоссе","Каширское шоссе","Новая Рига","Лефортово","Мытищи","Красногорск","Климовск","Шолохово","Пушкино","Наро-Фоминск","Жуковский","Истра","Клин","Троицк"]);
const URAL = new Set(["Екатеринбург","Тюмень","Челябинск","Пермь","Уфа","Ижевск","Сургут","Оренбург"]);
const SIB  = new Set(["Новосибирск","Омск","Красноярск","Барнаул","Томск","Кемерово","Новокузнецк","Иркутск","Хабаровск","Владивосток"]);
const VOLG = new Set(["Казань","Самара","Тольятти","Ульяновск","Саранск","Пенза","Киров","Набережные Челны","Саратов","Юдино"]);
const SOUTH= new Set(["Краснодар","Ростов","Волгоград","Мега-Адыгея","Ставрополь","Астрахань","Новороссийск","Волжский","Владикавказ"]);
const CTR  = new Set(["Нижний Новгород","Тула","Ногинск","Рязань","Липецк","Иваново","Воронеж","Кострома","Ярославль","Тверь","Смоленск","Калуга","Курск","Белгород","Орел","Череповец","Архангельск","Петрозаводск","Псков","Калининград"]);

function getCity(loc) {
  const s = String(loc ?? "").trim();
  const parts = s.split(" ", 2);
  const raw = parts.length > 1 ? s.slice(parts[0].length + 1).trim() : s;
  return raw.replace(/\s+\d+$/, "").trim();
}
function getRegion(city) {
  if (MSK.has(city))  return "Москва";
  if (SPB.has(city))  return "Санкт-Петербург";
  if (URAL.has(city)) return "Урал";
  if (SIB.has(city))  return "Сибирь";
  if (VOLG.has(city)) return "Поволжье";
  if (SOUTH.has(city))return "Юг";
  if (CTR.has(city))  return "Центр";
  return "Прочие";
}

// ── PARSE EXCEL ──────────────────────────────────────────────────────────────
function parseWorkbook(wb) {
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rows  = XLSX.utils.sheet_to_json(sheet, { defval: null });
  if (!rows.length) return null;

  const keys    = Object.keys(rows[0]);
  const scoreK  = keys.find(k => k === "Оценка") || keys.find(k => /оценк/i.test(k));
  const locK    = keys.find(k => /название точки/i.test(k));
  const dateK   = keys.find(k => /дата/i.test(k));
  const questK  = keys.find(k => /анкета/i.test(k));
  const secKeys = keys.filter(k => k.includes("(Раздел)"));
  const subKeys = keys.filter(k => k.includes("(Подраздел)"));

  return rows.map(r => {
    const loc  = String(r[locK] ?? "").trim();
    const city = getCity(loc);
    return {
      score:    parseFloat(r[scoreK]),
      location: loc,
      city,
      region:   getRegion(city),
      date:     r[dateK] ? new Date(r[dateK]) : null,
      scenario: String(r[questK] ?? "").trim(),
      sections: secKeys.reduce((a, k) => { const v = parseFloat(r[k]); if (!isNaN(v)) a[k.replace("(Раздел) ","").trim()] = v; return a; }, {}),
      subsections: subKeys.reduce((a, k) => { const v = parseFloat(r[k]); if (!isNaN(v)) a[k.replace("(Подраздел) ","").trim()] = v; return a; }, {}),
    };
  }).filter(r => !isNaN(r.score));
}

// ── COMPUTE STATS ─────────────────────────────────────────────────────────────
function computeStats(records) {
  if (!records.length) return null;

  // Monthly by scenario (last 6 months)
  const monthMap = {};
  records.forEach(r => {
    if (!r.date || isNaN(r.date)) return;
    const key = `${r.date.getFullYear()}-${String(r.date.getMonth()+1).padStart(2,"0")}`;
    const sc  = r.scenario || "Все";
    if (!monthMap[key]) monthMap[key] = {};
    if (!monthMap[key][sc]) monthMap[key][sc] = [];
    monthMap[key][sc].push(r.score);
  });
  const allMonths   = Object.keys(monthMap).sort().slice(-6);
  const allScenarios = [...new Set(records.map(r => r.scenario).filter(Boolean))];
  const monthlyTrend = allMonths.map(m => {
    const label = m.slice(5) + "." + m.slice(0, 4);
    const entry = { month: label };
    allScenarios.forEach(sc => {
      const vals = monthMap[m]?.[sc] || [];
      entry[sc] = vals.length ? parseFloat(avg(vals).toFixed(1)) : null;
    });
    return entry;
  });

  // Regions
  const regMap = {};
  records.forEach(r => {
    if (!regMap[r.region]) regMap[r.region] = [];
    regMap[r.region].push(r.score);
  });
  const regionStats = Object.entries(regMap)
    .map(([name, vals]) => ({ name, avg: parseFloat(avg(vals).toFixed(1)), count: vals.length }))
    .sort((a, b) => b.avg - a.avg);

  // Locations
  const locMap = {};
  records.forEach(r => {
    if (!locMap[r.location]) locMap[r.location] = [];
    locMap[r.location].push(r.score);
  });
  const locStats = Object.entries(locMap)
    .map(([name, vals]) => ({ name, avg: parseFloat(avg(vals).toFixed(1)), count: vals.length }))
    .sort((a, b) => b.avg - a.avg);

  // Sections
  const secNames = [...new Set(records.flatMap(r => Object.keys(r.sections)))];
  const sections = secNames.map(name => {
    const vals = records.map(r => r.sections[name]).filter(v => v != null && !isNaN(v));
    return { name, value: parseFloat(avg(vals).toFixed(1)) };
  }).sort((a, b) => b.value - a.value);

  // Subsections (for radar)
  const subNames = [...new Set(records.flatMap(r => Object.keys(r.subsections)))];
  const subsections = subNames.map(name => {
    const vals = records.map(r => r.subsections[name]).filter(v => v != null && !isNaN(v));
    return { name, value: parseFloat(avg(vals).toFixed(1)) };
  }).sort((a, b) => b.value - a.value);

  const scores  = records.map(r => r.score);
  const sorted  = [...scores].sort((a, b) => a - b);
  const mid     = Math.floor(sorted.length / 2);
  const median  = sorted.length % 2 ? sorted[mid] : (sorted[mid-1] + sorted[mid]) / 2;

  return {
    avgScore:  parseFloat(avg(scores).toFixed(1)),
    median:    parseFloat(median.toFixed(1)),
    maxScore:  Math.max(...scores),
    minScore:  Math.min(...scores),
    total:     records.length,
    totalLocs: Object.keys(locMap).length,
    allScenarios,
    monthlyTrend,
    regionStats,
    locStats,
    topLocs:   locStats.slice(0, 10),
    botLocs:   [...locStats].reverse().slice(0, 10),
    sections,
    subsections,
  };
}

// ── SMALL UI COMPONENTS ──────────────────────────────────────────────────────
function Card({ children, style }) {
  return <div style={{ background: C.card, borderRadius: 14, padding: "16px 16px 12px", border: `1px solid ${C.border}`, ...style }}>{children}</div>;
}
function CardTitle({ children }) {
  return <div style={{ fontSize: 13, fontWeight: 600, color: "#1a1208", marginBottom: 12 }}>{children}</div>;
}
function MetricCard({ label, value, sub, bg, textColor }) {
  return (
    <div style={{ background: bg, borderRadius: 14, padding: "14px 16px", display: "flex", flexDirection: "column", gap: 4 }}>
      <div style={{ fontSize: 11, fontWeight: 500, color: textColor, opacity: 0.75, lineHeight: 1.3 }}>{label}</div>
      <div style={{ fontSize: 26, fontWeight: 700, color: textColor, letterSpacing: "-0.5px" }}>{value}</div>
      {sub && <div style={{ fontSize: 11, color: textColor, opacity: 0.6 }}>{sub}</div>}
    </div>
  );
}
function ChartTip({ active, payload, label }) {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background: "#fff", border: `1px solid ${C.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 12, boxShadow: "0 2px 12px rgba(0,0,0,0.1)" }}>
      <div style={{ fontWeight: 600, marginBottom: 4 }}>{label}</div>
      {payload.map((p, i) => <div key={i} style={{ color: p.color }}>{p.name}: {pct(p.value)}</div>)}
    </div>
  );
}
function Dropdown({ label, options, value, onChange }) {
  const [open, setOpen] = useState(false);
  const ref = useRef();
  return (
    <div ref={ref} style={{ position: "relative" }}>
      <button onClick={() => setOpen(o => !o)} style={{ display: "flex", alignItems: "center", gap: 8, padding: "7px 12px", border: `1px solid ${C.border}`, borderRadius: 10, background: "#fafafa", cursor: "pointer", fontSize: 12, fontFamily: "inherit", minWidth: 140 }}>
        <div style={{ flex: 1, textAlign: "left" }}>
          <div style={{ fontSize: 10, color: C.muted }}>{label}</div>
          <div style={{ fontWeight: 500, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", maxWidth: 150 }}>{value}</div>
        </div>
        <span style={{ fontSize: 9, color: C.muted }}>▾</span>
      </button>
      {open && (
        <div onMouseLeave={() => setOpen(false)} style={{ position: "absolute", top: "calc(100% + 4px)", left: 0, background: "#fff", border: `1px solid ${C.border}`, borderRadius: 10, zIndex: 300, minWidth: 200, maxHeight: 280, overflowY: "auto", boxShadow: "0 6px 24px rgba(0,0,0,0.13)" }}>
          {options.map(opt => (
            <div key={opt} onClick={() => { onChange(opt); setOpen(false); }} style={{ padding: "8px 14px", fontSize: 12, cursor: "pointer", background: value === opt ? C.amberBg : "transparent", fontWeight: value === opt ? 600 : 400, borderBottom: `0.5px solid ${C.border}` }}>
              {opt}
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
function ShowMore({ onClick, expanded, total }) {
  return (
    <button onClick={onClick} style={{ width: "100%", marginTop: 6, padding: "6px 0", background: "none", border: "none", color: C.muted, fontSize: 11, cursor: "pointer", fontFamily: "inherit", display: "flex", alignItems: "center", justifyContent: "center", gap: 4 }}>
      {expanded ? "Свернуть ▲" : `Смотреть все (${total}) ›`}
    </button>
  );
}

// ── UPLOAD SCREEN ────────────────────────────────────────────────────────────
function UploadScreen({ onData }) {
  const [drag, setDrag] = useState(false);
  const [loading, setLoading] = useState(false);
  const [err, setErr] = useState("");
  const inp = useRef();

  const process = useCallback(file => {
    if (!file) return;
    setLoading(true); setErr("");
    const r = new FileReader();
    r.onload = e => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array", cellDates: true });
        const records = parseWorkbook(wb);
        if (!records?.length) throw new Error("Строки с данными не найдены");
        onData(records);
      } catch (ex) { setErr(ex.message); setLoading(false); }
    };
    r.readAsArrayBuffer(file);
  }, [onData]);

  return (
    <div style={{ minHeight: "100vh", background: C.page, display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
      <div style={{ maxWidth: 460, width: "100%", textAlign: "center" }}>
        <div style={{ fontSize: 20, fontWeight: 700, marginBottom: 4 }}>Аналитика по проверкам</div>
        <div style={{ fontSize: 13, color: C.muted, marginBottom: 24 }}>Загрузите файл Excel для построения дашборда</div>
        <div
          onDragOver={e => { e.preventDefault(); setDrag(true); }}
          onDragLeave={() => setDrag(false)}
          onDrop={e => { e.preventDefault(); setDrag(false); process(e.dataTransfer.files[0]); }}
          onClick={() => inp.current?.click()}
          style={{ border: `2px dashed ${drag ? C.amber : C.border}`, borderRadius: 16, padding: "40px 24px", cursor: "pointer", background: drag ? C.amberBg : "#fff", transition: "all 0.2s" }}
        >
          <div style={{ fontSize: 28, color: C.amber, marginBottom: 8 }}>↑</div>
          <div style={{ fontSize: 14, fontWeight: 500, marginBottom: 4 }}>{loading ? "Обработка..." : "Перетащите файл сюда"}</div>
          <div style={{ fontSize: 12, color: C.muted }}>или нажмите для выбора (.xls, .xlsx)</div>
        </div>
        <input ref={inp} type="file" accept=".xls,.xlsx" style={{ display: "none" }} onChange={e => process(e.target.files[0])} />
        {err && <div style={{ marginTop: 12, color: C.red, fontSize: 12, padding: "8px 12px", background: "#FEE2E2", borderRadius: 8 }}>{err}</div>}
        <div style={{ marginTop: 16, padding: "12px 16px", background: C.amberBg, borderRadius: 10, fontSize: 12, color: C.amberText, textAlign: "left", lineHeight: 1.7 }}>
          <strong>Ожидаемые столбцы:</strong> Оценка · Полное название точки · Дата визита · Название анкеты · (Раздел) … · (Подраздел) …
        </div>
      </div>
    </div>
  );
}

// ── LOCATION ROW ─────────────────────────────────────────────────────────────
function LocRow({ name, score, count, rank, bad }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 7, padding: "5px 0", borderBottom: `0.5px solid ${C.border}` }}>
      <span style={{ width: 16, fontSize: 11, color: C.muted, flexShrink: 0 }}>{rank}</span>
      <span style={{ flex: 1, fontSize: 11, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={name}>{name}</span>
      <span style={{ fontSize: 10, color: C.muted, flexShrink: 0 }}>{count} пр.</span>
      <span style={{ fontSize: 12, fontWeight: 700, color: bad ? C.red : C.green, flexShrink: 0 }}>{pct(score)}</span>
    </div>
  );
}

// ── SUBSECTION ROW ────────────────────────────────────────────────────────────
function SubRow({ name, value, rank }) {
  const color = scoreColor(value);
  const short = name.includes(".") ? name.split(".").slice(1).join(".").trim() : name;
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 7, padding: "5px 0", borderBottom: `0.5px solid ${C.border}` }}>
      <span style={{ width: 16, fontSize: 11, color: C.muted, flexShrink: 0 }}>{rank}</span>
      <span style={{ flex: 1, fontSize: 11, lineHeight: 1.3 }} title={short}>{short}</span>
      <div style={{ width: 64, height: 4, background: "#f0ede6", borderRadius: 2, flexShrink: 0 }}>
        <div style={{ width: `${Math.min(value, 100)}%`, height: "100%", background: color, borderRadius: 2 }} />
      </div>
      <span style={{ width: 38, textAlign: "right", fontSize: 11, fontWeight: 700, color, flexShrink: 0 }}>{pct(value)}</span>
    </div>
  );
}

// ── MAIN APP ─────────────────────────────────────────────────────────────────
export default function App() {
  const [raw, setRaw]           = useState(null);
  const [filterQ, setFilterQ]   = useState("Все анкеты");
  const [filterR, setFilterR]   = useState("Все регионы");
  const [showTopAll, setTopAll] = useState(false);
  const [showBotAll, setBotAll] = useState(false);
  const [showSubAll, setSubAll] = useState(false);

  const questionnaires = useMemo(() => raw ? ["Все анкеты", ...[...new Set(raw.map(r => r.scenario))].filter(Boolean).sort()] : [], [raw]);
  const allRegions     = useMemo(() => raw ? ["Все регионы", ...[...new Set(raw.map(r => r.region))].filter(Boolean).sort()] : [], [raw]);

  const filtered = useMemo(() => {
    if (!raw) return [];
    return raw.filter(r =>
      (filterQ === "Все анкеты"  || r.scenario === filterQ) &&
      (filterR === "Все регионов" || filterR === "Все регионы" || r.region === filterR)
    );
  }, [raw, filterQ, filterR]);

  const stats = useMemo(() => filtered.length ? computeStats(filtered) : null, [filtered]);

  const reset = () => { setFilterQ("Все анкеты"); setFilterR("Все регионы"); };

  if (!raw) return <UploadScreen onData={setRaw} />;
  if (!stats) return (
    <div style={{ minHeight: "100vh", background: C.page, display: "flex", alignItems: "center", justifyContent: "center", flexDirection: "column", gap: 12 }}>
      <div style={{ color: C.muted }}>Нет данных для выбранных фильтров</div>
      <button onClick={reset} style={{ padding: "8px 16px", background: C.amber, color: "#fff", border: "none", borderRadius: 8, cursor: "pointer", fontFamily: "inherit" }}>Сбросить фильтры</button>
    </div>
  );

  const topDisp = stats.locStats.slice(0, showTopAll ? 9999 : 5);
  const botDisp = [...stats.locStats].reverse().slice(0, showBotAll ? 9999 : 5);
  const subDisp = stats.subsections.slice(0, showSubAll ? 9999 : 6);
  const subBotDisp = [...stats.subsections].reverse().slice(0, showSubAll ? 9999 : 6);

  // Radar data — shorten names
  const radarData = stats.subsections.map(s => ({
    subject: s.name.replace(/^[^.]+\./, "").trim().slice(0, 22),
    value: s.value,
    fullMark: 100,
  }));

  return (
    <div style={{ fontFamily: "system-ui,-apple-system,sans-serif", background: C.page, minHeight: "100vh", paddingBottom: 40 }}>

      {/* HEADER */}
      <div style={{ background: "#fff", borderBottom: `1px solid ${C.border}`, padding: "10px 16px", position: "sticky", top: 0, zIndex: 100 }}>
        <div style={{ maxWidth: 1400, margin: "0 auto", display: "flex", flexWrap: "wrap", alignItems: "center", gap: 8 }}>
          <div style={{ marginRight: "auto" }}>
            <div style={{ fontSize: 17, fontWeight: 700, color: "#1a1208", lineHeight: 1.2 }}>Обзор</div>
            <div style={{ fontSize: 11, color: C.muted }}>Аналитика по проверкам · {filtered.length} записей</div>
          </div>
          <Dropdown label="Анкета / Сценарий" options={questionnaires} value={filterQ} onChange={setFilterQ} />
          <Dropdown label="Регион" options={allRegions} value={filterR} onChange={setFilterR} />
          <button onClick={reset} style={{ padding: "7px 12px", background: C.amber, color: "#fff", border: "none", borderRadius: 9, fontWeight: 600, fontSize: 12, cursor: "pointer", fontFamily: "inherit", whiteSpace: "nowrap" }}>
            Сбросить
          </button>
          <button onClick={() => setRaw(null)} style={{ padding: "7px 10px", background: "none", color: C.muted, border: `1px solid ${C.border}`, borderRadius: 9, fontSize: 12, cursor: "pointer", fontFamily: "inherit", whiteSpace: "nowrap" }}>
            Другой файл
          </button>
        </div>
      </div>

      <div style={{ maxWidth: 1400, margin: "0 auto", padding: "14px 14px 0" }}>

        {/* ── METRIC CARDS ── */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: 10, marginBottom: 14 }}>
          <MetricCard label="Средняя оценка"      value={pct(stats.avgScore)} bg={C.amberBg} textColor={C.amberText} sub={`Медиана: ${pct(stats.median)}`} />
          <MetricCard label="Проверок"             value={stats.total.toLocaleString("ru")} bg="#FEF0D9" textColor={C.amberText} sub="за период" />
          <MetricCard label="Локаций"              value={stats.totalLocs}     bg={C.brownBg} textColor={C.brownText} sub={`Макс: ${pct(stats.maxScore)}`} />
          <MetricCard label="Лучший регион"        value={stats.regionStats[0]?.name ?? "—"} bg={C.tealBg} textColor={C.tealText} sub={pct(stats.regionStats[0]?.avg)} />
          <MetricCard label="Худший регион"        value={stats.regionStats[stats.regionStats.length-1]?.name ?? "—"} bg="#FEE2E2" textColor="#991B1B" sub={pct(stats.regionStats[stats.regionStats.length-1]?.avg)} />
        </div>

        {/* ── ROW 1: Trend + Regions ── */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(300px, 1fr))", gap: 12, marginBottom: 12 }}>

          {/* Monthly trend by scenario */}
          <Card style={{ gridColumn: "span 2" }}>
            <CardTitle>Динамика средней оценки по месяцам — в разрезе сценариев</CardTitle>
            {stats.monthlyTrend.length > 0 ? (
              <ResponsiveContainer width="100%" height={200}>
                <LineChart data={stats.monthlyTrend} margin={{ top: 8, right: 16, left: -18, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#f0ede6" vertical={false} />
                  <XAxis dataKey="month" tick={{ fontSize: 11, fill: C.muted }} axisLine={false} tickLine={false} />
                  <YAxis domain={["auto", "auto"]} tick={{ fontSize: 11, fill: C.muted }} axisLine={false} tickLine={false} tickFormatter={v => `${v}%`} width={40} />
                  <Tooltip content={<ChartTip />} />
                  <Legend wrapperStyle={{ fontSize: 12, paddingTop: 6 }} />
                  {stats.allScenarios.map(sc => (
                    <Line key={sc} type="monotone" dataKey={sc} stroke={SCENARIO_COLORS[sc] ?? C.blue}
                      strokeWidth={2.5} dot={{ r: 5, fill: SCENARIO_COLORS[sc] ?? C.blue, strokeWidth: 0 }}
                      activeDot={{ r: 7 }} connectNulls />
                  ))}
                </LineChart>
              </ResponsiveContainer>
            ) : (
              <div style={{ height: 200, display: "flex", alignItems: "center", justifyContent: "center", color: C.muted, fontSize: 13 }}>
                Недостаточно данных для построения графика (нужны записи хотя бы за 2 месяца)
              </div>
            )}
          </Card>

          {/* Region bar chart */}
          <Card>
            <CardTitle>Рейтинг регионов</CardTitle>
            <ResponsiveContainer width="100%" height={200}>
              <BarChart data={stats.regionStats} layout="vertical" margin={{ top: 0, right: 40, left: 2, bottom: 0 }}>
                <XAxis type="number" domain={[0, 100]} tick={{ fontSize: 10, fill: C.muted }} axisLine={false} tickLine={false} tickFormatter={v => `${v}%`} />
                <YAxis type="category" dataKey="name" tick={{ fontSize: 11, fill: "#1a1208" }} axisLine={false} tickLine={false} width={110} />
                <Tooltip content={<ChartTip />} />
                <Bar dataKey="avg" radius={[0, 4, 4, 0]} barSize={16}>
                  {stats.regionStats.map((_, i) => <Cell key={i} fill={REGION_COLORS[i % REGION_COLORS.length]} />)}
                </Bar>
              </BarChart>
            </ResponsiveContainer>
            <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginTop: 8 }}>
              {stats.regionStats.map((r, i) => (
                <div key={i} style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11 }}>
                  <div style={{ width: 8, height: 8, borderRadius: 2, background: REGION_COLORS[i % REGION_COLORS.length], flexShrink: 0 }} />
                  <span style={{ color: C.muted }}>{r.name}</span>
                  <span style={{ fontWeight: 700, color: scoreColor(r.avg) }}>{pct(r.avg)}</span>
                  <span style={{ color: C.muted, fontSize: 10 }}>({r.count})</span>
                </div>
              ))}
            </div>
          </Card>
        </div>

        {/* ── ROW 2: Sections + Radar ── */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(280px, 1fr))", gap: 12, marginBottom: 12 }}>

          {/* Sections list */}
          <Card>
            <CardTitle>Разделы анкеты</CardTitle>
            {stats.sections.map((s, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 0", borderBottom: `0.5px solid ${C.border}` }}>
                <span style={{ width: 16, fontSize: 11, color: C.muted }}>{i + 1}</span>
                <span style={{ flex: 1, fontSize: 12, fontWeight: 500 }}>{s.name}</span>
                <div style={{ width: 80, height: 6, background: "#f0ede6", borderRadius: 3, flexShrink: 0 }}>
                  <div style={{ width: `${Math.min(s.value, 100)}%`, height: "100%", background: scoreColor(s.value), borderRadius: 3 }} />
                </div>
                <span style={{ width: 40, textAlign: "right", fontSize: 13, fontWeight: 700, color: scoreColor(s.value), flexShrink: 0 }}>{pct(s.value)}</span>
              </div>
            ))}
            {/* section legend */}
            <div style={{ display: "flex", gap: 12, marginTop: 10, flexWrap: "wrap" }}>
              {[["75%+", C.green], ["60–75%", C.amber], ["< 60%", C.red]].map(([l, c]) => (
                <div key={l} style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 11, color: C.muted }}>
                  <div style={{ width: 8, height: 8, borderRadius: 2, background: c }} />{l}
                </div>
              ))}
            </div>
          </Card>

          {/* Radar chart — subsections */}
          <Card style={{ gridColumn: "span 2" }}>
            <CardTitle>Паутина подразделов — визуализация сильных и слабых зон</CardTitle>
            <div style={{ overflowX: "auto" }}>
              <ResponsiveContainer width="100%" height={260}>
                <RadarChart cx="50%" cy="50%" outerRadius="72%" data={radarData}>
                  <PolarGrid stroke={C.border} />
                  <PolarAngleAxis dataKey="subject" tick={{ fontSize: 10, fill: C.muted }} />
                  <PolarRadiusAxis angle={30} domain={[0, 100]} tick={{ fontSize: 9, fill: C.muted }} tickCount={4} />
                  <Radar name="Оценка" dataKey="value" stroke={C.amber} fill={C.amber} fillOpacity={0.25} strokeWidth={2} />
                  <Tooltip content={<ChartTip />} />
                </RadarChart>
              </ResponsiveContainer>
            </div>
          </Card>
        </div>

        {/* ── ROW 3: Top/Bot locations + Top/Bot subsections ── */}
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(240px, 1fr))", gap: 12, marginBottom: 12 }}>

          <Card>
            <CardTitle>Топ локаций</CardTitle>
            {topDisp.map((l, i) => <LocRow key={i} name={l.name} score={l.avg} count={l.count} rank={i + 1} bad={false} />)}
            <ShowMore onClick={() => setTopAll(v => !v)} expanded={showTopAll} total={stats.locStats.length} />
          </Card>

          <Card>
            <CardTitle>Анти-топ локаций</CardTitle>
            {botDisp.map((l, i) => <LocRow key={i} name={l.name} score={l.avg} count={l.count} rank={i + 1} bad={true} />)}
            <ShowMore onClick={() => setBotAll(v => !v)} expanded={showBotAll} total={stats.locStats.length} />
          </Card>

          <Card>
            <CardTitle>Топ подразделов</CardTitle>
            {subDisp.map((s, i) => <SubRow key={i} name={s.name} value={s.value} rank={i + 1} />)}
            <ShowMore onClick={() => setSubAll(v => !v)} expanded={showSubAll} total={stats.subsections.length} />
          </Card>

          <Card>
            <CardTitle>Анти-топ подразделов</CardTitle>
            {subBotDisp.map((s, i) => <SubRow key={i} name={s.name} value={s.value} rank={i + 1} />)}
          </Card>
        </div>

        {/* ── ROW 4: Summary stats ── */}
        <Card>
          <CardTitle>Сводная статистика</CardTitle>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))", gap: "0 24px" }}>
            {[
              { label: "Средняя оценка",      value: pct(stats.avgScore),   color: scoreColor(stats.avgScore) },
              { label: "Медиана",             value: pct(stats.median),     color: C.amber },
              { label: "Максимальная",        value: pct(stats.maxScore),   color: C.green },
              { label: "Минимальная",         value: pct(stats.minScore),   color: C.red },
              { label: "Выше 75%",            value: filtered.filter(r => r.score >= 75).length, color: C.green },
              { label: "60–74.9%",            value: filtered.filter(r => r.score >= 60 && r.score < 75).length, color: C.amber },
              { label: "Ниже 60%",            value: filtered.filter(r => r.score < 60).length, color: C.red },
              { label: "Всего проверок",      value: stats.total,           color: "#1a1208" },
              { label: "Всего локаций",       value: stats.totalLocs,       color: "#1a1208" },
              { label: "Всего регионов",      value: stats.regionStats.length, color: "#1a1208" },
              { label: "Сценариев",           value: stats.allScenarios.length, color: "#1a1208" },
              { label: "Разделов анкеты",     value: stats.sections.length, color: "#1a1208" },
            ].map((item, i) => (
              <div key={i} style={{ display: "flex", justifyContent: "space-between", fontSize: 12, padding: "5px 0", borderBottom: `0.5px solid ${C.border}` }}>
                <span style={{ color: C.muted }}>{item.label}</span>
                <span style={{ fontWeight: 700, color: item.color }}>{typeof item.value === "number" && !item.value.toString().includes("%") ? item.value.toLocaleString("ru") : item.value}</span>
              </div>
            ))}
          </div>
        </Card>

      </div>
    </div>
  );
}