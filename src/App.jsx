import { useState, useMemo, useRef, useCallback } from "react";
import { BarChart, Bar, LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer } from "recharts";
import * as XLSX from "xlsx";

// ─── Constants ────────────────────────────────────────────────────────────────
const WEEKDAYS = ["月", "火", "水", "木", "金", "土"];
const COLOR_PALETTE = ["#2563eb", "#059669", "#d97706", "#dc2626", "#7c3aed", "#0891b2"];

// ─── Parse helpers ────────────────────────────────────────────────────────────
function normalizeText(raw) {
  if (!raw) return "";
  return String(raw).trim()
    .replace(/[ａ-ｚ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[Ａ-Ｚ]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
    .replace(/[０-９]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
}

function extractNum(str, pattern) {
  const m = String(str || "").match(pattern);
  return m ? parseInt(m[1], 10) : 0;
}

function parseCellValue(cellStr) {
  const s = String(cellStr || "").trim();
  if (!s || s === "休日" || s === "なし" || s === "－" || s === "-") return null;

  const absentNoAdd = extractNum(s, /欠席[Ⅰ１I][\(（]加算なし[\)）](\d+)/);
  const absentM = s.match(/欠席[Ⅰ１I]\s*(\d+)(?!\s*[\(（]加算)/);
  const absent = absentM ? parseInt(absentM[1], 10) : 0;
  const attend = extractNum(s, /出席\s*(\d+)/);
  const scheduled = extractNum(s, /予定\s*(\d+)/);

  if (attend === 0 && absent === 0 && absentNoAdd === 0 && scheduled === 0) {
    if (/^\d+$/.test(s)) return { 出席: parseInt(s, 10), 欠席Ⅰ: 0, 欠席なし: 0, 予定: 0 };
    return null;
  }
  return { 出席: attend, 欠席Ⅰ: absent, 欠席なし: absentNoAdd, 予定: scheduled };
}

function parseMoneyCell(cellStr) {
  const m = String(cellStr || "").match(/([\d,]+)円/);
  return m ? parseInt(m[1].replace(/,/g, ""), 10) : 0;
}

function parseDailyAvgCell(cellStr) {
  const m = String(cellStr || "").match(/([\d.]+)人[／/]([\d.]+)%/);
  return m ? { 日平均: parseFloat(m[1]), 稼働率: parseFloat(m[2]) } : { 日平均: 0, 稼働率: 0 };
}

function sheetNameToLabel(name) {
  const m = String(name).match(/^(\d{4})(\d{2})(.*)$/);
  if (!m) return null;
  return `${parseInt(m[2], 10)}月${m[3].trim()}`;
}

// ─── Excel Import Parser ──────────────────────────────────────────────────────
function parseWorkbook(wb) {
  const monthlyData = {};
  const dailyData = {};
  let detectedFacilities = [];

  for (const sheetName of wb.SheetNames) {
    const label = sheetNameToLabel(sheetName);
    if (!label) continue;

    const ws = wb.Sheets[sheetName];
    const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
    if (raw.length < 3) continue;

    const headerRow = raw[0] || [];
    const facilityColIndices = [];
    const facilityNames = [];
    for (let ci = 2; ci < headerRow.length; ci++) {
      const name = normalizeText(headerRow[ci]);
      if (name) { facilityColIndices.push(ci); facilityNames.push(name); }
    }
    if (facilityNames.length === 0) continue;

    if (detectedFacilities.length === 0) detectedFacilities = facilityNames;

    const moneyRow = raw[2] || [];
    const avgRow = raw[6] || [];
    const totalRow = raw[4] || [];

    const monthly = {};
    for (let i = 0; i < facilityNames.length; i++) {
      const f = facilityNames[i];
      const ci = facilityColIndices[i];
      const money = parseMoneyCell(moneyRow[ci]);
      const avg = parseDailyAvgCell(avgRow[ci]);
      const totalCell = String(totalRow[ci] || "");
      const totalAttend = extractNum(totalCell, /出席\s*[：:]\s*(\d+)/) || extractNum(totalCell, /出席(\d+)/);
      const absentM = totalCell.match(/欠席[Ⅰ１I]\s*[：:]\s*(\d+)(?!\s*[\(（]加算)/);
      const totalAbsent = absentM ? parseInt(absentM[1], 10) : 0;
      const totalAbsentNoAdd = extractNum(totalCell, /欠席[Ⅰ１I][\(（]加算なし[\)） ]\s*[：:]\s*(\d+)/);

      monthly[f] = {
        売上: money, 日平均: avg.日平均, 稼働率: avg.稼働率,
        出席: totalAttend, 欠席Ⅰ: totalAbsent, 欠席なし: totalAbsentNoAdd, 開所: 0,
      };
    }

    const daily = {};
    facilityNames.forEach((f) => { daily[f] = []; });

    for (let ri = 9; ri < raw.length; ri++) {
      const row = raw[ri] || [];
      const dayVal = row[0];
      const wdVal = String(row[1] || "").trim();
      if (!dayVal || isNaN(Number(dayVal))) continue;
      const day = Number(dayVal);
      if (day < 1 || day > 31) continue;

      for (let i = 0; i < facilityNames.length; i++) {
        const f = facilityNames[i];
        const ci = facilityColIndices[i];
        const parsed = parseCellValue(row[ci]);
        daily[f].push({ day, 曜日: wdVal, ...(parsed !== null ? parsed : { closed: true }) });
        if (parsed !== null) monthly[f].開所 += 1;
      }
    }

    monthlyData[label] = monthly;
    dailyData[label] = daily;
  }

  return { monthlyData, dailyData, facilities: detectedFacilities };
}

// ─── Helpers ──────────────────────────────────────────────────────────────────
const fmt = (n) => Number(n).toLocaleString("ja-JP");
const fmtYen = (n) => `¥${fmt(n)}`;

function unitPrice(d) {
  const billable = (d.出席 || 0) + (d.欠席Ⅰ || 0);
  return billable > 0 ? Math.round(d.売上 / billable) : 0;
}

function computeWeekdayStats(dailyData, selectedMonths, facilities) {
  const acc = {};
  facilities.forEach((f) => {
    acc[f] = {};
    WEEKDAYS.forEach((wd) => { acc[f][wd] = { sumAttend: 0, sumAbsent: 0, sumAbsentNoAdd: 0, count: 0 }; });
  });
  selectedMonths.forEach((m) => {
    const dayRows = dailyData[m];
    if (!dayRows) return;
    facilities.forEach((f) => {
      (dayRows[f] || []).forEach((r) => {
        if (r.closed || !WEEKDAYS.includes(r.曜日)) return;
        acc[f][r.曜日].sumAttend += r.出席 || 0;
        acc[f][r.曜日].sumAbsent += r.欠席Ⅰ || 0;
        acc[f][r.曜日].sumAbsentNoAdd += r.欠席なし || 0;
        acc[f][r.曜日].count += 1;
      });
    });
  });
  const result = {};
  facilities.forEach((f) => {
    result[f] = {};
    WEEKDAYS.forEach((wd) => {
      const a = acc[f][wd];
      const cnt = a.count || 1;
      const total = a.sumAttend + a.sumAbsent + a.sumAbsentNoAdd;
      result[f][wd] = {
        平均出席: Math.round(a.sumAttend / cnt * 10) / 10,
        平均欠席: Math.round(a.sumAbsent / cnt * 10) / 10,
        欠席率: total > 0 ? Math.round(a.sumAbsentNoAdd / total * 1000) / 10 : 0,
      };
    });
  });
  return result;
}

// ─── Excel Export ─────────────────────────────────────────────────────────────
function exportToExcel(monthlyData, selectedMonths, facilities) {
  const wb = XLSX.utils.book_new();
  const months = selectedMonths.length > 0 ? selectedMonths : Object.keys(monthlyData);
  const rows = [["月度", "事業所", "売上", "日平均", "稼働率(%)", "出席", "欠席加算あり", "欠席加算なし", "利用単価"]];
  months.forEach((m) => {
    if (!monthlyData[m]) return;
    facilities.forEach((f) => {
      const d = monthlyData[m][f];
      if (!d) return;
      rows.push([m, f, d.売上, d.日平均, d.稼働率, d.出席, d.欠席Ⅰ, d.欠席なし, unitPrice(d)]);
    });
  });
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws["!cols"] = [8, 14, 12, 8, 10, 8, 14, 14, 10].map((w) => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, ws, "月別サマリー");
  XLSX.writeFile(wb, `売上分析_${months.join("_")}.xlsx`);
}

// ─── UI Parts ─────────────────────────────────────────────────────────────────
function TabBtn({ active, onClick, children }) {
  return (
    <button onClick={onClick} style={{ padding: "8px 18px", border: "none", borderBottom: active ? "3px solid #1e293b" : "3px solid transparent", background: "transparent", color: active ? "#1e293b" : "#94a3b8", fontWeight: active ? 700 : 500, fontSize: 14, cursor: "pointer", fontFamily: "'Noto Sans JP', sans-serif", transition: "all .2s" }}>
      {children}
    </button>
  );
}

function KPI({ label, value, sub, color }) {
  return (
    <div style={{ flex: 1, minWidth: 140, background: "#fff", borderRadius: 10, padding: "16px 18px", boxShadow: "0 1px 4px rgba(0,0,0,.06)", borderLeft: `4px solid ${color || "#64748b"}` }}>
      <div style={{ fontSize: 11, color: "#94a3b8", fontWeight: 600, letterSpacing: 1, marginBottom: 4 }}>{label}</div>
      <div style={{ fontSize: 22, fontWeight: 800, color: "#1e293b" }}>{value}</div>
      {sub && <div style={{ fontSize: 11, color: "#64748b", marginTop: 2 }}>{sub}</div>}
    </div>
  );
}

function CTooltip({ active, payload, label, formatter }) {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background: "#fff", border: "1px solid #e2e8f0", borderRadius: 8, padding: "10px 14px", fontSize: 12, boxShadow: "0 4px 12px rgba(0,0,0,.1)" }}>
      <div style={{ fontWeight: 700, marginBottom: 6, color: "#334155" }}>{label}</div>
      {payload.map((p, i) => (
        <div key={i} style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 3 }}>
          <span style={{ width: 8, height: 8, borderRadius: "50%", background: p.color, display: "inline-block" }} />
          <span style={{ color: "#64748b" }}>{p.name}:</span>
          <span style={{ fontWeight: 600, color: "#1e293b" }}>{formatter ? formatter(p.value) : p.value}</span>
        </div>
      ))}
    </div>
  );
}

function WelcomeScreen({ onOpen }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", minHeight: "60vh", gap: 24 }}>
      <div style={{ fontSize: 64 }}>📊</div>
      <div style={{ textAlign: "center" }}>
        <div style={{ fontSize: 20, fontWeight: 800, color: "#1e293b", marginBottom: 8 }}>Excelファイルを取り込んでください</div>
        <div style={{ fontSize: 14, color: "#64748b", lineHeight: 1.8 }}>
          右上の「📂 データ取込」ボタンから .xlsx ファイルを選択すると<br />
          グラフと集計が自動で表示されます
        </div>
      </div>
      <button onClick={onOpen}
        style={{ padding: "12px 32px", borderRadius: 10, border: "none", background: "#1e293b", color: "#fff", fontSize: 15, fontWeight: 700, cursor: "pointer", fontFamily: "'Noto Sans JP', sans-serif" }}>
        📂 データを取り込む
      </button>
      <div style={{ fontSize: 12, color: "#94a3b8", textAlign: "center", lineHeight: 1.7 }}>
        シート名: 202601, 202602 ... の形式に対応<br />
        取り込んだデータはこのブラウザ画面の外には出ません
      </div>
    </div>
  );
}

function ImportModal({ onClose, onImport }) {
  const [dragging, setDragging] = useState(false);
  const [status, setStatus] = useState("");
  const inputRef = useRef(null);

  const processFile = useCallback((file) => {
    if (!file) return;
    setStatus("読み込み中...");
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array" });
        const parsed = parseWorkbook(wb);
        const months = Object.keys(parsed.monthlyData);
        if (months.length === 0) {
          setStatus("⚠ データを取得できませんでした。シート名（例: 202601）を確認してください。");
          return;
        }
        setStatus(`✓ ${months.length}ヶ月分取得: ${months.join(", ")}　事業所: ${parsed.facilities.join(", ")}`);
        setTimeout(() => { onImport(parsed); onClose(); }, 1000);
      } catch (err) {
        setStatus(`❌ エラー: ${err.message}`);
      }
    };
    reader.readAsArrayBuffer(file);
  }, [onImport, onClose]);

  const onDrop = useCallback((e) => {
    e.preventDefault();
    setDragging(false);
    processFile(e.dataTransfer.files[0]);
  }, [processFile]);

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.5)", zIndex: 1000, display: "flex", alignItems: "center", justifyContent: "center" }}>
      <div style={{ background: "#fff", borderRadius: 16, padding: 32, width: 480, maxWidth: "90vw", boxShadow: "0 20px 60px rgba(0,0,0,.2)" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 20 }}>
          <h2 style={{ margin: 0, fontSize: 18, fontWeight: 800, color: "#1e293b" }}>Excelデータ取込</h2>
          <button onClick={onClose} style={{ border: "none", background: "none", fontSize: 20, cursor: "pointer", color: "#94a3b8" }}>✕</button>
        </div>
        <div
          onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
          onDragLeave={() => setDragging(false)}
          onDrop={onDrop}
          onClick={() => inputRef.current?.click()}
          style={{ border: `2px dashed ${dragging ? "#2563eb" : "#cbd5e1"}`, borderRadius: 12, padding: "40px 20px", textAlign: "center", cursor: "pointer", background: dragging ? "#eff6ff" : "#f8fafc", transition: "all .2s" }}
        >
          <div style={{ fontSize: 40, marginBottom: 12 }}>📂</div>
          <div style={{ fontWeight: 700, color: "#334155", marginBottom: 6 }}>クリックまたはドラッグ&ドロップ</div>
          <div style={{ fontSize: 12, color: "#94a3b8" }}>.xlsx ファイルを選択してください</div>
          <input ref={inputRef} type="file" accept=".xlsx,.xls" style={{ display: "none" }}
            onChange={(e) => processFile(e.target.files[0])} />
        </div>
        {status && (
          <div style={{ marginTop: 16, padding: "10px 14px", borderRadius: 8, fontSize: 13, color: "#334155", background: status.startsWith("✓") ? "#f0fdf4" : status.startsWith("⚠") || status.startsWith("❌") ? "#fef2f2" : "#f8fafc" }}>
            {status}
          </div>
        )}
        <div style={{ marginTop: 16, fontSize: 12, color: "#94a3b8", lineHeight: 1.7 }}>
          対応シート名: 202601, 202602 ... （「暫定」付きも可）<br />
          事業所名はExcelのヘッダー行（1行目）から自動で読み取ります
        </div>
      </div>
    </div>
  );
}

function MonthFilter({ months, selected, onChange }) {
  const allSelected = selected.length === months.length;
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", padding: "10px 28px", background: "#f1f5f9", borderBottom: "1px solid #e2e8f0" }}>
      <span style={{ fontSize: 12, fontWeight: 700, color: "#64748b", marginRight: 4 }}>表示月:</span>
      <button onClick={() => onChange(allSelected ? [] : [...months])}
        style={{ padding: "4px 12px", borderRadius: 20, border: "1px solid #cbd5e1", fontSize: 12, cursor: "pointer", background: allSelected ? "#334155" : "#fff", color: allSelected ? "#fff" : "#64748b", fontWeight: 600 }}>
        全て
      </button>
      {months.map((m) => {
        const active = selected.includes(m);
        return (
          <button key={m} onClick={() => onChange(active ? selected.filter((x) => x !== m) : [...selected, m])}
            style={{ padding: "4px 12px", borderRadius: 20, border: "1px solid #cbd5e1", fontSize: 12, cursor: "pointer", background: active ? "#1e293b" : "#fff", color: active ? "#fff" : "#64748b", fontWeight: 600, transition: "all .15s" }}>
            {m}
          </button>
        );
      })}
    </div>
  );
}

function SalesPanel({ monthlyData, selectedMonths, facilities, colors }) {
  const months = selectedMonths.length > 0 ? selectedMonths : Object.keys(monthlyData);
  const lastMonth = months[months.length - 1];
  const lastData = monthlyData[lastMonth] || {};
  const total = facilities.reduce((s, f) => s + (lastData[f]?.売上 || 0), 0);
  const chartData = months.map((m) => { const row = { month: m }; facilities.forEach((f) => { row[f] = monthlyData[m]?.[f]?.売上 || 0; }); return row; });
  const rateData = months.map((m) => { const row = { month: m }; facilities.forEach((f) => { row[f] = monthlyData[m]?.[f]?.稼働率 || 0; }); return row; });

  return (
    <div>
      <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginBottom: 24 }}>
        {facilities.map((f) => <KPI key={f} label={`${f}（${lastMonth}）`} value={fmtYen(lastData[f]?.売上 || 0)} sub={`稼働率 ${lastData[f]?.稼働率 || 0}%`} color={colors[f]} />)}
        <KPI label={`${lastMonth}合計`} value={fmtYen(total)} color="#334155" />
      </div>
      <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,.06)", marginBottom: 20 }}>
        <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: "#334155" }}>月別売上推移</h3>
        <ResponsiveContainer width="100%" height={300}>
          <BarChart data={chartData} barGap={2}>
            <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
            <XAxis dataKey="month" tick={{ fontSize: 12 }} />
            <YAxis tickFormatter={(v) => `${(v / 10000).toFixed(0)}万`} tick={{ fontSize: 11 }} />
            <Tooltip content={<CTooltip formatter={(v) => fmtYen(v)} />} />
            <Legend wrapperStyle={{ fontSize: 12 }} />
            {facilities.map((f) => <Bar key={f} dataKey={f} fill={colors[f]} radius={[3, 3, 0, 0]} />)}
          </BarChart>
        </ResponsiveContainer>
      </div>
      <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,.06)" }}>
        <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: "#334155" }}>稼働率推移</h3>
        <ResponsiveContainer width="100%" height={280}>
          <LineChart data={rateData}>
            <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
            <XAxis dataKey="month" tick={{ fontSize: 12 }} />
            <YAxis domain={[40, 110]} tickFormatter={(v) => `${v}%`} tick={{ fontSize: 11 }} />
            <Tooltip content={<CTooltip formatter={(v) => `${v}%`} />} />
            <Legend wrapperStyle={{ fontSize: 12 }} />
            {facilities.map((f) => <Line key={f} type="monotone" dataKey={f} stroke={colors[f]} strokeWidth={2.5} dot={{ r: 4 }} />)}
          </LineChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
}

function WeekdayPanel({ monthlyData, dailyData, selectedMonths, facilities, colors }) {
  const [selectedFac, setSelectedFac] = useState("全体");
  const months = selectedMonths.length > 0 ? selectedMonths : Object.keys(monthlyData);
  const hasDailyData = Object.keys(dailyData).length > 0;
  const wdStats = useMemo(() => hasDailyData ? computeWeekdayStats(dailyData, months, facilities) : null, [dailyData, months, facilities, hasDailyData]);

  if (!hasDailyData) return (
    <div style={{ padding: 60, textAlign: "center", color: "#94a3b8" }}>
      <div style={{ fontSize: 48, marginBottom: 16 }}>📊</div>
      <div style={{ fontWeight: 700, fontSize: 16, color: "#64748b" }}>曜日別データを表示するにはExcelを取り込んでください</div>
    </div>
  );

  const chartData = WEEKDAYS.map((wd) => {
    if (selectedFac === "全体") {
      const sum = facilities.reduce((s, f) => s + (wdStats[f]?.[wd]?.平均出席 || 0), 0);
      const avg = Math.round(sum / facilities.length * 10) / 10;
      return { weekday: wd, 平均出席: avg, 空き: Math.round(Math.max(0, 10 - avg) * 10) / 10 };
    }
    const d = wdStats[selectedFac]?.[wd] || {};
    return { weekday: wd, 平均出席: d.平均出席 || 0, 空き: Math.round(Math.max(0, 10 - (d.平均出席 || 0)) * 10) / 10 };
  });

  return (
    <div>
      <div style={{ display: "flex", gap: 8, marginBottom: 20, flexWrap: "wrap" }}>
        {["全体", ...facilities].map((f) => (
          <button key={f} onClick={() => setSelectedFac(f)}
            style={{ padding: "6px 16px", borderRadius: 20, border: "none", fontSize: 13, fontWeight: 600, cursor: "pointer", fontFamily: "'Noto Sans JP', sans-serif", background: selectedFac === f ? (f === "全体" ? "#334155" : colors[f]) : "#f1f5f9", color: selectedFac === f ? "#fff" : "#64748b", transition: "all .2s" }}>
            {f}
          </button>
        ))}
      </div>
      <div style={{ display: "flex", gap: 20, flexWrap: "wrap" }}>
        <div style={{ flex: 2, minWidth: 320, background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: "#334155" }}>曜日別 出席 vs 空き枠</h3>
          <ResponsiveContainer width="100%" height={300}>
            <BarChart data={chartData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
              <XAxis dataKey="weekday" tick={{ fontSize: 13 }} />
              <YAxis domain={[0, 14]} tick={{ fontSize: 11 }} />
              <Tooltip content={<CTooltip formatter={(v) => `${v}人`} />} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
              <Bar dataKey="平均出席" stackId="a" fill={selectedFac === "全体" ? "#334155" : colors[selectedFac]} />
              <Bar dataKey="空き" stackId="a" fill="#e2e8f0" radius={[3, 3, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
        <div style={{ flex: 1, minWidth: 280, background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: "#334155" }}>曜日別 欠席加算なし率</h3>
          <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
            {WEEKDAYS.map((wd) => {
              const rate = selectedFac === "全体"
                ? Math.round(facilities.reduce((s, f) => s + (wdStats[f]?.[wd]?.欠席率 || 0), 0) / facilities.length * 10) / 10
                : wdStats[selectedFac]?.[wd]?.欠席率 || 0;
              const barColor = rate > 20 ? "#ef4444" : rate > 15 ? "#f59e0b" : "#22c55e";
              return (
                <div key={wd} style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <span style={{ width: 20, fontSize: 13, fontWeight: 600, color: "#64748b" }}>{wd}</span>
                  <div style={{ flex: 1, height: 22, background: "#f1f5f9", borderRadius: 6, overflow: "hidden" }}>
                    <div style={{ width: `${Math.min(rate * 2.5, 100)}%`, height: "100%", background: barColor, borderRadius: 6, transition: "width .4s" }} />
                  </div>
                  <span style={{ width: 50, fontSize: 12, fontWeight: 700, color: barColor, textAlign: "right" }}>{rate}%</span>
                </div>
              );
            })}
          </div>
          <div style={{ marginTop: 14, fontSize: 11, color: "#94a3b8", lineHeight: 1.6 }}>🟢 15%以下 🟡 15-20% 🔴 20%超</div>
        </div>
      </div>
      {selectedFac !== "全体" && (
        <div style={{ marginTop: 20, background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,.06)" }}>
          <h3 style={{ margin: "0 0 12px", fontSize: 14, fontWeight: 700, color: "#334155" }}>詳細テーブル（{selectedFac}）</h3>
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
              <thead>
                <tr style={{ borderBottom: "2px solid #e2e8f0" }}>
                  {["曜日", "平均出席", "平均欠席", "欠席加算なし率", "空き枠"].map((h) => (
                    <th key={h} style={{ padding: "8px 12px", textAlign: "right", color: "#64748b", fontWeight: 600, fontSize: 12 }}>{h}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {WEEKDAYS.map((wd) => {
                  const d = wdStats[selectedFac]?.[wd] || {};
                  const vacancy = Math.round(Math.max(0, 10 - (d.平均出席 || 0)) * 10) / 10;
                  return (
                    <tr key={wd} style={{ borderBottom: "1px solid #f1f5f9" }}>
                      <td style={{ padding: "8px 12px", fontWeight: 700, textAlign: "right" }}>{wd}</td>
                      <td style={{ padding: "8px 12px", textAlign: "right" }}>{d.平均出席 || 0}</td>
                      <td style={{ padding: "8px 12px", textAlign: "right" }}>{d.平均欠席 || 0}</td>
                      <td style={{ padding: "8px 12px", textAlign: "right", color: (d.欠席率 || 0) > 20 ? "#ef4444" : (d.欠席率 || 0) > 15 ? "#f59e0b" : "#22c55e", fontWeight: 700 }}>{d.欠席率 || 0}%</td>
                      <td style={{ padding: "8px 12px", textAlign: "right", color: vacancy >= 2 ? "#2563eb" : "#94a3b8", fontWeight: vacancy >= 2 ? 700 : 400 }}>{vacancy}人</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}

function AbsencePanel({ monthlyData, selectedMonths, facilities, colors }) {
  const months = selectedMonths.length > 0 ? selectedMonths : Object.keys(monthlyData);
  const lastMonth = months[months.length - 1];
  const prevMonth = months[months.length - 2];
  const getRate = (m, f) => { const d = monthlyData[m]?.[f]; if (!d) return 0; const total = (d.出席 || 0) + (d.欠席Ⅰ || 0) + (d.欠席なし || 0); return total > 0 ? Math.round(d.欠席なし / total * 1000) / 10 : 0; };
  const chartData = months.map((m) => { const row = { month: m }; facilities.forEach((f) => { row[f] = getRate(m, f); }); return row; });
  const countData = months.map((m) => { const row = { month: m }; facilities.forEach((f) => { row[f] = monthlyData[m]?.[f]?.欠席なし || 0; }); return row; });

  return (
    <div>
      <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginBottom: 24 }}>
        {facilities.map((f) => {
          const last = monthlyData[lastMonth]?.[f];
          if (!last) return null;
          const rate = getRate(lastMonth, f);
          const diff = prevMonth ? rate - getRate(prevMonth, f) : null;
          return <KPI key={f} label={`${f}（${lastMonth}）`} value={`${last.欠席なし || 0}件`} sub={`${rate}%${diff !== null ? `　前月比 ${diff > 0 ? "+" : ""}${diff.toFixed(1)}pt` : ""}`} color={colors[f]} />;
        })}
      </div>
      <div style={{ display: "flex", gap: 20, flexWrap: "wrap" }}>
        <div style={{ flex: 1, minWidth: 320, background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: "#334155" }}>欠席加算なし率の推移</h3>
          <ResponsiveContainer width="100%" height={280}>
            <LineChart data={chartData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
              <XAxis dataKey="month" tick={{ fontSize: 12 }} />
              <YAxis tickFormatter={(v) => `${v}%`} tick={{ fontSize: 11 }} />
              <Tooltip content={<CTooltip formatter={(v) => `${v}%`} />} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
              {facilities.map((f) => <Line key={f} type="monotone" dataKey={f} stroke={colors[f]} strokeWidth={2.5} dot={{ r: 4 }} />)}
            </LineChart>
          </ResponsiveContainer>
        </div>
        <div style={{ flex: 1, minWidth: 320, background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,.06)" }}>
          <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: "#334155" }}>欠席加算なし件数</h3>
          <ResponsiveContainer width="100%" height={280}>
            <BarChart data={countData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
              <XAxis dataKey="month" tick={{ fontSize: 12 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip content={<CTooltip formatter={(v) => `${v}件`} />} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
              {facilities.map((f) => <Bar key={f} dataKey={f} fill={colors[f]} radius={[3, 3, 0, 0]} />)}
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>
    </div>
  );
}

function UnitPricePanel({ monthlyData, selectedMonths, facilities, colors }) {
  const months = selectedMonths.length > 0 ? selectedMonths : Object.keys(monthlyData);
  const lastMonth = months[months.length - 1];
  const prevMonth = months[months.length - 2];
  const chartData = months.map((m) => { const row = { month: m }; facilities.forEach((f) => { row[f] = unitPrice(monthlyData[m]?.[f] || {}); }); return row; });
  const avgUp = Math.round(facilities.reduce((s, f) => s + unitPrice(monthlyData[lastMonth]?.[f] || {}), 0) / (facilities.length || 1));

  return (
    <div>
      <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginBottom: 24 }}>
        {facilities.map((f) => {
          const up = unitPrice(monthlyData[lastMonth]?.[f] || {});
          const upPrev = prevMonth ? unitPrice(monthlyData[prevMonth]?.[f] || {}) : null;
          return <KPI key={f} label={`${f}（${lastMonth}）`} value={fmtYen(up)} sub={upPrev !== null ? `前月比 ${up - upPrev > 0 ? "+" : ""}${fmtYen(up - upPrev)}` : ""} color={colors[f]} />;
        })}
        <KPI label="全体平均" value={fmtYen(avgUp)} color="#334155" />
      </div>
      <div style={{ background: "#fff", borderRadius: 12, padding: 20, boxShadow: "0 1px 4px rgba(0,0,0,.06)" }}>
        <h3 style={{ margin: "0 0 16px", fontSize: 14, fontWeight: 700, color: "#334155" }}>利用単価推移（売上÷請求可能数）</h3>
        <ResponsiveContainer width="100%" height={320}>
          <BarChart data={chartData} barGap={2}>
            <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
            <XAxis dataKey="month" tick={{ fontSize: 12 }} />
            <YAxis domain={[7000, 16000]} tickFormatter={(v) => `${(v / 1000).toFixed(0)}千`} tick={{ fontSize: 11 }} />
            <Tooltip content={<CTooltip formatter={(v) => fmtYen(v)} />} />
            <Legend wrapperStyle={{ fontSize: 12 }} />
            {facilities.map((f) => <Bar key={f} dataKey={f} fill={colors[f]} radius={[3, 3, 0, 0]} />)}
          </BarChart>
        </ResponsiveContainer>
      </div>
      <div style={{ marginTop: 20, background: "#f0fdf4", borderRadius: 12, padding: 16, border: "1px solid #bbf7d0" }}>
        <div style={{ fontWeight: 700, fontSize: 13, color: "#166534", marginBottom: 6 }}>📖 読み方</div>
        <div style={{ fontSize: 12, color: "#15803d", lineHeight: 1.8 }}>
          利用単価＝同じ稼働率でも得られる報酬の違いを示す指標。加算の取得状況を反映する。<br />
          事業所間の差は、加算構成の違いや利用者層の違いから生じる。
        </div>
      </div>
    </div>
  );
}

// ─── Main ─────────────────────────────────────────────────────────────────────
const TABS = [
  { id: "sales", label: "売上・稼働率" },
  { id: "weekday", label: "曜日別分析" },
  { id: "absence", label: "欠席加算なし" },
  { id: "unit", label: "利用単価" },
];

export default function Dashboard() {
  const [tab, setTab] = useState("sales");
  const [showImport, setShowImport] = useState(false);
  const [monthlyData, setMonthlyData] = useState({});
  const [dailyData, setDailyData] = useState({});
  const [facilities, setFacilities] = useState([]);
  const [colors, setColors] = useState({});
  const [selectedMonths, setSelectedMonths] = useState([]);
  const [importedLabel, setImportedLabel] = useState("");

  const allMonths = Object.keys(monthlyData);
  const isImported = facilities.length > 0;

  const handleImport = useCallback(({ monthlyData: md, dailyData: dd, facilities: facs }) => {
    const colorMap = {};
    facs.forEach((f, i) => { colorMap[f] = COLOR_PALETTE[i % COLOR_PALETTE.length]; });
    setMonthlyData(md);
    setDailyData(dd);
    setFacilities(facs);
    setColors(colorMap);
    setSelectedMonths(Object.keys(md));
    setImportedLabel(`${Object.keys(md).join("、")}　事業所: ${facs.join("、")}`);
  }, []);

  const panelProps = { monthlyData, selectedMonths, facilities, colors };

  return (
    <div style={{ minHeight: "100vh", background: "#f8fafc", fontFamily: "'Noto Sans JP', 'Hiragino Sans', sans-serif" }}>
      <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+JP:wght@400;500;600;700;800&display=swap" rel="stylesheet" />
      {showImport && <ImportModal onClose={() => setShowImport(false)} onImport={handleImport} />}

      <div style={{ background: "linear-gradient(135deg, #1e293b 0%, #334155 100%)", padding: "24px 28px 0", color: "#fff" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", flexWrap: "wrap", gap: 12 }}>
          <div>
            <h1 style={{ margin: 0, fontSize: 20, fontWeight: 800, letterSpacing: 1 }}>障害福祉部 経営分析ダッシュボード</h1>
            <p style={{ margin: "4px 0 0", fontSize: 12, color: "#94a3b8" }}>
              {isImported ? importedLabel : "Excelファイルを取り込むとデータが表示されます"}
            </p>
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            <button onClick={() => setShowImport(true)}
              style={{ padding: "8px 20px", borderRadius: 8, border: "1px solid rgba(255,255,255,.4)", background: "rgba(255,255,255,.15)", color: "#fff", fontSize: 13, fontWeight: 600, cursor: "pointer", display: "flex", alignItems: "center", gap: 6, fontFamily: "'Noto Sans JP', sans-serif" }}>
              📂 データ取込
            </button>
            {isImported && (
              <button onClick={() => exportToExcel(monthlyData, selectedMonths, facilities)}
                style={{ padding: "8px 20px", borderRadius: 8, border: "1px solid rgba(255,255,255,.3)", background: "rgba(255,255,255,.1)", color: "#fff", fontSize: 13, fontWeight: 600, cursor: "pointer", display: "flex", alignItems: "center", gap: 6, fontFamily: "'Noto Sans JP', sans-serif" }}>
                📥 Excel出力
              </button>
            )}
          </div>
        </div>
        {isImported && (
          <div style={{ display: "flex", gap: 0, marginTop: 16, borderBottom: "1px solid rgba(255,255,255,.1)" }}>
            {TABS.map((t) => <TabBtn key={t.id} active={tab === t.id} onClick={() => setTab(t.id)}>{t.label}</TabBtn>)}
          </div>
        )}
      </div>

      {isImported && allMonths.length > 0 && (
        <MonthFilter months={allMonths} selected={selectedMonths} onChange={setSelectedMonths} />
      )}

      <div style={{ padding: "24px 28px 40px", maxWidth: 1100, margin: "0 auto" }}>
        {!isImported && <WelcomeScreen onOpen={() => setShowImport(true)} />}
        {isImported && tab === "sales" && <SalesPanel {...panelProps} />}
        {isImported && tab === "weekday" && <WeekdayPanel {...panelProps} dailyData={dailyData} />}
        {isImported && tab === "absence" && <AbsencePanel {...panelProps} />}
        {isImported && tab === "unit" && <UnitPricePanel {...panelProps} />}
      </div>
    </div>
  );
}
