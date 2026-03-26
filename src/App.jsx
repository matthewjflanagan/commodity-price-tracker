import { useState, useEffect, useCallback, useRef } from 'react'
import {
  LineChart, Line, BarChart, Bar, XAxis, YAxis, CartesianGrid,
  Tooltip, Legend, ResponsiveContainer, ReferenceLine, Cell
} from 'recharts'
import ExcelJS from 'exceljs'
import './App.css'

// ─────────────────────────────────────────────────────────────
// CONSTANTS
// ─────────────────────────────────────────────────────────────

const COMMODITIES = {
  'Structural Steel': {
    seriesId: 'WPU101',
    description: 'Hot-rolled bars, plates, structural shapes',
    range: [280, 420],
    icon: '🏗️',
  },
  'Copper': {
    seriesId: 'WPU102501',
    description: 'Wire, rod, bar, and pipe',
    range: [380, 580],
    icon: '🔌',
  },
  'Aluminum': {
    seriesId: 'WPU102502',
    description: 'Aluminum mill shapes',
    range: [220, 340],
    icon: '⚙️',
  },
  'Industrial Electricity': {
    seriesId: 'WPU054',
    description: 'Commercial & industrial electric power',
    range: [160, 260],
    icon: '⚡',
  },
}

const STATUS_COLORS = { 'On Track': '#16a34a', 'Watch': '#d97706', 'Escalate': '#dc2626' }
const NAVY = '#1F3864'
const GOLD = '#C8A84B'

// ─────────────────────────────────────────────────────────────
// DATA: BLS API FETCH
// ─────────────────────────────────────────────────────────────

/**
 * Fetch PPI data from BLS Public Data API v2 (no key required).
 * Returns array of { date, value } or null on failure.
 * BLS index: 1982 = 100. A value of 320 = 3.2× the 1982 baseline price.
 */
async function fetchBLSSeries(seriesId, startYear, endYear) {
  try {
    const res = await fetch('https://api.bls.gov/publicAPI/v2/timeseries/data/', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        seriesid: [seriesId],
        startyear: String(startYear),
        endyear: String(endYear),
      }),
    })
    if (!res.ok) return null
    const json = await res.json()
    if (json.status !== 'REQUEST_SUCCEEDED') return null

    const raw = json.Results.series[0].data
    const records = raw
      .filter(d => d.period.startsWith('M') && d.period !== 'M13')
      .map(d => {
        const month = parseInt(d.period.slice(1), 10)
        const year  = parseInt(d.year, 10)
        return {
          date:  new Date(year, month - 1, 1),
          value: parseFloat(d.value),
          label: new Date(year, month - 1, 1).toLocaleDateString('en-US', { month: 'short', year: '2-digit' }),
        }
      })
      .sort((a, b) => a.date - b.date)

    return records.length >= 3 ? records : null
  } catch {
    return null
  }
}

// ─────────────────────────────────────────────────────────────
// DATA: SYNTHETIC FALLBACK
// ─────────────────────────────────────────────────────────────

/**
 * Realistic synthetic PPI using mean-reverting random walk.
 * Seeded per commodity for consistent demo behaviour.
 * Includes occasional supply-chain shock events (5% chance/month).
 */
function seededRandom(seed) {
  let s = seed
  return () => {
    s = (s * 1664525 + 1013904223) & 0xffffffff
    return (s >>> 0) / 0xffffffff
  }
}

function generateSyntheticData(seriesId, monthsBack) {
  const seed  = seriesId.split('').reduce((a, c) => a + c.charCodeAt(0), 0)
  const rand  = seededRandom(seed)
  const meta  = Object.values(COMMODITIES).find(c => c.seriesId === seriesId)
  const [lo, hi] = meta.range
  const mid   = (lo + hi) / 2
  const vol   = (hi - lo) * 0.015

  const today = new Date()
  const records = []
  let current = mid + (rand() - 0.5) * (hi - lo) * 0.4

  for (let i = monthsBack; i >= 0; i--) {
    const d = new Date(today.getFullYear(), today.getMonth() - i, 1)
    const reversion = 0.04 * (mid - current)
    const noise = (rand() - 0.5) * 2 * vol
    const shock = rand() < 0.05 ? (rand() > 0.5 ? 3 : -3) * vol : 0
    current = Math.max(lo * 0.85, Math.min(hi * 1.15, current + reversion + noise + shock))
    records.push({
      date:  d,
      value: Math.round(current * 10) / 10,
      label: d.toLocaleDateString('en-US', { month: 'short', year: '2-digit' }),
    })
  }
  return records
}

// ─────────────────────────────────────────────────────────────
// CALCULATION: VARIANCE TABLE
// ─────────────────────────────────────────────────────────────

/**
 * Core procurement math:
 *   $ variance        = actual - baseline  (positive = over budget)
 *   % variance        = ($ variance / baseline) × 100
 *   Cumulative var.   = running sum of $ variance over the period
 *
 * Status ladder (industry-standard for capital projects):
 *   |%| ≤ threshold          → On Track
 *   threshold < |%| ≤ 2×     → Watch   (initiate supplier conversation)
 *   |%| > 2× threshold       → Escalate (formal escalation required)
 */
function buildVarianceTable(data, baseline, thresholdPct) {
  let cumulative = 0
  return data.map(row => {
    const dollarVar = row.value - baseline
    const pctVar    = (dollarVar / baseline) * 100
    cumulative     += dollarVar
    const absPct    = Math.abs(pctVar)
    const status    =
      absPct <= thresholdPct        ? 'On Track' :
      absPct <= thresholdPct * 2    ? 'Watch'    :
                                      'Escalate'
    return { ...row, baseline, dollarVar, pctVar, cumulative, status }
  })
}

/**
 * Derive the four KPI metrics for executive reporting.
 */
function computeKPIs(rows, threshold) {
  if (!rows.length) return null
  const latest = rows[rows.length - 1]
  const prior  = rows.length > 1 ? rows[rows.length - 2] : latest
  const peakRow = rows.reduce((a, b) => Math.abs(b.pctVar) > Math.abs(a.pctVar) ? b : a)
  return {
    currentPct:    Math.round(latest.pctVar * 100) / 100,
    priorPct:      Math.round(prior.pctVar * 100) / 100,
    peakPct:       Math.round(peakRow.pctVar * 100) / 100,
    cumulativeVar: Math.round(latest.cumulative * 100) / 100,
    escalateCount: rows.filter(r => r.status === 'Escalate').length,
    watchCount:    rows.filter(r => r.status === 'Watch').length,
    totalMonths:   rows.length,
    currentStatus: latest.status,
    currentLabel:  latest.label,
    currentValue:  latest.value,
  }
}

// ─────────────────────────────────────────────────────────────
// REPORT: LEADERSHIP SUMMARY
// ─────────────────────────────────────────────────────────────

/**
 * Auto-generate a weekly procurement leadership update.
 * Recommendation escalation ladder:
 *   On Track  → routine monitoring
 *   Watch     → initiate supplier conversation + review contract clauses
 *   Escalate (1-2 mo) → formal escalation to Sourcing Manager
 *   Escalate (3+ mo)  → contract amendment review may be required
 */
function generateSummary(commodity, kpis, baseline, threshold, isLive) {
  const dir = kpis.currentPct >= 0 ? 'above' : 'below'
  const abs = Math.abs(kpis.currentPct).toFixed(1)
  const dataNote = isLive ? 'BLS PPI LIVE DATA' : 'DEMO / SYNTHETIC DATA'
  const today = new Date().toLocaleDateString('en-US', { month: 'long', day: 'numeric', year: 'numeric' })

  let rec
  if (kpis.currentStatus === 'On Track') {
    rec = 'Continue routine monitoring. No action required at this time.'
  } else if (kpis.currentStatus === 'Watch') {
    rec = `Initiate informal supplier conversation to gauge market outlook. Review contract escalation clauses and prepare variance documentation.`
  } else if (kpis.escalateCount >= 3) {
    rec = `ESCALATE to Sourcing Manager immediately. Sustained exceedance (${kpis.escalateCount} months) may trigger contract amendment review. Prepare formal cost impact report and schedule supplier negotiation meeting.`
  } else {
    rec = `Escalate to Sourcing Manager. Initiate supplier conversation. Review contract terms for price adjustment mechanisms.`
  }

  return `COMMODITY PRICE UPDATE — ${today.toUpperCase()} | ${dataNote}
${'─'.repeat(68)}

${COMMODITIES[commodity].icon}  ${commodity.toUpperCase()}: ${kpis.currentStatus.toUpperCase()}

Current price is ${abs}% ${dir} baseline contract price of ${baseline.toFixed(1)} (index units).

Reporting period: ${kpis.totalMonths} months analyzed
  • Months in Escalate status:  ${kpis.escalateCount} of ${kpis.totalMonths}
  • Months in Watch status:     ${kpis.watchCount} of ${kpis.totalMonths}
  • Alert threshold:            ±${threshold.toFixed(1)}%
  • Escalate threshold:         ±${(threshold * 2).toFixed(1)}%

KPI SUMMARY:
  • Current variance:           ${kpis.currentPct >= 0 ? '+' : ''}${kpis.currentPct.toFixed(2)}% (${kpis.currentLabel})
  • Peak variance (period):     ${kpis.peakPct >= 0 ? '+' : ''}${kpis.peakPct.toFixed(2)}%
  • Cumulative cost exposure:   ${kpis.cumulativeVar >= 0 ? '+' : ''}${kpis.cumulativeVar.toFixed(2)} index-units
    (Multiply by contract volume to convert to USD)

RECOMMENDATION:
  ${rec}

${'─'.repeat(68)}
Prepared by: Flanagan Sourcing Intelligence Portfolio
Data Source: U.S. Bureau of Labor Statistics — Producer Price Index`
}

// ─────────────────────────────────────────────────────────────
// EXPORT: EXCEL
// ─────────────────────────────────────────────────────────────

async function exportToExcel(rows, commodity, baseline, kpis, summaryText) {
  const wb = new ExcelJS.Workbook()
  wb.creator = 'Flanagan Sourcing Intelligence'
  wb.created = new Date()

  const actionMap = {
    'On Track': 'Routine monitoring',
    'Watch':    'Initiate supplier conversation',
    'Escalate': 'Escalate to Sourcing Manager',
  }
  const statusFill = {
    'On Track': { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD4EDDA' } },
    'Watch':    { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF3CD' } },
    'Escalate': { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } },
  }
  const navyFill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F3864' } }
  const goldFill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC8A84B' } }
  const thinBorder = {
    top: { style: 'thin', color: { argb: 'FFCCCCCC' } },
    left: { style: 'thin', color: { argb: 'FFCCCCCC' } },
    bottom: { style: 'thin', color: { argb: 'FFCCCCCC' } },
    right: { style: 'thin', color: { argb: 'FFCCCCCC' } },
  }

  // ── Sheet 1: Variance Analysis ──
  const ws1 = wb.addWorksheet('Variance Analysis')
  ws1.columns = [
    { key: 'month',   width: 14 },
    { key: 'actual',  width: 14 },
    { key: 'base',    width: 14 },
    { key: 'dvar',    width: 13 },
    { key: 'pvar',    width: 13 },
    { key: 'cumul',   width: 17 },
    { key: 'status',  width: 13 },
    { key: 'action',  width: 30 },
  ]

  // Title row
  ws1.mergeCells('A1:H1')
  const titleCell = ws1.getCell('A1')
  titleCell.value = `COMMODITY PRICE VARIANCE ANALYSIS — ${commodity.toUpperCase()}`
  titleCell.font  = { color: { argb: 'FFFFFFFF' }, bold: true, size: 13, name: 'Calibri' }
  titleCell.fill  = navyFill
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' }
  ws1.getRow(1).height = 28

  // Sub-title row
  ws1.mergeCells('A2:H2')
  const subCell = ws1.getCell('A2')
  subCell.value = `Generated: ${new Date().toLocaleDateString()} | Baseline: ${baseline.toFixed(1)} | Source: BLS PPI`
  subCell.font  = { color: { argb: 'FFFFFFFF' }, size: 10, name: 'Calibri' }
  subCell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2E4D8A' } }
  subCell.alignment = { horizontal: 'center' }

  // Header row
  const headers = ['Month', 'Actual Index', 'Baseline Price', '$ Variance', '% Variance', 'Cumulative Var.', 'Status', 'Action']
  const headerRow = ws1.getRow(4)
  headerRow.height = 20
  headers.forEach((h, i) => {
    const cell = headerRow.getCell(i + 1)
    cell.value = h
    cell.font  = { color: { argb: 'FFFFFFFF' }, bold: true, size: 10, name: 'Calibri' }
    cell.fill  = goldFill
    cell.alignment = { horizontal: 'center', vertical: 'middle' }
    cell.border = thinBorder
  })

  // Data rows
  rows.forEach((r, i) => {
    const row = ws1.getRow(5 + i)
    const values = [
      r.label,
      parseFloat(r.value.toFixed(1)),
      parseFloat(r.baseline.toFixed(1)),
      parseFloat(r.dollarVar.toFixed(2)),
      parseFloat(r.pctVar.toFixed(2)),
      parseFloat(r.cumulative.toFixed(2)),
      r.status,
      actionMap[r.status],
    ]
    values.forEach((v, ci) => {
      const cell = row.getCell(ci + 1)
      cell.value = v
      cell.font  = { size: 10, name: 'Calibri' }
      cell.border = thinBorder
      cell.alignment = { horizontal: ci === 0 ? 'left' : 'center', vertical: 'middle' }
      if (ci >= 6) cell.fill = statusFill[r.status]
    })
  })

  ws1.views = [{ state: 'frozen', ySplit: 4 }]

  // ── Sheet 2: Leadership Summary ──
  const ws2 = wb.addWorksheet('Leadership Summary')
  ws2.getColumn(1).width = 80

  ws2.mergeCells('A1:A2')
  const s2title = ws2.getCell('A1')
  s2title.value = `PROCUREMENT LEADERSHIP SUMMARY — ${commodity.toUpperCase()}`
  s2title.font  = { color: { argb: 'FFFFFFFF' }, bold: true, size: 12, name: 'Calibri' }
  s2title.fill  = navyFill
  s2title.alignment = { horizontal: 'center', vertical: 'middle' }
  ws2.getRow(1).height = 28

  summaryText.split('\n').forEach((line, i) => {
    const cell = ws2.getCell(`A${i + 3}`)
    cell.value = line
    cell.font  = { size: 9, name: 'Courier New' }
    ws2.getRow(i + 3).height = 14
  })

  // Trigger browser download
  const buffer = await wb.xlsx.writeBuffer()
  const blob   = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
  const url    = URL.createObjectURL(blob)
  const a      = document.createElement('a')
  a.href       = url
  a.download   = `${commodity.replace(/ /g, '_')}_variance_${new Date().toISOString().slice(0, 10)}.xlsx`
  a.click()
  URL.revokeObjectURL(url)
}

// ─────────────────────────────────────────────────────────────
// CUSTOM CHART TOOLTIP
// ─────────────────────────────────────────────────────────────

function TrendTooltip({ active, payload, label }) {
  if (!active || !payload?.length) return null
  const d = payload[0]?.payload
  if (!d) return null
  const varColor = d.pctVar >= 0 ? '#dc2626' : '#16a34a'
  return (
    <div style={{ background: '#fff', border: `1px solid #dce3ef`, borderRadius: 6, padding: '10px 14px', fontSize: '0.78rem', boxShadow: '0 4px 16px rgba(31,56,100,0.12)' }}>
      <div style={{ fontFamily: 'Barlow Semi Condensed', fontWeight: 700, color: NAVY, marginBottom: 6, letterSpacing: '0.05em' }}>{label}</div>
      <div style={{ display: 'flex', flexDirection: 'column', gap: 3 }}>
        <span style={{ color: STATUS_COLORS[d.status] || NAVY }}>● Actual: <b>{d.value?.toFixed(1)}</b></span>
        <span style={{ color: NAVY }}>— Baseline: <b>{d.baseline?.toFixed(1)}</b></span>
        <span style={{ color: varColor }}>▲ Variance: <b>{d.pctVar >= 0 ? '+' : ''}{d.pctVar?.toFixed(2)}%</b></span>
        <span style={{ fontSize: '0.72rem', marginTop: 2 }}>
          <StatusPill status={d.status} />
        </span>
      </div>
    </div>
  )
}

function BarTooltip({ active, payload, label }) {
  if (!active || !payload?.length) return null
  const val = payload[0]?.value
  return (
    <div style={{ background: '#fff', border: '1px solid #dce3ef', borderRadius: 6, padding: '8px 12px', fontSize: '0.78rem', boxShadow: '0 4px 16px rgba(31,56,100,0.12)' }}>
      <div style={{ fontFamily: 'Barlow Semi Condensed', fontWeight: 700, color: NAVY, marginBottom: 4 }}>{label}</div>
      <span style={{ color: val >= 0 ? '#dc2626' : '#16a34a', fontWeight: 700 }}>
        {val >= 0 ? '+' : ''}{val?.toFixed(2)}%
      </span>
    </div>
  )
}

// ─────────────────────────────────────────────────────────────
// SMALL COMPONENTS
// ─────────────────────────────────────────────────────────────

function StatusPill({ status }) {
  const cls = status === 'On Track' ? 'on-track' : status === 'Watch' ? 'watch' : 'escalate'
  return <span className={`status-pill ${cls}`}>{status}</span>
}

function VarCell({ value, suffix = '' }) {
  const cls = value > 0 ? 'var-pos' : value < 0 ? 'var-neg' : 'var-zero'
  const sign = value > 0 ? '+' : ''
  return <span className={cls}>{sign}{value.toFixed(2)}{suffix}</span>
}

function SectionHeader({ letter, title }) {
  return (
    <div className="section-header">
      <span className="section-letter">{letter}</span>
      <span className="section-title">{title}</span>
    </div>
  )
}

// ─────────────────────────────────────────────────────────────
// MAIN APP
// ─────────────────────────────────────────────────────────────

export default function App() {
  // ── Controls ──
  const [commodity,  setCommodity]  = useState('Structural Steel')
  const [baseline,   setBaseline]   = useState(350)
  const [threshold,  setThreshold]  = useState(5)
  const [lookback,   setLookback]   = useState(12)

  // ── Data state ──
  const [rows,    setRows]    = useState([])
  const [isLive,  setIsLive]  = useState(false)
  const [loading, setLoading] = useState(true)

  // ── UI state ──
  const [copied,  setCopied]  = useState(false)
  const summaryRef = useRef(null)

  // ── Load data when commodity or lookback changes ──
  const loadData = useCallback(async () => {
    setLoading(true)
    const meta = COMMODITIES[commodity]
    const today = new Date()
    const startYear = new Date(today.getFullYear(), today.getMonth() - lookback - 1, 1).getFullYear()
    const endYear   = today.getFullYear()

    const live = await fetchBLSSeries(meta.seriesId, startYear, endYear)

    let records
    let usedLive = false

    if (live && live.length >= 3) {
      // Trim to lookback window
      const cutoff = new Date(today.getFullYear(), today.getMonth() - lookback, 1)
      records = live.filter(r => r.date >= cutoff)
      usedLive = true
    } else {
      records = generateSyntheticData(meta.seriesId, lookback)
    }

    setIsLive(usedLive)
    setLoading(false)

    // Store raw records so we can recalculate on baseline/threshold change
    setRawRecords(records)
  }, [commodity, lookback])

  const [rawRecords, setRawRecords] = useState([])

  useEffect(() => { loadData() }, [loadData])

  // ── Recalculate variance whenever controls change ──
  useEffect(() => {
    if (rawRecords.length) {
      setRows(buildVarianceTable(rawRecords, baseline, threshold))
    }
  }, [rawRecords, baseline, threshold])

  const kpis    = rows.length ? computeKPIs(rows, threshold) : null
  const summary = kpis ? generateSummary(commodity, kpis, baseline, threshold, isLive) : ''

  // ── Alert banner config ──
  const alertConfig = kpis ? {
    'On Track': { cls: 'ok',       icon: '✅', text: `${commodity} is within ±${threshold}% of baseline. Continue routine monitoring.` },
    'Watch':    { cls: 'watch',    icon: '⚠️', text: `${commodity} is ${Math.abs(kpis.currentPct).toFixed(1)}% ${kpis.currentPct >= 0 ? 'above' : 'below'} baseline. Initiate supplier conversation.` },
    'Escalate': { cls: 'escalate', icon: '🚨', text: `ESCALATE — ${commodity} is ${Math.abs(kpis.currentPct).toFixed(1)}% ${kpis.currentPct >= 0 ? 'above' : 'below'} baseline. ${kpis.escalateCount} of ${kpis.totalMonths} months exceeded escalate threshold.` },
  }[kpis.currentStatus] : null

  // ── Bar chart colors ──
  const barColors = rows.map(r => STATUS_COLORS[r.status] || NAVY)

  // ── Copy to clipboard ──
  const handleCopy = () => {
    navigator.clipboard.writeText(summary).then(() => {
      setCopied(true)
      setTimeout(() => setCopied(false), 2500)
    })
  }

  // ── Excel export ──
  const handleExport = async () => {
    if (rows.length && kpis) await exportToExcel(rows, commodity, baseline, kpis, summary)
  }

  // ── Render ──
  return (
    <div className="app-shell">

      {/* ── HEADER ── */}
      <header className="app-header">
        <div className="header-left">
          <div className="header-icon">📈</div>
          <div>
            <div className="header-title">Commodity Price Tracker</div>
            <div className="header-subtitle">Variance Analyzer · Flanagan Sourcing Intelligence</div>
          </div>
        </div>
        <div className="header-right">
          {loading ? (
            <span className="data-badge badge-loading">⟳ Loading…</span>
          ) : isLive ? (
            <span className="data-badge badge-live">● Live BLS Data</span>
          ) : (
            <span className="data-badge badge-demo">◌ Demo Mode</span>
          )}
        </div>
      </header>

      {/* ── SIDEBAR ── */}
      <aside className="sidebar">

        <div>
          <div className="sidebar-section-label">Commodity</div>
          <div className="control-group">
            <select value={commodity} onChange={e => setCommodity(e.target.value)}>
              {Object.keys(COMMODITIES).map(k => (
                <option key={k}>{k}</option>
              ))}
            </select>
          </div>
          {COMMODITIES[commodity] && (
            <div className="commodity-card-mini" style={{ marginTop: 10 }}>
              <div className="series">BLS Series: {COMMODITIES[commodity].seriesId}</div>
              <div className="desc">{COMMODITIES[commodity].description}</div>
            </div>
          )}
        </div>

        <div>
          <div className="sidebar-section-label">Contract Controls</div>

          <div className="control-group" style={{ marginBottom: 14 }}>
            <label className="control-label">Baseline Contract Price</label>
            <input
              type="number"
              min={50} max={1000} step={1}
              value={baseline}
              onChange={e => setBaseline(parseFloat(e.target.value) || 0)}
            />
            <div className="control-hint">PPI index value at contract award date</div>
          </div>

          <div className="control-group">
            <label className="control-label">Variance Alert Threshold</label>
            <div className="range-display">{threshold}%</div>
            <input
              type="range"
              min={1} max={25} step={1}
              value={threshold}
              onChange={e => setThreshold(parseInt(e.target.value))}
            />
            <div className="control-hint">
              Watch: &gt;{threshold}% · Escalate: &gt;{threshold * 2}%
            </div>
          </div>
        </div>

        <div>
          <div className="sidebar-section-label">Lookback Period</div>
          <div className="lookback-btns">
            {[6, 12, 24].map(m => (
              <button
                key={m}
                className={`lookback-btn ${lookback === m ? 'active' : ''}`}
                onClick={() => setLookback(m)}
              >
                {m}mo
              </button>
            ))}
          </div>
        </div>

        <div style={{ marginTop: 'auto' }}>
          <div className="sidebar-section-label">About</div>
          <div style={{ fontSize: '0.68rem', color: 'rgba(255,255,255,0.35)', lineHeight: 1.6 }}>
            Tracks real BLS Producer Price Index against your contract baseline.
            Refreshes from BLS API hourly. Falls back to demo data if unavailable.
          </div>
        </div>

      </aside>

      {/* ── MAIN ── */}
      <main className="main-content">

        {loading && (
          <div className="loading-state">
            <div className="spinner" />
            <span style={{ fontFamily: 'Barlow Semi Condensed', letterSpacing: '0.1em', fontSize: '0.8rem' }}>
              FETCHING BLS DATA…
            </span>
          </div>
        )}

        {!loading && kpis && (
          <>
            {/* ── ALERT BANNER ── */}
            <div className={`alert-banner ${alertConfig.cls}`}>
              <span className="alert-icon">{alertConfig.icon}</span>
              <span>{alertConfig.text}</span>
            </div>

            {/* ── SECTION A: TREND CHARTS ── */}
            <div className="card">
              <SectionHeader letter="A" title="Price Trend — Actual vs. Baseline Contract Price" />

              <div className="chart-grid">
                {/* Line Chart */}
                <div>
                  <div className="chart-caption">Actual PPI Index vs. Baseline · color = status</div>
                  <ResponsiveContainer width="100%" height={230}>
                    <LineChart data={rows} margin={{ top: 8, right: 16, left: 0, bottom: 0 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke="#e8edf5" />
                      <XAxis dataKey="label" tick={{ fontSize: 10, fontFamily: 'Barlow Semi Condensed', fill: '#4a5a74' }} />
                      <YAxis tick={{ fontSize: 10, fontFamily: 'Barlow Semi Condensed', fill: '#4a5a74' }} width={48} />
                      <Tooltip content={<TrendTooltip />} />
                      <Legend wrapperStyle={{ fontSize: '0.72rem', fontFamily: 'Barlow Semi Condensed' }} />

                      {/* Threshold band — upper */}
                      <ReferenceLine y={baseline * (1 + threshold / 100)} stroke="#d97706" strokeDasharray="4 3" strokeWidth={1.5} label={{ value: `+${threshold}%`, position: 'right', fontSize: 9, fill: '#d97706' }} />
                      {/* Threshold band — lower */}
                      <ReferenceLine y={baseline * (1 - threshold / 100)} stroke="#d97706" strokeDasharray="4 3" strokeWidth={1.5} />
                      {/* Escalate upper */}
                      <ReferenceLine y={baseline * (1 + threshold * 2 / 100)} stroke="#dc2626" strokeDasharray="3 3" strokeWidth={1} label={{ value: `+${threshold * 2}%`, position: 'right', fontSize: 9, fill: '#dc2626' }} />
                      {/* Escalate lower */}
                      <ReferenceLine y={baseline * (1 - threshold * 2 / 100)} stroke="#dc2626" strokeDasharray="3 3" strokeWidth={1} />
                      {/* Baseline */}
                      <ReferenceLine y={baseline} stroke={NAVY} strokeDasharray="6 3" strokeWidth={2} label={{ value: 'Baseline', position: 'right', fontSize: 9, fill: NAVY }} />

                      <Line
                        type="monotone"
                        dataKey="value"
                        name="Actual Price"
                        dot={(props) => {
                          const { cx, cy, payload } = props
                          const color = STATUS_COLORS[payload.status] || NAVY
                          return (
                            <circle
                              key={`dot-${cx}-${cy}`}
                              cx={cx} cy={cy} r={payload.status === 'Escalate' ? 5 : 3}
                              fill={color} stroke="#fff" strokeWidth={1.5}
                            />
                          )
                        }}
                        stroke={GOLD}
                        strokeWidth={2}
                        activeDot={{ r: 6, fill: GOLD }}
                      />
                      <Line type="monotone" dataKey="baseline" name="Baseline" stroke={NAVY} strokeDasharray="5 3" strokeWidth={1.5} dot={false} />
                    </LineChart>
                  </ResponsiveContainer>
                </div>

                {/* Bar Chart */}
                <div>
                  <div className="chart-caption">Monthly Variance % · color = status</div>
                  <ResponsiveContainer width="100%" height={230}>
                    <BarChart data={rows} margin={{ top: 8, right: 16, left: 0, bottom: 0 }}>
                      <CartesianGrid strokeDasharray="3 3" stroke="#e8edf5" />
                      <XAxis dataKey="label" tick={{ fontSize: 10, fontFamily: 'Barlow Semi Condensed', fill: '#4a5a74' }} />
                      <YAxis tick={{ fontSize: 10, fontFamily: 'Barlow Semi Condensed', fill: '#4a5a74' }} width={42} tickFormatter={v => `${v}%`} />
                      <Tooltip content={<BarTooltip />} />
                      <ReferenceLine y={0} stroke={NAVY} strokeWidth={1.5} />
                      <ReferenceLine y={threshold}    stroke="#d97706" strokeDasharray="4 3" strokeWidth={1} />
                      <ReferenceLine y={-threshold}   stroke="#d97706" strokeDasharray="4 3" strokeWidth={1} />
                      <ReferenceLine y={threshold*2}  stroke="#dc2626" strokeDasharray="3 3" strokeWidth={1} />
                      <ReferenceLine y={-threshold*2} stroke="#dc2626" strokeDasharray="3 3" strokeWidth={1} />
                      <Bar dataKey="pctVar" name="Variance %" radius={[2,2,0,0]}>
                        {rows.map((entry, i) => (
                          <Cell key={i} fill={STATUS_COLORS[entry.status] || NAVY} />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              </div>
            </div>

            {/* ── SECTION B: VARIANCE TABLE ── */}
            <div className="card">
              <SectionHeader letter="B" title="Variance Summary Table" />
              <div className="variance-table-wrap">
                <table>
                  <thead>
                    <tr>
                      <th>Month</th>
                      <th>Actual Index</th>
                      <th>Baseline</th>
                      <th>$ Variance</th>
                      <th>% Variance</th>
                      <th>Cumulative Var.</th>
                      <th>Status</th>
                    </tr>
                  </thead>
                  <tbody>
                    {rows.map((r, i) => (
                      <tr key={i}>
                        <td>{r.label}</td>
                        <td>{r.value.toFixed(1)}</td>
                        <td>{r.baseline.toFixed(1)}</td>
                        <td><VarCell value={r.dollarVar} /></td>
                        <td><VarCell value={r.pctVar} suffix="%" /></td>
                        <td><VarCell value={r.cumulative} /></td>
                        <td><StatusPill status={r.status} /></td>
                      </tr>
                    ))}
                    {/* Totals row */}
                    <tr className="table-footer-row">
                      <td>PERIOD TOTAL</td>
                      <td>—</td>
                      <td>—</td>
                      <td><VarCell value={rows.reduce((s, r) => s + r.dollarVar, 0)} /></td>
                      <td><VarCell value={rows.reduce((s, r) => s + r.pctVar, 0) / rows.length} suffix="% avg" /></td>
                      <td><VarCell value={rows[rows.length - 1]?.cumulative || 0} /></td>
                      <td>—</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>

            {/* ── SECTION C: KPI CARDS ── */}
            <div>
              <SectionHeader letter="C" title="Inflation Exposure KPIs" />
              <div className="kpi-grid">

                <div className="kpi-card">
                  <div className="kpi-label">Current Month Variance</div>
                  <div className="kpi-value" style={{ color: kpis.currentPct > 0 ? '#dc2626' : kpis.currentPct < 0 ? '#16a34a' : NAVY }}>
                    {kpis.currentPct >= 0 ? '+' : ''}{kpis.currentPct.toFixed(2)}%
                  </div>
                  <div className={`kpi-delta ${kpis.currentPct - kpis.priorPct > 0 ? 'delta-up' : kpis.currentPct - kpis.priorPct < 0 ? 'delta-down' : 'delta-neutral'}`}>
                    {(kpis.currentPct - kpis.priorPct) >= 0 ? '▲' : '▼'} {Math.abs(kpis.currentPct - kpis.priorPct).toFixed(2)}% vs prior month
                  </div>
                </div>

                <div className="kpi-card">
                  <div className="kpi-label">Peak Variance (Period)</div>
                  <div className="kpi-value" style={{ color: Math.abs(kpis.peakPct) > threshold * 2 ? '#dc2626' : Math.abs(kpis.peakPct) > threshold ? '#d97706' : '#16a34a' }}>
                    {kpis.peakPct >= 0 ? '+' : ''}{kpis.peakPct.toFixed(2)}%
                  </div>
                  <div className="kpi-delta delta-neutral">
                    Max absolute deviation from baseline
                  </div>
                </div>

                <div className="kpi-card">
                  <div className="kpi-label">Cumulative Exposure</div>
                  <div className="kpi-value" style={{ color: kpis.cumulativeVar > 0 ? '#dc2626' : kpis.cumulativeVar < 0 ? '#16a34a' : NAVY, fontSize: '1.5rem' }}>
                    {kpis.cumulativeVar >= 0 ? '+' : ''}{kpis.cumulativeVar.toFixed(1)}
                  </div>
                  <div className="kpi-delta delta-neutral">Index units · multiply by volume for USD</div>
                </div>

                <div className="kpi-card">
                  <div className="kpi-label">Months in Escalate</div>
                  <div className="kpi-value" style={{ color: kpis.escalateCount > 0 ? '#dc2626' : '#16a34a' }}>
                    {kpis.escalateCount}<span style={{ fontSize: '1rem', color: '#8a9ab8' }}>/{kpis.totalMonths}</span>
                  </div>
                  <div className="kpi-delta delta-neutral">
                    {kpis.watchCount} in Watch · {kpis.totalMonths - kpis.escalateCount - kpis.watchCount} On Track
                  </div>
                </div>

              </div>
            </div>

            {/* ── SECTION D: LEADERSHIP SUMMARY ── */}
            <div className="card">
              <SectionHeader letter="D" title="Weekly High/Low Lights — Procurement Leadership Update" />
              <div className="summary-box" ref={summaryRef}>{summary}</div>
              <div className="summary-actions">
                <button className="btn btn-gold" onClick={handleCopy}>
                  {copied ? '✓ Copied!' : '📋 Copy to Clipboard'}
                </button>
                <button className="btn btn-navy" onClick={handleExport}>
                  📥 Export to Excel
                </button>
              </div>
            </div>

          </>
        )}

      </main>

      {/* ── FOOTER ── */}
      <footer className="app-footer">
        <span className="footer-note">
          Built for <span className="footer-gold">AP1000 Project Sourcing</span> · Westinghouse Electric · Internal use only
        </span>
        <span className="footer-note">
          Data: <span className="footer-gold">U.S. Bureau of Labor Statistics PPI</span> · Flanagan Sourcing Intelligence Portfolio
        </span>
      </footer>

    </div>
  )
}