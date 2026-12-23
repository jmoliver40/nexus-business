import { useEffect, useMemo, useState } from "react";
import { Save } from "lucide-react";

export interface ExecutiveCurrentMetrics {
  stockValue?: number;
  stockCriticalCount?: number;
  stockAvgCoverageDays?: number;
  supplyOpenValue?: number;
  supplyDelayedCount?: number;
  supplyAvgLeadTimeDays?: number;
  pcpAdherencePct?: number;
  pcpAvgOccupancyPct?: number;
  pcpDelayedOrdersCount?: number;
  distOtifPct?: number;
  distDelayedShipmentsCount?: number;
  distAvgLeadTimeDays?: number;
}

export interface MonthlyKpiSnapshot {
  period: string;
  label: string;
  source: "demo" | "snapshot" | "external";
  isSimulated: boolean;
  stockValue: number;
  stockCriticalCount: number;
  stockAvgCoverageDays: number;
  supplyOpenValue: number;
  supplyDelayedCount: number;
  supplyAvgLeadTimeDays: number;
  pcpAdherencePct: number;
  pcpAvgOccupancyPct: number;
  pcpDelayedOrdersCount: number;
  distOtifPct: number;
  distDelayedShipmentsCount: number;
  distAvgLeadTimeDays: number;
}

type PeriodWindow = 3 | 6 | 12;

interface ExecutiveHistorySectionProps {
  currentMetrics?: ExecutiveCurrentMetrics;
}

const HISTORY_STORAGE_KEY = "nexus_business_kpi_history_v1";
const MONTH_ABBR = [
  "Jan", "Fev", "Mar", "Abr", "Mai", "Jun",
  "Jul", "Ago", "Set", "Out", "Nov", "Dez",
];

function safeNum(v: unknown, fallback = 0): number {
  const n = Number(v);
  return Number.isFinite(n) ? n : fallback;
}

function getMonthKey(date: Date): string {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
}

function getMonthLabel(date: Date): string {
  return MONTH_ABBR[date.getMonth()];
}

function buildSimulatedHistory(): MonthlyKpiSnapshot[] {
  const now = new Date();
  const coverage = [42, 41, 39, 38, 40, 37, 36, 35, 36, 34, 35, 35];
  const supplyLt = [15.4, 15.1, 14.8, 14.6, 14.2, 14.0, 13.8, 14.0, 13.5, 13.2, 12.9, 12.3];
  const adherence = [88.4, 89.1, 90.2, 91.0, 90.5, 91.8, 92.8, 93.4, 93.6, 94.1, 94.3, 95.3];
  const otif = [71.0, 70.4, 69.8, 70.2, 68.5, 67.9, 67.2, 66.7, 66.1, 65.6, 65.5, 62.5];

  return Array.from({ length: 12 }, (_, idx) => {
    const offset = 11 - idx;
    const d = new Date(now.getFullYear(), now.getMonth() - offset, 1);
    return {
      period: getMonthKey(d),
      label: getMonthLabel(d),
      source: "demo",
      isSimulated: true,
      stockValue: 1516540,
      stockCriticalCount: 4,
      stockAvgCoverageDays: coverage[idx],
      supplyOpenValue: 92850,
      supplyDelayedCount: 4,
      supplyAvgLeadTimeDays: supplyLt[idx],
      pcpAdherencePct: adherence[idx],
      pcpAvgOccupancyPct: 99,
      pcpDelayedOrdersCount: 2,
      distOtifPct: otif[idx],
      distDelayedShipmentsCount: 2,
      distAvgLeadTimeDays: 3.4,
    };
  });
}

function readStoredHistory(): MonthlyKpiSnapshot[] {
  try {
    const raw = localStorage.getItem(HISTORY_STORAGE_KEY);
    if (!raw) return buildSimulatedHistory();
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed) || parsed.length === 0) return buildSimulatedHistory();
    const fallbackSeries = buildSimulatedHistory();
    return parsed.map((row, idx) => {
      const fb = fallbackSeries[idx % 12];
      return {
        ...fb,
        ...row,
        period: String(row?.period ?? fb.period),
        label: String(row?.label ?? fb.label),
        isSimulated: Boolean(row?.isSimulated),
        stockAvgCoverageDays: safeNum(row?.stockAvgCoverageDays, fb.stockAvgCoverageDays),
        supplyAvgLeadTimeDays: safeNum(row?.supplyAvgLeadTimeDays, fb.supplyAvgLeadTimeDays),
        pcpAdherencePct: safeNum(row?.pcpAdherencePct, fb.pcpAdherencePct),
        distOtifPct: safeNum(row?.distOtifPct, fb.distOtifPct),
      };
    });
  } catch {
    return buildSimulatedHistory();
  }
}

interface SectorChartProps {
  sector: string;
  metricLabel: string;
  currentValue: string;
  valueTone: string;
  unitSuffix: "dias" | "%";
  data: MonthlyKpiSnapshot[];
  selector: (row: MonthlyKpiSnapshot) => number;
}

function SectorLineChart({
  sector,
  metricLabel,
  currentValue,
  valueTone,
  unitSuffix,
  data,
  selector,
}: SectorChartProps) {
  const safeData = data.length > 0 ? data : buildSimulatedHistory().slice(-6);
  const values = safeData.map((d) => safeNum(selector(d), 0));
  const rawMin = Math.min(...values);
  const rawMax = Math.max(...values);
  const pad = unitSuffix === "%" ? 2 : 1;
  const minY = Math.floor(rawMin - pad);
  const maxY = Math.ceil(rawMax + pad);
  const span = Math.max(maxY - minY, 1);

  const W = 320;
  const H = 160;
  const left = 46;
  const right = 14;
  const top = 12;
  const bottom = 26;

  const ticks = [maxY, (maxY + minY) / 2, minY];

  const points = values.map((val, i) => {
    const x =
      values.length === 1
        ? (left + W - right) / 2
        : left + (i / (values.length - 1)) * (W - left - right);
    const y = top + (1 - (val - minY) / span) * (H - top - bottom);
    return { x, y, val, label: safeData[i]?.label ?? "" };
  });

  const polyline = points.map((p) => `${p.x},${p.y}`).join(" ");

  return (
    <div className="rounded-xl border border-slate-800 bg-slate-950/70 p-4">
      <h3 className="text-sm font-semibold text-white">{sector}</h3>
      <p className={`mt-1 text-2xl font-bold tracking-tight ${valueTone}`}>
        {currentValue}
      </p>
      <p className="text-xs text-slate-400">{metricLabel}</p>

      <svg
        viewBox={`0 0 ${W} ${H}`}
        className="mt-3 h-44 w-full"
        role="img"
        aria-label={`Histórico de ${sector} - ${metricLabel}`}
      >
        {ticks.map((t, i) => {
          const y = top + (i / (ticks.length - 1)) * (H - top - bottom);
          const formatted =
            unitSuffix === "%" ? `${Math.round(t)}%` : `${t.toFixed(0)} ${unitSuffix}`;
          return (
            <g key={`tick-${t}-${i}`}>
              <line
                x1={left}
                x2={W - right}
                y1={y}
                y2={y}
                stroke="#1e293b"
                strokeDasharray="2 3"
              />
              <text
                x={left - 6}
                y={y + 3}
                textAnchor="end"
                className="fill-slate-400 text-[10px]"
              >
                {formatted}
              </text>
            </g>
          );
        })}

        <polyline fill="none" stroke="#38bdf8" strokeWidth="2" points={polyline} />

        {points.map((p, i) => (
          <g key={`${safeData[i]?.period ?? i}-${i}`}>
            <circle cx={p.x} cy={p.y} r="3.5" fill="#38bdf8">
              <title>
                {p.label}: {p.val.toLocaleString("pt-BR")} {unitSuffix}
              </title>
            </circle>
            <text
              x={p.x}
              y={H - 6}
              textAnchor="middle"
              className="fill-slate-400 text-[10px]"
            >
              {p.label}
            </text>
          </g>
        ))}
      </svg>
    </div>
  );
}

export function ExecutiveHistorySection({ currentMetrics }: ExecutiveHistorySectionProps) {
  const [periodWindow, setPeriodWindow] = useState<PeriodWindow>(6);
  const [history, setHistory] = useState<MonthlyKpiSnapshot[]>(() => readStoredHistory());
  const [savedMsg, setSavedMsg] = useState<string | null>(null);

  useEffect(() => {
    try {
      localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(history));
    } catch {
      // ignora erro de armazenamento
    }
  }, [history]);

  const visibleHistory = useMemo(() => history.slice(-periodWindow), [history, periodWindow]);
  const isDemo = visibleHistory.some((item) => item.isSimulated);
  const lastRow = visibleHistory[visibleHistory.length - 1];

  const normalizedMetrics = {
    stockValue: safeNum(currentMetrics?.stockValue, lastRow?.stockValue ?? 1516540),
    stockCriticalCount: safeNum(currentMetrics?.stockCriticalCount, lastRow?.stockCriticalCount ?? 4),
    stockAvgCoverageDays:
      currentMetrics?.stockAvgCoverageDays && currentMetrics.stockAvgCoverageDays > 0
        ? safeNum(currentMetrics.stockAvgCoverageDays)
        : safeNum(lastRow?.stockAvgCoverageDays, 35),
    supplyOpenValue: safeNum(currentMetrics?.supplyOpenValue, lastRow?.supplyOpenValue ?? 92850),
    supplyDelayedCount: safeNum(currentMetrics?.supplyDelayedCount, lastRow?.supplyDelayedCount ?? 4),
    supplyAvgLeadTimeDays:
      currentMetrics?.supplyAvgLeadTimeDays && currentMetrics.supplyAvgLeadTimeDays > 0
        ? safeNum(currentMetrics.supplyAvgLeadTimeDays)
        : safeNum(lastRow?.supplyAvgLeadTimeDays, 12.3),
    pcpAdherencePct:
      currentMetrics?.pcpAdherencePct && currentMetrics.pcpAdherencePct > 0
        ? safeNum(currentMetrics.pcpAdherencePct)
        : safeNum(lastRow?.pcpAdherencePct, 95.3),
    pcpAvgOccupancyPct: safeNum(currentMetrics?.pcpAvgOccupancyPct, lastRow?.pcpAvgOccupancyPct ?? 99),
    pcpDelayedOrdersCount: safeNum(currentMetrics?.pcpDelayedOrdersCount, lastRow?.pcpDelayedOrdersCount ?? 2),
    distOtifPct:
      currentMetrics?.distOtifPct && currentMetrics.distOtifPct > 0
        ? safeNum(currentMetrics.distOtifPct)
        : safeNum(lastRow?.distOtifPct, 62.5),
    distDelayedShipmentsCount: safeNum(
      currentMetrics?.distDelayedShipmentsCount,
      lastRow?.distDelayedShipmentsCount ?? 2
    ),
    distAvgLeadTimeDays: safeNum(currentMetrics?.distAvgLeadTimeDays, lastRow?.distAvgLeadTimeDays ?? 3.4),
  };

  const handleSaveSnapshot = () => {
    const now = new Date();
    const period = getMonthKey(now);
    const label = getMonthLabel(now);
    const snap: MonthlyKpiSnapshot = {
      ...normalizedMetrics,
      period,
      label,
      source: "snapshot",
      isSimulated: false,
    };

    setHistory((prev) => {
      const idx = prev.findIndex((item) => item.period === period);
      if (idx >= 0) {
        const next = [...prev];
        next[idx] = snap;
        return next;
      }
      return [...prev, snap].slice(-24);
    });

    setSavedMsg(`Snapshot de ${label} salvo.`);
    window.setTimeout(() => setSavedMsg(null), 2500);
  };

  const fmtPt = (n: number, dec = 1) => safeNum(n).toFixed(dec).replace(".", ",");

  return (
    <section className="rounded-xl border border-slate-800 bg-slate-900/70 p-4 sm:p-5">
      <div className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
        <div className="flex flex-wrap items-center gap-2 text-xs text-slate-400">
          <span>Últimos {periodWindow} meses</span>
          <span>·</span>
          <span>{isDemo ? "Dados demonstrativos" : "Snapshots salvos"}</span>
          {savedMsg && <span className="text-emerald-400">{savedMsg}</span>}
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {([3, 6, 12] as PeriodWindow[]).map((m) => (
            <button
              key={m}
              type="button"
              onClick={() => setPeriodWindow(m)}
              className={`rounded-md px-2.5 py-1 text-xs font-medium ${
                periodWindow === m
                  ? "border border-sky-500/40 bg-sky-500/20 text-sky-300"
                  : "border border-slate-800 bg-slate-950/70 text-slate-400 hover:text-slate-200"
              }`}
            >
              {m}m
            </button>
          ))}

          <button
            type="button"
            onClick={handleSaveSnapshot}
            className="inline-flex items-center gap-1 rounded-md border border-slate-700 bg-slate-800 px-2.5 py-1 text-xs font-medium text-slate-200 hover:border-sky-500/40"
          >
            <Save className="h-3.5 w-3.5" />
            Histórico
          </button>
        </div>
      </div>

      <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2">
        <SectorLineChart
          sector="Estoque"
          metricLabel="Cobertura média"
          currentValue={`${fmtPt(normalizedMetrics.stockAvgCoverageDays, 0)} dias`}
          valueTone="text-emerald-400"
          unitSuffix="dias"
          data={visibleHistory}
          selector={(r) => r.stockAvgCoverageDays}
        />
        <SectorLineChart
          sector="Suprimentos"
          metricLabel="Lead time médio"
          currentValue={`${fmtPt(normalizedMetrics.supplyAvgLeadTimeDays, 1)} dias`}
          valueTone="text-slate-100"
          unitSuffix="dias"
          data={visibleHistory}
          selector={(r) => r.supplyAvgLeadTimeDays}
        />
        <SectorLineChart
          sector="PCP"
          metricLabel="Aderência ao plano"
          currentValue={`${fmtPt(normalizedMetrics.pcpAdherencePct, 1)}%`}
          valueTone="text-emerald-400"
          unitSuffix="%"
          data={visibleHistory}
          selector={(r) => r.pcpAdherencePct}
        />
        <SectorLineChart
          sector="Distribuição"
          metricLabel="OTIF"
          currentValue={`${fmtPt(normalizedMetrics.distOtifPct, 1)}%`}
          valueTone="text-amber-400"
          unitSuffix="%"
          data={visibleHistory}
          selector={(r) => r.distOtifPct}
        />
      </div>
    </section>
  );
}
