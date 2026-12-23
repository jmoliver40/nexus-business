import { useEffect, useMemo, useState } from "react";
import { Save } from "lucide-react";

export interface ExecutiveCurrentMetrics {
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

export interface MonthlyKpiSnapshot extends ExecutiveCurrentMetrics {
  period: string;
  label: string;
  source: "demo" | "snapshot" | "external";
  isSimulated: boolean;
}

type PeriodWindow = 3 | 6 | 12;

interface ExecutiveHistorySectionProps {
  currentMetrics: ExecutiveCurrentMetrics;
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
  const coverage = [42, 41, 39, 38, 40, 37, 31, 29, 28, 27, 26, 25];
  const supplyLt = [15.4, 15.1, 14.8, 14.6, 14.2, 14.0, 16.0, 15.0, 14.0, 13.0, 12.0, 11.6];
  const adherence = [88.4, 89.1, 90.2, 91.0, 90.5, 91.8, 85.0, 87.0, 89.0, 91.0, 93.0, 94.8];
  const otif = [71.0, 70.4, 69.8, 70.2, 68.5, 67.9, 78.0, 74.0, 71.0, 68.0, 65.0, 62.5];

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
    return parsed.map((row, idx) => {
      const fallback = buildSimulatedHistory()[idx % 12];
      return {
        ...fallback,
        ...row,
        period: String(row?.period ?? fallback.period),
        label: String(row?.label ?? fallback.label),
        isSimulated: Boolean(row?.isSimulated),
        stockAvgCoverageDays: safeNum(row?.stockAvgCoverageDays, fallback.stockAvgCoverageDays),
        supplyAvgLeadTimeDays: safeNum(row?.supplyAvgLeadTimeDays, fallback.supplyAvgLeadTimeDays),
        pcpAdherencePct: safeNum(row?.pcpAdherencePct, fallback.pcpAdherencePct),
        distOtifPct: safeNum(row?.distOtifPct, fallback.distOtifPct),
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

  const normalizedMetrics: ExecutiveCurrentMetrics = {
    stockValue: safeNum(currentMetrics?.stockValue),
    stockCriticalCount: safeNum(currentMetrics?.stockCriticalCount),
    stockAvgCoverageDays: safeNum(currentMetrics?.stockAvgCoverageDays),
    supplyOpenValue: safeNum(currentMetrics?.supplyOpenValue),
    supplyDelayedCount: safeNum(currentMetrics?.supplyDelayedCount),
    supplyAvgLeadTimeDays: safeNum(currentMetrics?.supplyAvgLeadTimeDays),
    pcpAdherencePct: safeNum(currentMetrics?.pcpAdherencePct),
    pcpAvgOccupancyPct: safeNum(currentMetrics?.pcpAvgOccupancyPct),
    pcpDelayedOrdersCount: safeNum(currentMetrics?.pcpDelayedOrdersCount),
    distOtifPct: safeNum(currentMetrics?.distOtifPct),
    distDelayedShipmentsCount: safeNum(currentMetrics?.distDelayedShipmentsCount),
    distAvgLeadTimeDays: safeNum(currentMetrics?.distAvgLeadTimeDays),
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
