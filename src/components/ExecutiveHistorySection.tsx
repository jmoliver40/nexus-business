import { useEffect, useMemo, useState } from "react";
import {
  TrendingDown,
  TrendingUp,
  Minus,
  Save,
  Package,
  ShoppingCart,
  Factory,
  Truck,
} from "lucide-react";

export interface ExecutiveCurrentMetrics {
  // Estoque
  stockValue: number;
  stockCriticalCount: number;
  stockAvgCoverageDays: number;
  // Suprimentos
  supplyOpenValue: number;
  supplyDelayedCount: number;
  supplyAvgLeadTimeDays: number;
  // PCP
  pcpAdherencePct: number;
  pcpAvgOccupancyPct: number;
  pcpDelayedOrdersCount: number;
  // Distribuição
  distOtifPct: number;
  distDelayedShipmentsCount: number;
  distAvgLeadTimeDays: number;
}

export interface MonthlyKpiSnapshot extends ExecutiveCurrentMetrics {
  period: string; // YYYY-MM
  label: string;  // ex.: "Dez/26"
  source: "demo" | "snapshot" | "external";
  isSimulated: boolean;
}

type PeriodWindow = 3 | 6 | 12;

type Polarity = "higher_is_better" | "lower_is_better" | "neutral";

interface MetricConfig {
  key: keyof ExecutiveCurrentMetrics;
  title: string;
  unit: string;
  chartType: "bar" | "line";
  polarity: Polarity;
  format: (v: number) => string;
  formatShort: (v: number) => string;
}

interface ExecutiveHistorySectionProps {
  currentMetrics: ExecutiveCurrentMetrics;
}

const HISTORY_STORAGE_KEY = "nexus_business_kpi_history_v1";

const MONTH_ABBR = [
  "Jan",
  "Fev",
  "Mar",
  "Abr",
  "Mai",
  "Jun",
  "Jul",
  "Ago",
  "Set",
  "Out",
  "Nov",
  "Dez",
];

function getMonthKey(date: Date): string {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  return `${y}-${m}`;
}

function getMonthLabel(date: Date): string {
  const abbr = MONTH_ABBR[date.getMonth()];
  const yy = String(date.getFullYear()).slice(-2);
  return `${abbr}/${yy}`;
}

function buildSimulatedHistory(): MonthlyKpiSnapshot[] {
  const now = new Date();
  const series: MonthlyKpiSnapshot[] = [];

  // 12 meses de dados estritamente fictícios para demonstração (sem repetir valores atuais)
  const stockValues = [1390000, 1425000, 1480000, 1510000, 1465000, 1540000, 1585000, 1612000, 1570000, 1535000, 1554000, 1516540];
  const stockCritical = [9, 8, 7, 6, 7, 5, 6, 5, 5, 4, 5, 4];
  const stockCoverage = [42, 41, 39, 38, 40, 37, 36, 35, 36, 34, 35, 35];

  const supplyValues = [78400, 81200, 85900, 83500, 88200, 91400, 87600, 86200, 90100, 88900, 89200, 92850];
  const supplyDelayed = [7, 6, 6, 5, 6, 5, 4, 5, 4, 3, 4, 4];
  const supplyLT = [15.4, 15.1, 14.8, 14.6, 14.2, 14.0, 13.5, 13.8, 13.2, 12.9, 12.4, 11.8];

  const pcpAdherence = [88.4, 89.1, 90.2, 91.0, 90.5, 91.8, 92.4, 92.9, 93.1, 93.6, 93.7, 94.8];
  const pcpOccupancy = [92, 93, 94, 95, 94, 96, 95, 97, 96, 97, 95, 99];
  const pcpDelayed = [5, 5, 4, 4, 3, 4, 3, 3, 2, 3, 2, 2];

  const distOtif = [71.0, 70.4, 69.8, 70.2, 68.5, 67.9, 66.8, 66.2, 65.5, 65.0, 64.9, 62.5];
  const distDelayed = [1, 1, 1, 2, 1, 2, 2, 1, 2, 1, 1, 2];
  const distLT = [2.8, 2.9, 2.8, 3.0, 2.9, 3.1, 3.0, 3.1, 3.2, 3.1, 3.2, 3.4];

  for (let i = 11; i >= 0; i--) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    const idx = 11 - i;
    series.push({
      period: getMonthKey(d),
      label: getMonthLabel(d),
      source: "demo",
      isSimulated: true,
      stockValue: stockValues[idx],
      stockCriticalCount: stockCritical[idx],
      stockAvgCoverageDays: stockCoverage[idx],
      supplyOpenValue: supplyValues[idx],
      supplyDelayedCount: supplyDelayed[idx],
      supplyAvgLeadTimeDays: supplyLT[idx],
      pcpAdherencePct: pcpAdherence[idx],
      pcpAvgOccupancyPct: pcpOccupancy[idx],
      pcpDelayedOrdersCount: pcpDelayed[idx],
      distOtifPct: distOtif[idx],
      distDelayedShipmentsCount: distDelayed[idx],
      distAvgLeadTimeDays: distLT[idx],
    });
  }

  return series;
}

function readStoredHistory(): MonthlyKpiSnapshot[] {
  try {
    const raw = localStorage.getItem(HISTORY_STORAGE_KEY);
    if (!raw) return buildSimulatedHistory();
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed) || parsed.length === 0) return buildSimulatedHistory();
    return parsed as MonthlyKpiSnapshot[];
  } catch {
    return buildSimulatedHistory();
  }
}

function saveStoredHistory(items: MonthlyKpiSnapshot[]) {
  try {
    localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(items));
  } catch {
    // falha silenciosa caso storage esteja indisponível
  }
}

const fmtCurrency = (v: number) =>
  v.toLocaleString("pt-BR", { style: "currency", currency: "BRL", maximumFractionDigits: 0 });

const fmtCurrencyShort = (v: number) => {
  if (v >= 1_000_000) return `R$ ${(v / 1_000_000).toFixed(2).replace(".", ",")}M`;
  if (v >= 1_000) return `R$ ${(v / 1_000).toFixed(1).replace(".", ",")}k`;
  return `R$ ${Math.round(v)}`;
};

const fmtInt = (v: number) => `${Math.round(v)}`;
const fmtDays = (v: number) => `${v.toFixed(1).replace(".", ",")}d`;
const fmtPct = (v: number) => `${v.toFixed(1).replace(".", ",")}%`;

const GROUPS: Array<{
  id: string;
  title: string;
  icon: typeof Package;
  accent: string;
  metrics: MetricConfig[];
}> = [
  {
    id: "estoque",
    title: "Estoque",
    icon: Package,
    accent: "text-emerald-400",
    metrics: [
      {
        key: "stockValue",
        title: "Valor Total do Estoque",
        unit: "R$",
        chartType: "bar",
        polarity: "neutral",
        format: fmtCurrency,
        formatShort: fmtCurrencyShort,
      },
      {
        key: "stockCriticalCount",
        title: "SKUs Críticos",
        unit: "SKUs",
        chartType: "bar",
        polarity: "lower_is_better",
        format: fmtInt,
        formatShort: fmtInt,
      },
      {
        key: "stockAvgCoverageDays",
        title: "Cobertura Média",
        unit: "dias",
        chartType: "line",
        polarity: "neutral",
        format: fmtDays,
        formatShort: fmtDays,
      },
    ],
  },
  {
    id: "suprimentos",
    title: "Suprimentos",
    icon: ShoppingCart,
    accent: "text-amber-400",
    metrics: [
      {
        key: "supplyOpenValue",
        title: "Pedidos em Aberto",
        unit: "R$",
        chartType: "bar",
        polarity: "neutral",
        format: fmtCurrency,
        formatShort: fmtCurrencyShort,
      },
      {
        key: "supplyDelayedCount",
        title: "Pedidos Atrasados",
        unit: "POs",
        chartType: "bar",
        polarity: "lower_is_better",
        format: fmtInt,
        formatShort: fmtInt,
      },
      {
        key: "supplyAvgLeadTimeDays",
        title: "Lead Time Médio",
        unit: "dias",
        chartType: "line",
        polarity: "lower_is_better",
        format: fmtDays,
        formatShort: fmtDays,
      },
    ],
  },
  {
    id: "pcp",
    title: "PCP",
    icon: Factory,
    accent: "text-sky-400",
    metrics: [
      {
        key: "pcpAdherencePct",
        title: "Aderência ao Plano",
        unit: "%",
        chartType: "line",
        polarity: "higher_is_better",
        format: fmtPct,
        formatShort: fmtPct,
      },
      {
        key: "pcpAvgOccupancyPct",
        title: "Ocupação Média",
        unit: "%",
        chartType: "line",
        polarity: "neutral",
        format: fmtPct,
        formatShort: fmtPct,
      },
      {
        key: "pcpDelayedOrdersCount",
        title: "OPs Atrasadas",
        unit: "OPs",
        chartType: "bar",
        polarity: "lower_is_better",
        format: fmtInt,
        formatShort: fmtInt,
      },
    ],
  },
  {
    id: "distribuicao",
    title: "Distribuição",
    icon: Truck,
    accent: "text-rose-400",
    metrics: [
      {
        key: "distOtifPct",
        title: "OTIF",
        unit: "%",
        chartType: "line",
        polarity: "higher_is_better",
        format: fmtPct,
        formatShort: fmtPct,
      },
      {
        key: "distDelayedShipmentsCount",
        title: "Embarques Atrasados",
        unit: "emb.",
        chartType: "bar",
        polarity: "lower_is_better",
        format: fmtInt,
        formatShort: fmtInt,
      },
      {
        key: "distAvgLeadTimeDays",
        title: "Lead Time Distribuição",
        unit: "dias",
        chartType: "line",
        polarity: "lower_is_better",
        format: fmtDays,
        formatShort: fmtDays,
      },
    ],
  },
];

function MiniChart({
  data,
  config,
}: {
  data: MonthlyKpiSnapshot[];
  config: MetricConfig;
}) {
  const values = data.map((d) => Number(d[config.key]) || 0);
  const current = values[values.length - 1] ?? 0;
  const previous = values.length >= 2 ? values[values.length - 2] : current;
  const diff = current - previous;
  const pctDelta = previous !== 0 ? (diff / Math.abs(previous)) * 100 : 0;

  const minVal = Math.min(...values);
  const maxVal = Math.max(...values);

  const isImproved =
    config.polarity === "higher_is_better"
      ? diff > 0
      : config.polarity === "lower_is_better"
      ? diff < 0
      : null;

  const isWorsened =
    config.polarity === "higher_is_better"
      ? diff < 0
      : config.polarity === "lower_is_better"
      ? diff > 0
      : null;

  const bestIdx =
    config.polarity === "higher_is_better"
      ? values.indexOf(maxVal)
      : config.polarity === "lower_is_better"
      ? values.indexOf(minVal)
      : -1;

  const worstIdx =
    config.polarity === "higher_is_better"
      ? values.indexOf(minVal)
      : config.polarity === "lower_is_better"
      ? values.indexOf(maxVal)
      : -1;

  const deltaColor = isImproved
    ? "text-emerald-400"
    : isWorsened
    ? "text-rose-400"
    : "text-slate-400";

  const strokeColor = isWorsened ? "#fb7185" : "#34d399";

  // Dimensões do SVG responsivo
  const W = 220;
  const H = 56;
  const padX = 8;
  const padY = 8;
  const range = Math.max(maxVal - minVal, 1e-6);

  const linePoints = values.map((val, idx) => {
    const x =
      values.length === 1
        ? W / 2
        : padX + (idx / (values.length - 1)) * (W - padX * 2);
    const y = H - padY - ((val - minVal) / range) * (H - padY * 2);
    return { x, y, val, label: data[idx].label };
  });

  const polyline = linePoints.map((p) => `${p.x},${p.y}`).join(" ");

  return (
    <div className="rounded-lg border border-slate-800/80 bg-slate-950/60 p-3">
      <div className="flex items-start justify-between gap-2">
        <div className="min-w-0">
          <p className="truncate text-[11px] font-medium text-slate-300">
            {config.title}
          </p>
          <p className="mt-0.5 text-sm font-semibold text-white">
            {config.formatShort(current)}
            <span className="ml-1 text-[10px] font-normal text-slate-500">
              {config.unit}
            </span>
          </p>
        </div>

        <div className={`flex shrink-0 items-center gap-0.5 text-[11px] font-medium ${deltaColor}`}>
          {diff > 0 ? (
            <TrendingUp className="h-3 w-3" />
          ) : diff < 0 ? (
            <TrendingDown className="h-3 w-3" />
          ) : (
            <Minus className="h-3 w-3" />
          )}
          <span>
            {diff > 0 ? "+" : ""}
            {pctDelta.toFixed(1).replace(".", ",")}%
          </span>
        </div>
      </div>

      <div className="mt-2">
        <svg
          viewBox={`0 0 ${W} ${H}`}
          className="h-14 w-full overflow-visible"
          role="img"
          aria-label={`Evolução mensal de ${config.title}`}
        >
          {config.chartType === "bar" ? (
            values.map((val, idx) => {
              const slot = (W - padX * 2) / Math.max(values.length, 1);
              const barW = Math.max(slot * 0.58, 4);
              const x = padX + idx * slot + (slot - barW) / 2;
              const norm = maxVal > 0 ? val / maxVal : 0;
              const barH = Math.max(norm * (H - padY * 2), 3);
              const y = H - padY - barH;
              const isLast = idx === values.length - 1;
              const fill =
                idx === worstIdx && isWorsened
                  ? "#fb7185"
                  : isLast
                  ? strokeColor
                  : "#1e3a5f";
              return (
                <rect
                  key={data[idx].period}
                  x={x}
                  y={y}
                  width={barW}
                  height={barH}
                  rx={2}
                  fill={fill}
                >
                  <title>
                    {data[idx].label}: {config.format(val)}
                  </title>
                </rect>
              );
            })
          ) : (
            <>
              <polyline
                fill="none"
                stroke={strokeColor}
                strokeWidth="2"
                strokeLinecap="round"
                strokeLinejoin="round"
                points={polyline}
              />
              {linePoints.map((p, idx) => {
                const isMarker =
                  idx === bestIdx || idx === worstIdx || idx === linePoints.length - 1;
                if (!isMarker) return null;
                const dotColor =
                  idx === bestIdx
                    ? "#34d399"
                    : idx === worstIdx
                    ? "#fb7185"
                    : "#f8fafc";
                return (
                  <circle key={data[idx].period} cx={p.x} cy={p.y} r={3} fill={dotColor}>
                    <title>
                      {p.label}: {config.format(p.val)}
                    </title>
                  </circle>
                );
              })}
            </>
          )}
        </svg>

        <div className="mt-1 flex items-center justify-between text-[10px] text-slate-500">
          <span>{data[0]?.label}</span>
          {bestIdx !== -1 && worstIdx !== -1 && (
            <span className="truncate px-1 text-slate-400">
              Melhor: <span className="text-emerald-400">{data[bestIdx]?.label}</span> · Pior:{" "}
              <span className="text-rose-400">{data[worstIdx]?.label}</span>
            </span>
          )}
          <span>{data[data.length - 1]?.label}</span>
        </div>
      </div>
    </div>
  );
}

export function ExecutiveHistorySection({
  currentMetrics,
}: ExecutiveHistorySectionProps) {
  const [periodWindow, setPeriodWindow] = useState<PeriodWindow>(12);
  const [history, setHistory] = useState<MonthlyKpiSnapshot[]>(() => readStoredHistory());
  const [snapshotFeedback, setSnapshotFeedback] = useState<string | null>(null);

  useEffect(() => {
    saveStoredHistory(history);
  }, [history]);

  const visibleHistory = useMemo(() => {
    return history.slice(-periodWindow);
  }, [history, periodWindow]);

  const hasSimulatedData = visibleHistory.some((item) => item.isSimulated);

  const handleSaveCurrentSnapshot = () => {
    const now = new Date();
    const currentKey = getMonthKey(now);
    const currentLabel = getMonthLabel(now);

    const newSnapshot: MonthlyKpiSnapshot = {
      ...currentMetrics,
      period: currentKey,
      label: currentLabel,
      source: "snapshot",
      isSimulated: false,
    };

    setHistory((prev) => {
      const idx = prev.findIndex((item) => item.period === currentKey);
      if (idx >= 0) {
        const updated = [...prev];
        updated[idx] = newSnapshot;
        return updated;
      }
      return [...prev, newSnapshot].slice(-24);
    });

    setSnapshotFeedback(`Snapshot de ${currentLabel} salvo.`);
    window.setTimeout(() => setSnapshotFeedback(null), 3000);
  };

  return (
    <section className="mt-6 rounded-2xl border border-slate-800 bg-slate-900/70 p-4 sm:p-5">
      <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
        <div>
          <div className="flex flex-wrap items-center gap-2">
            <h2 className="text-base font-semibold text-white sm:text-lg">
              Histórico e Evolução dos Indicadores
            </h2>
            {hasSimulatedData && (
              <span className="rounded-full border border-amber-500/40 bg-amber-500/10 px-2.5 py-0.5 text-[11px] font-medium text-amber-300">
                Dados históricos fictícios para demonstração
              </span>
            )}
          </div>
          <p className="mt-0.5 text-xs text-slate-400">
            Acompanhamento mensal de tendências e performance operacional
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex rounded-lg border border-slate-800 bg-slate-950/70 p-0.5">
            {([3, 6, 12] as PeriodWindow[]).map((months) => {
              const active = periodWindow === months;
              return (
                <button
                  key={months}
                  type="button"
                  onClick={() => setPeriodWindow(months)}
                  className={`rounded-md px-2.5 py-1 text-xs font-medium transition-colors ${
                    active
                      ? "bg-emerald-600 text-white"
                      : "text-slate-400 hover:text-slate-200"
                  }`}
                >
                  Últimos {months} meses
                </button>
              );
            })}
          </div>

          <button
            type="button"
            onClick={handleSaveCurrentSnapshot}
            className="inline-flex items-center gap-1.5 rounded-lg border border-slate-700 bg-slate-800 px-3 py-1.5 text-xs font-medium text-slate-200 transition-colors hover:border-emerald-500/50 hover:text-white"
            title="Salva os valores atuais somente no mês corrente, preservando meses anteriores"
          >
            <Save className="h-3.5 w-3.5" />
            Salvar snapshot do mês
          </button>
        </div>
      </div>

      {snapshotFeedback && (
        <p className="mt-2 text-xs font-medium text-emerald-400">
          {snapshotFeedback}
        </p>
      )}

      <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-4">
        {GROUPS.map((group) => {
          const Icon = group.icon;
          return (
            <div
              key={group.id}
              className="rounded-xl border border-slate-800 bg-slate-900 p-3.5"
            >
              <div className="mb-3 flex items-center gap-2">
                <Icon className={`h-4 w-4 ${group.accent}`} />
                <h3 className="text-sm font-semibold text-white">{group.title}</h3>
              </div>

              <div className="space-y-2.5">
                {group.metrics.map((metric) => (
                  <MiniChart
                    key={metric.key}
                    data={visibleHistory}
                    config={metric}
                  />
                ))}
              </div>
            </div>
          );
        })}
      </div>
    </section>
  );
}
