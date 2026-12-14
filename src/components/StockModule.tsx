import React, { useMemo, useState } from "react";
import { buildPTBRCSV, downloadCSVFile } from "../lib/export-utils";

export interface StockRow {
  sku: string;
  description: string;
  category?: string;
  stockQty: number;
  dailyDemand: number;
  unitCost: number;
}

interface StockModuleProps {
  rows?: StockRow[];
  snapshotDate?: string;
}

const DEFAULT_STOCK_ROWS: StockRow[] = [
  { sku: "SKU-1001", description: "Polpa de Tomate 2kg", category: "Mercearia", stockQty: 180, dailyDemand: 15, unitCost: 14.5 },
  { sku: "SKU-1002", description: "Farinha de Trigo Especial 25kg", category: "Insumos", stockQty: 950, dailyDemand: 12, unitCost: 68.0 },
  { sku: "SKU-1003", description: "Óleo de Soja Refinado 900ml", category: "Mercearia", stockQty: 120, dailyDemand: 10, unitCost: 6.8 },
  { sku: "SKU-1004", description: "Embalagem Stand-up Pouch 500g", category: "Embalagens", stockQty: 4200, dailyDemand: 25, unitCost: 1.35 },
  { sku: "SKU-1005", description: "Açúcar Cristal 50kg", category: "Insumos", stockQty: 310, dailyDemand: 20, unitCost: 132.0 },
  { sku: "SKU-1006", description: "Caixa Papelão Ondulado G", category: "Embalagens", stockQty: 60, dailyDemand: 18, unitCost: 4.9 },
];

export default function StockModule({
  rows = DEFAULT_STOCK_ROWS,
  snapshotDate = "31/12/2025",
}: StockModuleProps) {
  const [abcFilter, setAbcFilter] = useState<string>("ALL");
  const [statusFilter, setStatusFilter] = useState<string>("ALL");

  const evaluatedRows = useMemo(() => {
    const withValue = rows.map((item) => {
      const stockQty = Math.max(0, Number(item.stockQty) || 0);
      const dailyDemand = Math.max(0, Number(item.dailyDemand) || 0);
      const unitCost = Math.max(0, Number(item.unitCost) || 0);
      const totalValue = stockQty * unitCost;
      const coverageDays = dailyDemand > 0 ? stockQty / dailyDemand : stockQty > 0 ? 999 : 0;

      let status = "Saudável (20–60d)";
      if (coverageDays < 20) {
        status = "Crítico (<20d)";
      } else if (coverageDays > 60) {
        status = "Excesso (>60d)";
      }

      return {
        ...item,
        stockQty,
        dailyDemand,
        unitCost,
        totalValue,
        coverageDays,
        status,
      };
    });

    const grandTotalValue = withValue.reduce((acc, r) => acc + r.totalValue, 0);
    const sorted = [...withValue].sort((a, b) => b.totalValue - a.totalValue);

    let accumulatedValue = 0;
    const abcMap = new Map<string, string>();
    for (const item of sorted) {
      accumulatedValue += item.totalValue;
      const share = grandTotalValue > 0 ? (accumulatedValue / grandTotalValue) * 100 : 100;
      if (share <= 80) {
        abcMap.set(item.sku, "A");
      } else if (share <= 95) {
        abcMap.set(item.sku, "B");
      } else {
        abcMap.set(item.sku, "C");
      }
    }

    return withValue.map((item) => ({
      ...item,
      abcClass: abcMap.get(item.sku) ?? "C",
    }));
  }, [rows]);

  const filteredRows = useMemo(() => {
    return evaluatedRows.filter((row) => {
      const matchesAbc = abcFilter === "ALL" || row.abcClass === abcFilter;
      const matchesStatus = statusFilter === "ALL" || row.status === statusFilter;
      return matchesAbc && matchesStatus;
    });
  }, [evaluatedRows, abcFilter, statusFilter]);

  const summary = useMemo(() => {
    const totalSkus = evaluatedRows.length;
    const totalValue = evaluatedRows.reduce((acc, r) => acc + r.totalValue, 0);
    const criticalCount = evaluatedRows.filter((r) => r.status === "Crítico (<20d)").length;
    const excessCount = evaluatedRows.filter((r) => r.status === "Excesso (>60d)").length;
    return { totalSkus, totalValue, criticalCount, excessCount };
  }, [evaluatedRows]);

  function handleExportCSV() {
    const headers = [
      "SKU",
      "Descrição",
      "Categoria",
      "Curva ABC",
      "Saldo Estoque",
      "Demanda Diária",
      "Cobertura (Dias)",
      "Status Cobertura",
      "Custo Unitário (R$)",
      "Valor em Estoque (R$)",
      "Data Base",
    ];
    const csvRows = filteredRows.map((r) => [
      r.sku,
      r.description,
      r.category ?? "Geral",
      r.abcClass,
      r.stockQty,
      r.dailyDemand,
      r.coverageDays.toFixed(1),
      r.status,
      r.unitCost.toFixed(2),
      r.totalValue.toFixed(2),
      snapshotDate,
    ]);
    const csv = buildPTBRCSV(headers, csvRows);
    downloadCSVFile("nexus-estoque-cobertura.csv", csv);
  }

  return (
    <section className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3 bg-[#111C3A] border border-slate-800 rounded-xl p-4">
        <div>
          <h2 className="text-lg font-semibold text-white">Gestão de Estoque & Cobertura</h2>
          <p className="text-xs text-slate-400">
            Data base: {snapshotDate} • Crítico &lt; 20d • Saudável 20–60d • Excesso &gt; 60d
          </p>
        </div>
        <button
          type="button"
          onClick={handleExportCSV}
          className="px-4 py-2 rounded-lg bg-sky-600 hover:bg-sky-500 text-white text-sm font-medium transition"
        >
          Exportar CSV (.csv)
        </button>
      </div>

      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-[#1E293B] border border-slate-700/70 rounded-xl p-4">
          <p className="text-xs text-slate-400">SKUs Monitorados</p>
          <p className="text-2xl font-bold text-white mt-1">{summary.totalSkus}</p>
        </div>
        <div className="bg-[#1E293B] border border-slate-700/70 rounded-xl p-4">
          <p className="text-xs text-slate-400">Valor Total em Estoque</p>
          <p className="text-2xl font-bold text-emerald-400 mt-1">
            {summary.totalValue.toLocaleString("pt-BR", { style: "currency", currency: "BRL" })}
          </p>
        </div>
        <div className="bg-[#1E293B] border border-slate-700/70 rounded-xl p-4">
          <p className="text-xs text-slate-400">Risco de Ruptura (&lt; 20d)</p>
          <p className="text-2xl font-bold text-rose-400 mt-1">{summary.criticalCount}</p>
        </div>
        <div className="bg-[#1E293B] border border-slate-700/70 rounded-xl p-4">
          <p className="text-xs text-slate-400">Excesso de Estoque (&gt; 60d)</p>
          <p className="text-2xl font-bold text-amber-400 mt-1">{summary.excessCount}</p>
        </div>
      </div>

      <div className="flex flex-wrap gap-3 bg-[#111C3A] border border-slate-800 rounded-xl p-3">
        <select
          value={abcFilter}
          onChange={(e) => setAbcFilter(e.target.value)}
          className="bg-[#1E293B] text-slate-100 text-sm rounded-lg px-3 py-2 border border-slate-700"
        >
          <option value="ALL">Todas as Curvas (A / B / C)</option>
          <option value="A">Curva A</option>
          <option value="B">Curva B</option>
          <option value="C">Curva C</option>
        </select>

        <select
          value={statusFilter}
          onChange={(e) => setStatusFilter(e.target.value)}
          className="bg-[#1E293B] text-slate-100 text-sm rounded-lg px-3 py-2 border border-slate-700"
        >
          <option value="ALL">Todos os Status de Cobertura</option>
          <option value="Crítico (<20d)">Crítico (&lt; 20d)</option>
          <option value="Saudável (20–60d)">Saudável (20–60d)</option>
          <option value="Excesso (>60d)">Excesso (&gt; 60d)</option>
        </select>
      </div>

      <div className="bg-[#111C3A] border border-slate-800 rounded-xl overflow-x-auto">
        <table className="w-full text-left text-sm">
          <thead className="bg-[#1E293B] text-slate-300 text-xs uppercase">
            <tr>
              <th className="px-4 py-3">SKU</th>
              <th className="px-4 py-3">Descrição</th>
              <th className="px-4 py-3">ABC</th>
              <th className="px-4 py-3">Saldo</th>
              <th className="px-4 py-3">Demanda/Dia</th>
              <th className="px-4 py-3">Cobertura</th>
              <th className="px-4 py-3">Status</th>
              <th className="px-4 py-3">Valor Total</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-800">
            {filteredRows.map((row) => (
              <tr key={row.sku} className="hover:bg-slate-800/40">
                <td className="px-4 py-3 font-mono text-xs text-sky-300">{row.sku}</td>
                <td className="px-4 py-3 text-slate-100">{row.description}</td>
                <td className="px-4 py-3 font-semibold text-white">{row.abcClass}</td>
                <td className="px-4 py-3">{row.stockQty.toLocaleString("pt-BR")}</td>
                <td className="px-4 py-3">{row.dailyDemand.toLocaleString("pt-BR")}</td>
                <td className="px-4 py-3">{row.coverageDays.toFixed(1)}d</td>
                <td className="px-4 py-3">{row.status}</td>
                <td className="px-4 py-3">
                  {row.totalValue.toLocaleString("pt-BR", { style: "currency", currency: "BRL" })}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}
