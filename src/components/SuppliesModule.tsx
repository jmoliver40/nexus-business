import React, { useMemo, useState } from "react";
import { buildPTBRCSV, downloadCSVFile } from "../lib/export-utils";

export interface SupplyItem {
  id: string;
  name: string;
  category: string;
  currentStock: number;
  reorderPoint: number;
  leadTimeDays: number;
  unitCost: number;
}

interface SuppliesModuleProps {
  items?: SupplyItem[];
}

const DEFAULT_SUPPLIES: SupplyItem[] = [
  {
    id: "SUP-01",
    name: "Filme Stretch 500mm",
    category: "Expedição",
    currentStock: 85,
    reorderPoint: 100,
    leadTimeDays: 7,
    unitCost: 54.0,
  },
  {
    id: "SUP-02",
    name: "Etiqueta Térmica 100x150mm",
    category: "Identificação",
    currentStock: 340,
    reorderPoint: 200,
    leadTimeDays: 5,
    unitCost: 28.5,
  },
  {
    id: "SUP-03",
    name: "Fita Adesiva Industrial 48mm",
    category: "Embalagem",
    currentStock: 60,
    reorderPoint: 120,
    leadTimeDays: 10,
    unitCost: 9.8,
  },
  {
    id: "SUP-04",
    name: "Palete PBR Retornável",
    category: "Movimentação",
    currentStock: 210,
    reorderPoint: 150,
    leadTimeDays: 12,
    unitCost: 75.0,
  },
];

export default function SuppliesModule({ items = DEFAULT_SUPPLIES }: SuppliesModuleProps) {
  const [onlyReplenish, setOnlyReplenish] = useState(false);

  const enriched = useMemo(() => {
    return items.map((item) => {
      const needsOrder = item.currentStock <= item.reorderPoint;
      const suggestedQty = needsOrder ? Math.max(0, item.reorderPoint * 2 - item.currentStock) : 0;
      const orderValue = suggestedQty * item.unitCost;
      return {
        ...item,
        needsOrder,
        suggestedQty,
        orderValue,
      };
    });
  }, [items]);

  const visibleItems = useMemo(() => {
    return onlyReplenish ? enriched.filter((i) => i.needsOrder) : enriched;
  }, [enriched, onlyReplenish]);

  const totalOrderValue = useMemo(() => {
    return enriched.reduce((acc, i) => acc + i.orderValue, 0);
  }, [enriched]);

  function handleExportSuppliesCSV() {
    const headers = [
      "Código",
      "Insumo",
      "Categoria",
      "Saldo Atual",
      "Ponto de Pedido",
      "Lead Time (Dias)",
      "Qtd Sugerida Compra",
      "Custo Unitário (R$)",
      "Valor Sugerido (R$)",
      "Status",
    ];
    const rows = visibleItems.map((i) => [
      i.id,
      i.name,
      i.category,
      i.currentStock,
      i.reorderPoint,
      i.leadTimeDays,
      i.suggestedQty,
      i.unitCost.toFixed(2),
      i.orderValue.toFixed(2),
      i.needsOrder ? "Repor Agora" : "OK",
    ]);
    downloadCSVFile("nexus-suprimentos-reposicao.csv", buildPTBRCSV(headers, rows));
  }

  return (
    <section className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3 bg-[#111C3A] border border-slate-800 rounded-xl p-4">
        <div>
          <h2 className="text-lg font-semibold text-white">Suprimentos & Ponto de Pedido</h2>
          <p className="text-xs text-slate-400">
            Valor sugerido de reposição:{" "}
            <span className="text-emerald-400 font-semibold">
              {totalOrderValue.toLocaleString("pt-BR", { style: "currency", currency: "BRL" })}
            </span>
          </p>
        </div>
        <div className="flex items-center gap-3">
          <button
            type="button"
            onClick={() => setOnlyReplenish((prev) => !prev)}
            className={`px-3 py-2 rounded-lg text-sm font-medium border transition ${
              onlyReplenish
                ? "bg-amber-500/20 border-amber-400 text-amber-300"
                : "bg-[#1E293B] border-slate-700 text-slate-200"
            }`}
          >
            {onlyReplenish ? "Mostrando: Repor Agora" : "Filtrar: Repor Agora"}
          </button>
          <button
            type="button"
            onClick={handleExportSuppliesCSV}
            className="px-4 py-2 rounded-lg bg-sky-600 hover:bg-sky-500 text-white text-sm font-medium transition"
          >
            Exportar CSV (.csv)
          </button>
        </div>
      </div>

      <div className="bg-[#111C3A] border border-slate-800 rounded-xl overflow-x-auto">
        <table className="w-full text-left text-sm">
          <thead className="bg-[#1E293B] text-slate-300 text-xs uppercase">
            <tr>
              <th className="px-4 py-3">Código</th>
              <th className="px-4 py-3">Insumo</th>
              <th className="px-4 py-3">Saldo</th>
              <th className="px-4 py-3">Ponto Pedido</th>
              <th className="px-4 py-3">Lead Time</th>
              <th className="px-4 py-3">Qtd Sugerida</th>
              <th className="px-4 py-3">Valor Compra</th>
              <th className="px-4 py-3">Status</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-800">
            {visibleItems.map((item) => (
              <tr key={item.id} className="hover:bg-slate-800/40">
                <td className="px-4 py-3 font-mono text-xs text-sky-300">{item.id}</td>
                <td className="px-4 py-3 text-slate-100">{item.name}</td>
                <td className="px-4 py-3">{item.currentStock.toLocaleString("pt-BR")}</td>
                <td className="px-4 py-3">{item.reorderPoint.toLocaleString("pt-BR")}</td>
                <td className="px-4 py-3">{item.leadTimeDays}d</td>
                <td className="px-4 py-3 font-semibold text-amber-300">
                  {item.suggestedQty.toLocaleString("pt-BR")}
                </td>
                <td className="px-4 py-3">
                  {item.orderValue.toLocaleString("pt-BR", { style: "currency", currency: "BRL" })}
                </td>
                <td className="px-4 py-3">
                  {item.needsOrder ? (
                    <span className="px-2.5 py-1 rounded-full text-xs font-medium bg-rose-500/20 text-rose-300">
                      Repor Agora
                    </span>
                  ) : (
                    <span className="px-2.5 py-1 rounded-full text-xs font-medium bg-emerald-500/20 text-emerald-300">
                      OK
                    </span>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}
