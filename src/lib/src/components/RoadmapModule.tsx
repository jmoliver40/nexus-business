import React, { useMemo, useState } from "react";
import { buildPTBRCSV, downloadCSVFile } from "../lib/export-utils";

export interface RoadmapMilestone {
  id: string;
  phase: string;
  title: string;
  owner: string;
  status: "Concluído" | "Em Andamento" | "Planejado";
  targetDate: string;
}

const DEFAULT_MILESTONES: RoadmapMilestone[] = [
  {
    id: "RM-01",
    phase: "Fase 1 • Fundação",
    title: "Estrutura base do repositório e configurações Vite/Tailwind",
    owner: "Supply & Data",
    status: "Concluído",
    targetDate: "14/12/2026",
  },
  {
    id: "RM-02",
    phase: "Fase 2 • Motor de Dados",
    title: "Cálculos de cobertura (<20d / 20–60d / >60d), ABC e importação CSV/XLSX",
    owner: "Supply & Data",
    status: "Em Andamento",
    targetDate: "15/12/2026",
  },
  {
    id: "RM-03",
    phase: "Fase 3 • Control Tower UI",
    title: "Módulos Nexus Business, Estoque, Suprimentos e exportação PT-BR",
    owner: "Operações",
    status: "Em Andamento",
    targetDate: "16/12/2026",
  },
  {
    id: "RM-04",
    phase: "Fase 4 • Produção",
    title: "Build de produção e publicação contínua na Vercel",
    owner: "Deploy",
    status: "Planejado",
    targetDate: "16/12/2026",
  },
];

export default function RoadmapModule() {
  const [statusFilter, setStatusFilter] = useState<string>("ALL");

  const filteredMilestones = useMemo(() => {
    if (statusFilter === "ALL") return DEFAULT_MILESTONES;
    return DEFAULT_MILESTONES.filter((m) => m.status === statusFilter);
  }, [statusFilter]);

  const completedCount = DEFAULT_MILESTONES.filter((m) => m.status === "Concluído").length;
  const progressPct = Math.round((completedCount / DEFAULT_MILESTONES.length) * 100);

  function handleExportRoadmap() {
    const headers = ["ID", "Fase", "Entrega", "Responsável", "Status", "Previsão"];
    const rows = filteredMilestones.map((m) => [
      m.id,
      m.phase,
      m.title,
      m.owner,
      m.status,
      m.targetDate,
    ]);
    downloadCSVFile("nexus-roadmap.csv", buildPTBRCSV(headers, rows));
  }

  return (
    <section className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3 bg-[#111C3A] border border-slate-800 rounded-xl p-4">
        <div>
          <h2 className="text-lg font-semibold text-white">Roadmap de Implantação</h2>
          <p className="text-xs text-slate-400">
            Progresso geral: <span className="text-sky-400 font-semibold">{progressPct}%</span> ({completedCount} de{" "}
            {DEFAULT_MILESTONES.length} marcos concluídos)
          </p>
        </div>
        <div className="flex items-center gap-3">
          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value)}
            className="bg-[#1E293B] text-slate-100 text-sm rounded-lg px-3 py-2 border border-slate-700"
          >
            <option value="ALL">Todos os Status</option>
            <option value="Concluído">Concluído</option>
            <option value="Em Andamento">Em Andamento</option>
            <option value="Planejado">Planejado</option>
          </select>
          <button
            type="button"
            onClick={handleExportRoadmap}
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
              <th className="px-4 py-3">ID</th>
              <th className="px-4 py-3">Fase</th>
              <th className="px-4 py-3">Entrega</th>
              <th className="px-4 py-3">Responsável</th>
              <th className="px-4 py-3">Status</th>
              <th className="px-4 py-3">Previsão</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-800">
            {filteredMilestones.map((item) => (
              <tr key={item.id} className="hover:bg-slate-800/40">
                <td className="px-4 py-3 font-mono text-xs text-sky-300">{item.id}</td>
                <td className="px-4 py-3 text-slate-300">{item.phase}</td>
                <td className="px-4 py-3 text-white font-medium">{item.title}</td>
                <td className="px-4 py-3 text-slate-300">{item.owner}</td>
                <td className="px-4 py-3">{item.status}</td>
                <td className="px-4 py-3 text-slate-300">{item.targetDate}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}
