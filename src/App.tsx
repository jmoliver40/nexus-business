import React, { useState } from "react";
import StockModule from "./components/StockModule";
import SuppliesModule from "./components/SuppliesModule";
import RoadmapModule from "./components/RoadmapModule";

type ActiveTab = "nexus" | "stock" | "supplies" | "roadmap";

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>("nexus");

  return (
    <div className="min-h-screen bg-[#0B132B] text-[#F8FAFC]">
      <header className="border-b border-slate-800 bg-[#111C3A]">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-4 flex flex-wrap items-center justify-between gap-4">
          <div>
            <p className="text-xs uppercase tracking-wider text-sky-400 font-semibold">
              Control Tower • Portfólio Operacional
            </p>
            <h1 className="text-xl sm:text-2xl font-bold text-white">NEXUS BUSINESS</h1>
          </div>

          <nav className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setActiveTab("nexus")}
              className={`px-3.5 py-2 rounded-lg text-sm font-medium transition ${
                activeTab === "nexus"
                  ? "bg-sky-600 text-white"
                  : "bg-[#1E293B] text-slate-300 hover:text-white"
              }`}
            >
              Nexus Business
            </button>
            <button
              type="button"
              onClick={() => setActiveTab("stock")}
              className={`px-3.5 py-2 rounded-lg text-sm font-medium transition ${
                activeTab === "stock"
                  ? "bg-sky-600 text-white"
                  : "bg-[#1E293B] text-slate-300 hover:text-white"
              }`}
            >
              Estoque
            </button>
            <button
              type="button"
              onClick={() => setActiveTab("supplies")}
              className={`px-3.5 py-2 rounded-lg text-sm font-medium transition ${
                activeTab === "supplies"
                  ? "bg-sky-600 text-white"
                  : "bg-[#1E293B] text-slate-300 hover:text-white"
              }`}
            >
              Suprimentos
            </button>
            <button
              type="button"
              onClick={() => setActiveTab("roadmap")}
              className={`px-3.5 py-2 rounded-lg text-sm font-medium transition ${
                activeTab === "roadmap"
                  ? "bg-sky-600 text-white"
                  : "bg-[#1E293B] text-slate-300 hover:text-white"
              }`}
            >
              Roadmap
            </button>
          </nav>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 py-6 space-y-6">
        {activeTab === "nexus" && (
          <div className="space-y-6">
            <div className="bg-[#111C3A] border border-slate-800 rounded-xl p-5 flex flex-wrap items-center justify-between gap-4">
              <div>
                <h2 className="text-lg font-semibold text-white">Visão Executiva — Nexus Business</h2>
                <p className="text-sm text-slate-400">
                  Monitorização integrada de cobertura de estoque, reposição de suprimentos e implantação.
                </p>
              </div>
              <div className="flex gap-2">
                <button
                  type="button"
                  onClick={() => setActiveTab("stock")}
                  className="px-3.5 py-2 rounded-lg bg-[#1E293B] hover:bg-slate-700 text-sm text-sky-300 font-medium"
                >
                  Abrir Estoque
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab("supplies")}
                  className="px-3.5 py-2 rounded-lg bg-[#1E293B] hover:bg-slate-700 text-sm text-amber-300 font-medium"
                >
                  Abrir Suprimentos
                </button>
              </div>
            </div>
            <StockModule />
          </div>
        )}

        {activeTab === "stock" && <StockModule />}
        {activeTab === "supplies" && <SuppliesModule />}
        {activeTab === "roadmap" && <RoadmapModule />}
      </main>
    </div>
  );
}
