import React, { useRef, useState } from "react";
import StockModule, { type StockRow } from "./components/StockModule";
import SuppliesModule, { type SupplyItem } from "./components/SuppliesModule";
import RoadmapModule from "./components/RoadmapModule";
import { importStockFile, importSuppliesFile } from "./lib/import-utils";

type ActiveTab = "nexus" | "stock" | "supplies" | "roadmap";

export default function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>("nexus");
  const [stockRows, setStockRows] = useState<StockRow[] | undefined>(undefined);
  const [supplyItems, setSupplyItems] = useState<SupplyItem[] | undefined>(undefined);
  const [importedFileName, setImportedFileName] = useState<string | null>(null);
  const [importWarnings, setImportWarnings] = useState<string[]>([]);
  const [isImporting, setIsImporting] = useState(false);

  const stockInputRef = useRef<HTMLInputElement | null>(null);
  const suppliesInputRef = useRef<HTMLInputElement | null>(null);

  async function handleStockFileChange(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;

    setIsImporting(true);
    try {
      const result = await importStockFile(file);
      if (result.items.length > 0) {
        setStockRows(result.items);
        setImportedFileName(file.name);
      }
      setImportWarnings(result.warnings);
    } catch {
      setImportWarnings([`Falha ao ler o ficheiro "${file.name}". Verifique se é um .csv ou .xlsx válido.`]);
    } finally {
      setIsImporting(false);
    }
  }

  async function handleSuppliesFileChange(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    event.target.value = "";
    if (!file) return;

    setIsImporting(true);
    try {
      const result = await importSuppliesFile(file);
      if (result.items.length > 0) {
        setSupplyItems(result.items);
        setImportedFileName(file.name);
        setActiveTab("supplies");
      }
      setImportWarnings(result.warnings);
    } catch {
      setImportWarnings([`Falha ao ler o ficheiro "${file.name}". Verifique se é um .csv ou .xlsx válido.`]);
    } finally {
      setIsImporting(false);
    }
  }

  function handleResetSampleData() {
    setStockRows(undefined);
    setSupplyItems(undefined);
    setImportedFileName(null);
    setImportWarnings([]);
  }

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
        <div className="bg-[#111C3A] border border-slate-800 rounded-xl p-4 flex flex-wrap items-center justify-between gap-4">
          <div>
            <p className="text-sm font-semibold text-white">
              Importação de Dados Operacionais (.csv / .xlsx)
            </p>
            <p className="text-xs text-slate-400">
              {importedFileName
                ? `Último ficheiro carregado: ${importedFileName}`
                : "A utilizar dados de demonstração. Carregue uma planilha real para atualizar os indicadores."}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <input
              ref={stockInputRef}
              type="file"
              accept=".csv,.xlsx,.xls"
              onChange={handleStockFileChange}
              className="hidden"
            />
            <input
              ref={suppliesInputRef}
              type="file"
              accept=".csv,.xlsx,.xls"
              onChange={handleSuppliesFileChange}
              className="hidden"
            />

            <button
              type="button"
              disabled={isImporting}
              onClick={() => stockInputRef.current?.click()}
              className="px-3.5 py-2 rounded-lg bg-sky-600 hover:bg-sky-500 disabled:opacity-50 text-white text-sm font-medium transition"
            >
              {isImporting ? "A ler..." : "Importar Estoque (.csv / .xlsx)"}
            </button>

            <button
              type="button"
              disabled={isImporting}
              onClick={() => suppliesInputRef.current?.click()}
              className="px-3.5 py-2 rounded-lg bg-amber-600 hover:bg-amber-500 disabled:opacity-50 text-white text-sm font-medium transition"
            >
              {isImporting ? "A ler..." : "Importar Suprimentos (.csv / .xlsx)"}
            </button>

            {(stockRows || supplyItems || importWarnings.length > 0) && (
              <button
                type="button"
                onClick={handleResetSampleData}
                className="px-3 py-2 rounded-lg bg-[#1E293B] hover:bg-slate-700 text-slate-200 text-sm font-medium transition"
              >
                Repor Exemplo
              </button>
            )}
          </div>
        </div>

        {importWarnings.length > 0 && (
          <div className="bg-amber-950/50 border border-amber-700/70 rounded-xl p-4 space-y-1">
            <p className="text-sm font-semibold text-amber-300">Avisos da leitura da planilha:</p>
            <ul className="list-disc list-inside text-xs text-amber-200 space-y-0.5">
              {importWarnings.map((warn, idx) => (
                <li key={`${warn}-${idx}`}>{warn}</li>
              ))}
            </ul>
          </div>
        )}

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
            <StockModule rows={stockRows} />
          </div>
        )}

        {activeTab === "stock" && <StockModule rows={stockRows} />}
        {activeTab === "supplies" && <SuppliesModule items={supplyItems} />}
        {activeTab === "roadmap" && <RoadmapModule />}
      </main>
    </div>
  );
}
