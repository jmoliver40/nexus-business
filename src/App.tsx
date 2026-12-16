import React, { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import {
  AlertTriangle,
  ArrowUpDown,
  BarChart3,
  CheckCircle2,
  Clock,
  Download,
  Factory,
  Filter,
  Layers,
  Package,
  RefreshCw,
  Search,
  ShieldCheck,
  ShoppingCart,
  TrendingUp,
  Truck,
  Upload,
} from "lucide-react";

type TabId = "executiva" | "estoque" | "suprimentos" | "pcp" | "distribuicao";
type StockStatusFilter = "TODOS" | "CRITICO" | "SAUDAVEL" | "EXCESSO";
type AbcFilter = "TODOS" | "A" | "B" | "C";
type SupplyFilter = "TODOS" | "REPOR_AGORA" | "ATRASADO" | "NO_PRAZO";

interface StockInputRow {
  sku: string;
  descricao: string;
  saldo: number;
  demanda_media_dia: number;
  custo_unit: number;
}

interface SupplyInputRow {
  po_id: string;
  sku: string;
  descricao: string;
  qtd_aberta: number;
  custo_unit: number;
  lead_time_dias: number;
  atraso_dias: number;
  classe_abc: "A" | "B" | "C";
}

interface ParseResult<T> {
  rows: T[];
  warnings: string[];
}

interface EnrichedStockItem extends StockInputRow {
  coberturaDias: number;
  valorEstoque: number;
  statusCobertura: "CRITICO" | "SAUDAVEL" | "EXCESSO";
  classeAbc: "A" | "B" | "C";
  percentualAcumulado: number;
  pontoPedido: number;
  sugestaoCompra: number;
}

interface EnrichedSupplyItem extends SupplyInputRow {
  valorAberto: number;
  reporAgora: boolean;
  statusEntrega: "ATRASADO" | "ATENCAO" | "NO_PRAZO";
}

interface PcpOrderRow {
  opId: string;
  linha: string;
  sku: string;
  descricao: string;
  qtdPlanejada: number;
  qtdRealizada: number;
  capacidadeHoras: number;
  horasAlocadas: number;
  leadTimeHoras: number;
  atrasoHoras: number;
  classeAbc: "A" | "B" | "C";
}

interface DistributionOrderRow {
  embarqueId: string;
  pedidoId: string;
  ufDestino: string;
  transportadora: string;
  valorCarga: number;
  prazoAcordadoDias: number;
  leadTimeRealDias: number;
  noPrazo: boolean;
  completo: boolean;
}

const STORAGE_KEYS = {
  stock: "nexus_business_stock_v1",
  stockMeta: "nexus_business_stock_meta_v1",
  supplies: "nexus_business_supplies_v1",
  suppliesMeta: "nexus_business_supplies_meta_v1",
};

const INITIAL_STOCK_DATA: StockInputRow[] = [
  { sku: "SKU-1001", descricao: "Motor Redutor Industrial 5CV", saldo: 42, demanda_media_dia: 1.5, custo_unit: 3450.0 },
  { sku: "SKU-1002", descricao: "Inversor de Frequência 10A Trifásico", saldo: 68, demanda_media_dia: 2.2, custo_unit: 2180.0 },
  { sku: "SKU-1003", descricao: "Sensor Indutivo Alta Precisão M18", saldo: 310, demanda_media_dia: 18.0, custo_unit: 295.0 },
  { sku: "SKU-1004", descricao: "Válvula Proporcional Hidráulica 3/4", saldo: 24, demanda_media_dia: 1.4, custo_unit: 3890.0 },
  { sku: "SKU-1005", descricao: "Rolamento Autocompensador 22216", saldo: 145, demanda_media_dia: 4.5, custo_unit: 620.0 },
  { sku: "SKU-1006", descricao: "Controlador Lógico Programável CLP-24", saldo: 19, demanda_media_dia: 0.7, custo_unit: 4320.0 },
  { sku: "SKU-1007", descricao: "Bomba Centrífuga Inox 3CV", saldo: 28, demanda_media_dia: 0.6, custo_unit: 2790.0 },
  { sku: "SKU-1008", descricao: "Cabo Blindado Controle 4x1,5mm (Rolo)", saldo: 95, demanda_media_dia: 2.8, custo_unit: 740.0 },
  { sku: "SKU-1009", descricao: "Contator de Potência 65A 220V", saldo: 210, demanda_media_dia: 7.5, custo_unit: 310.0 },
  { sku: "SKU-1010", descricao: "Cilindro Pneumático Dupla Ação 80mm", saldo: 54, demanda_media_dia: 1.2, custo_unit: 1120.0 },
  { sku: "SKU-1011", descricao: "Transmissor de Pressão Digital 0-16bar", saldo: 36, demanda_media_dia: 2.1, custo_unit: 1480.0 },
  { sku: "SKU-1012", descricao: "Correia Sincronizadora Industrial HTD", saldo: 420, demanda_media_dia: 11.0, custo_unit: 118.0 },
  { sku: "SKU-1013", descricao: "Acoplamento Elástico Eixo 45mm", saldo: 88, demanda_media_dia: 1.3, custo_unit: 540.0 },
  { sku: "SKU-1014", descricao: "Filtro coalescente Linha Ar Comprimido", saldo: 160, demanda_media_dia: 6.4, custo_unit: 285.0 },
  { sku: "SKU-1015", descricao: "Disjuntor Caixa Moldada 160A", saldo: 48, demanda_media_dia: 1.1, custo_unit: 890.0 },
  { sku: "SKU-1016", descricao: "Fonte Chaveada Industrial 24VDC 20A", saldo: 132, demanda_media_dia: 4.4, custo_unit: 320.0 },
  { sku: "SKU-1017", descricao: "Mancal Bi-Partido Ferro Fundido SN516", saldo: 74, demanda_media_dia: 0.9, custo_unit: 510.0 },
  { sku: "SKU-1018", descricao: "Mangueira Hidráulica Alta Pressão 1/2", saldo: 260, demanda_media_dia: 9.0, custo_unit: 142.0 },
  { sku: "SKU-1019", descricao: "Encoder Incremental 1024 Pulsos", saldo: 22, demanda_media_dia: 1.3, custo_unit: 1590.0 },
  { sku: "SKU-1020", descricao: "Chave Seccionadora Rotativa 100A", saldo: 92, demanda_media_dia: 2.0, custo_unit: 365.0 },
  { sku: "SKU-1021", descricao: "Relé Térmico de Sobrecarga 23-32A", saldo: 185, demanda_media_dia: 5.5, custo_unit: 175.0 },
  { sku: "SKU-1022", descricao: "Atuador Rotativo Pneumático 90 Graus", saldo: 31, demanda_media_dia: 0.5, custo_unit: 980.0 },
  { sku: "SKU-1023", descricao: "Placa Interface Comunicação Modbus", saldo: 40, demanda_media_dia: 1.0, custo_unit: 720.0 },
  { sku: "SKU-1024", descricao: "Botoeira Emergência Dupla Blindada", saldo: 340, demanda_media_dia: 12.0, custo_unit: 82.0 },
  { sku: "SKU-1025", descricao: "Termopar Tipo K Haste Inox 300mm", saldo: 150, demanda_media_dia: 4.2, custo_unit: 176.0 },
  { sku: "SKU-1026", descricao: "Engrenagem Helicoidal Aço Temperado", saldo: 46, demanda_media_dia: 0.6, custo_unit: 540.0 },
  { sku: "SKU-1027", descricao: "Sinalizador Audiovisual LED 24V", saldo: 290, demanda_media_dia: 8.5, custo_unit: 78.0 },
  { sku: "SKU-1028", descricao: "Válvula Solenoide 5/2 Vias 1/4", saldo: 118, demanda_media_dia: 3.9, custo_unit: 185.0 },
  { sku: "SKU-1029", descricao: "Prensa Cabo Metálico PG21 (Pacote 10)", saldo: 380, demanda_media_dia: 10.5, custo_unit: 54.0 },
  { sku: "SKU-1030", descricao: "Fita Isolante Alta Fusão Industrial", saldo: 423, demanda_media_dia: 14.0, custo_unit: 30.0 },
];

const INITIAL_SUPPLIES_DATA: SupplyInputRow[] = [
  { po_id: "PO-2026-041", sku: "SKU-1003", descricao: "Sensor Indutivo Alta Precisão M18", qtd_aberta: 120, custo_unit: 295.0, lead_time_dias: 12, atraso_dias: 4, classe_abc: "A" },
  { po_id: "PO-2026-042", sku: "SKU-1004", descricao: "Válvula Proporcional Hidráulica 3/4", qtd_aberta: 6, custo_unit: 3890.0, lead_time_dias: 18, atraso_dias: 5, classe_abc: "A" },
  { po_id: "PO-2026-043", sku: "SKU-1011", descricao: "Transmissor de Pressão Digital 0-16bar", qtd_aberta: 8, custo_unit: 1480.0, lead_time_dias: 14, atraso_dias: 2, classe_abc: "A" },
  { po_id: "PO-2026-044", sku: "SKU-1019", descricao: "Encoder Incremental 1024 Pulsos", qtd_aberta: 5, custo_unit: 1590.0, lead_time_dias: 15, atraso_dias: 0, classe_abc: "B" },
  { po_id: "PO-2026-045", sku: "SKU-1001", descricao: "Motor Redutor Industrial 5CV", qtd_aberta: 2, custo_unit: 3450.0, lead_time_dias: 20, atraso_dias: 0, classe_abc: "A" },
  { po_id: "PO-2026-046", sku: "SKU-1014", descricao: "Filtro coalescente Linha Ar Comprimido", qtd_aberta: 15, custo_unit: 285.0, lead_time_dias: 10, atraso_dias: 1, classe_abc: "B" },
  { po_id: "PO-2026-047", sku: "SKU-1028", descricao: "Válvula Solenoide 5/2 Vias 1/4", qtd_aberta: 12, custo_unit: 185.0, lead_time_dias: 9, atraso_dias: 0, classe_abc: "C" },
  { po_id: "PO-2026-048", sku: "SKU-1024", descricao: "Botoeira Emergência Dupla Blindada", qtd_aberta: 10, custo_unit: 82.0, lead_time_dias: 7, atraso_dias: 0, classe_abc: "C" },
];

const INITIAL_PCP_DATA: PcpOrderRow[] = [
  { opId: "OP-901", linha: "Linha 01 — Montagem Eletromecânica", sku: "SKU-1001", descricao: "Motor Redutor Industrial 5CV", qtdPlanejada: 40, qtdRealizada: 38, capacidadeHoras: 160, horasAlocadas: 154, leadTimeHoras: 36, atrasoHoras: 0, classeAbc: "A" },
  { opId: "OP-902", linha: "Linha 02 — Automação & Drive", sku: "SKU-1002", descricao: "Inversor de Frequência 10A Trifásico", qtdPlanejada: 55, qtdRealizada: 49, capacidadeHoras: 160, horasAlocadas: 172, leadTimeHoras: 42, atrasoHoras: 6, classeAbc: "A" },
  { opId: "OP-903", linha: "Linha 03 — Sensores & Instrumentação", sku: "SKU-1003", descricao: "Sensor Indutivo Alta Precisão M18", qtdPlanejada: 220, qtdRealizada: 215, capacidadeHoras: 160, horasAlocadas: 148, leadTimeHoras: 24, atrasoHoras: 0, classeAbc: "A" },
  { opId: "OP-904", linha: "Linha 04 — Hidráulica Pesada", sku: "SKU-1004", descricao: "Válvula Proporcional Hidráulica 3/4", qtdPlanejada: 25, qtdRealizada: 20, capacidadeHoras: 140, horasAlocadas: 152, leadTimeHoras: 48, atrasoHoras: 8, classeAbc: "A" },
  { opId: "OP-905", linha: "Linha 01 — Montagem Eletromecânica", sku: "SKU-1006", descricao: "Controlador Lógico Programável CLP-24", qtdPlanejada: 18, qtdRealizada: 18, capacidadeHoras: 120, horasAlocadas: 108, leadTimeHoras: 28, atrasoHoras: 0, classeAbc: "B" },
  { opId: "OP-906", linha: "Linha 02 — Automação & Drive", sku: "SKU-1019", descricao: "Encoder Incremental 1024 Pulsos", qtdPlanejada: 30, qtdRealizada: 28, capacidadeHoras: 120, horasAlocadas: 114, leadTimeHoras: 26, atrasoHoras: 0, classeAbc: "B" },
];

const INITIAL_DISTRIBUTION_DATA: DistributionOrderRow[] = [
  { embarqueId: "EMB-4401", pedidoId: "PED-8812", ufDestino: "SP", transportadora: "Expresso Sudeste", valorCarga: 148200, prazoAcordadoDias: 2, leadTimeRealDias: 2, noPrazo: true, completo: true },
  { embarqueId: "EMB-4402", pedidoId: "PED-8815", ufDestino: "RJ", transportadora: "TransRio Log", valorCarga: 92400, prazoAcordadoDias: 1, leadTimeRealDias: 1, noPrazo: true, completo: true },
  { embarqueId: "EMB-4403", pedidoId: "PED-8819", ufDestino: "MG", transportadora: "Rodoviário Minas", valorCarga: 116800, prazoAcordadoDias: 3, leadTimeRealDias: 4, noPrazo: false, completo: true },
  { embarqueId: "EMB-4404", pedidoId: "PED-8824", ufDestino: "ES", transportadora: "Expresso Sudeste", valorCarga: 74500, prazoAcordadoDias: 3, leadTimeRealDias: 3, noPrazo: true, completo: true },
  { embarqueId: "EMB-4405", pedidoId: "PED-8827", ufDestino: "PR", transportadora: "SulCarga Express", valorCarga: 132900, prazoAcordadoDias: 4, leadTimeRealDias: 4, noPrazo: true, completo: false },
  { embarqueId: "EMB-4406", pedidoId: "PED-8830", ufDestino: "SP", transportadora: "TransRio Log", valorCarga: 164300, prazoAcordadoDias: 2, leadTimeRealDias: 2, noPrazo: true, completo: true },
  { embarqueId: "EMB-4407", pedidoId: "PED-8833", ufDestino: "BA", transportadora: "Nordeste Cargo", valorCarga: 88600, prazoAcordadoDias: 6, leadTimeRealDias: 7, noPrazo: false, completo: true },
  { embarqueId: "EMB-4408", pedidoId: "PED-8839", ufDestino: "SC", transportadora: "SulCarga Express", valorCarga: 109400, prazoAcordadoDias: 4, leadTimeRealDias: 4, noPrazo: true, completo: true },
];

function formatCurrency(value: number): string {
  return value.toLocaleString("pt-BR", {
    style: "currency",
    currency: "BRL",
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

function formatNumber(value: number, decimals = 1): string {
  return value.toLocaleString("pt-BR", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

function parsePtBrNumber(raw: unknown): number {
  if (typeof raw === "number") return Number.isFinite(raw) ? raw : 0;
  if (raw === null || raw === undefined) return 0;
  const cleaned = String(raw)
    .replace(/R\$/gi, "")
    .replace(/\s+/g, "")
    .trim();
  if (!cleaned) return 0;
  if (cleaned.includes(",") && cleaned.includes(".")) {
    const num = Number(cleaned.replace(/\./g, "").replace(",", "."));
    return Number.isFinite(num) ? num : 0;
  }
  if (cleaned.includes(",")) {
    const num = Number(cleaned.replace(",", "."));
    return Number.isFinite(num) ? num : 0;
  }
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : 0;
}

function normalizeHeaderKey(key: string): string {
  return key
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_|_$/g, "");
}

async function readSpreadsheetObjects(file: File): Promise<Record<string, unknown>[]> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) return [];
  const sheet = workbook.Sheets[firstSheetName];
  const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: "" });
  if (!rawMatrix.length) return [];

  let headerRowIndex = 0;
  for (let i = 0; i < Math.min(rawMatrix.length, 15); i++) {
    const row = rawMatrix[i];
    if (!Array.isArray(row)) continue;
    const normalizedCells = row.map((c) => normalizeHeaderKey(String(c ?? "")));
    if (
      normalizedCells.includes("sku") ||
      normalizedCells.includes("codigo") ||
      normalizedCells.includes("po_id") ||
      normalizedCells.includes("po") ||
      normalizedCells.includes("pedido")
    ) {
      headerRowIndex = i;
      break;
    }
  }

  const headers = (rawMatrix[headerRowIndex] || []).map((c, idx) => {
    const norm = normalizeHeaderKey(String(c ?? ""));
    return norm || `col_${idx}`;
  });

  const objects: Record<string, unknown>[] = [];
  for (let r = headerRowIndex + 1; r < rawMatrix.length; r++) {
    const row = rawMatrix[r];
    if (!Array.isArray(row)) continue;
    const hasAnyValue = row.some((cell) => String(cell ?? "").trim() !== "");
    if (!hasAnyValue) continue;
    const obj: Record<string, unknown> = {};
    headers.forEach((h, idx) => {
      obj[h] = row[idx] ?? "";
    });
    objects.push(obj);
  }
  return objects;
}

async function parseStockSpreadsheet(file: File): Promise<ParseResult<StockInputRow>> {
  const rowsObj = await readSpreadsheetObjects(file);
  const rows: StockInputRow[] = [];
  const warnings: string[] = [];

  rowsObj.forEach((raw, idx) => {
    const sku = String(raw.sku ?? raw.codigo ?? raw.item ?? "").trim();
    const descricao = String(raw.descricao ?? raw.produto ?? raw.item_desc ?? sku).trim();
    if (!sku) {
      warnings.push(`Linha ${idx + 2}: SKU ausente, linha ignorada.`);
      return;
    }
    const saldo = parsePtBrNumber(raw.saldo ?? raw.estoque ?? raw.qtd_estoque ?? raw.quantidade);
    const demanda = parsePtBrNumber(
      raw.demanda_media_dia ?? raw.demanda_dia ?? raw.demanda ?? raw.consumo_dia
    );
    const custo = parsePtBrNumber(
      raw.custo_unit ?? raw.custo_unitario ?? raw.valor_unit ?? raw.custo
    );

    if (saldo < 0 || demanda < 0 || custo < 0) {
      warnings.push(`SKU ${sku}: valores negativos ajustados para zero.`);
    }

    rows.push({
      sku,
      descricao: descricao || sku,
      saldo: Math.max(0, saldo),
      demanda_media_dia: Math.max(0, demanda),
      custo_unit: Math.max(0, custo),
    });
  });

  return { rows, warnings };
}

async function parseSuppliesSpreadsheet(file: File): Promise<ParseResult<SupplyInputRow>> {
  const rowsObj = await readSpreadsheetObjects(file);
  const rows: SupplyInputRow[] = [];
  const warnings: string[] = [];

  rowsObj.forEach((raw, idx) => {
    const poId = String(raw.po_id ?? raw.po ?? raw.pedido ?? raw.ordem ?? `PO-${idx + 1}`).trim();
    const sku = String(raw.sku ?? raw.codigo ?? "").trim();
    const descricao = String(raw.descricao ?? raw.produto ?? sku).trim();
    if (!sku) {
      warnings.push(`Pedido ${poId}: SKU ausente, linha ignorada.`);
      return;
    }
    const qtdAberta = Math.max(
      0,
      parsePtBrNumber(raw.qtd_aberta ?? raw.quantidade ?? raw.qtd ?? raw.saldo_po)
    );
    const custoUnit = Math.max(
      0,
      parsePtBrNumber(raw.custo_unit ?? raw.custo_unitario ?? raw.preco_unit ?? raw.custo)
    );
    const leadTime = Math.max(
      0,
      Math.round(parsePtBrNumber(raw.lead_time_dias ?? raw.lead_time ?? raw.lt ?? 10))
    );
    const atraso = Math.max(
      0,
      Math.round(parsePtBrNumber(raw.atraso_dias ?? raw.atraso ?? 0))
    );
    const rawAbc = String(raw.classe_abc ?? raw.abc ?? raw.curva_abc ?? "B")
      .trim()
      .toUpperCase();
    const classeAbc: "A" | "B" | "C" =
      rawAbc === "A" || rawAbc === "B" || rawAbc === "C" ? rawAbc : "B";

    rows.push({
      po_id: poId,
      sku,
      descricao: descricao || sku,
      qtd_aberta: qtdAberta,
      custo_unit: custoUnit,
      lead_time_dias: leadTime,
      atraso_dias: atraso,
      classe_abc: classeAbc,
    });
  });

  return { rows, warnings };
}

function downloadCsv(filename: string, headers: string[], rows: (string | number)[][]) {
  const escapeCell = (cell: string | number) => {
    const str = String(cell ?? "");
    if (str.includes(";") || str.includes('"') || str.includes("\n")) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };
  const csvContent =
    "\uFEFF" +
    [headers.map(escapeCell).join(";"), ...rows.map((r) => r.map(escapeCell).join(";"))].join("\n");
  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.setAttribute("download", filename);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

export function App() {
  const [activeTab, setActiveTab] = useState<TabId>("executiva");

  const [stockData, setStockData] = useState<StockInputRow[]>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEYS.stock);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch {
      // Fallback para base validada
    }
    return INITIAL_STOCK_DATA;
  });

  const [stockSourceLabel, setStockSourceLabel] = useState<string>(() => {
    return localStorage.getItem(STORAGE_KEYS.stockMeta) || "Base Validada (30 SKUs • Auditoria)";
  });

  const [suppliesData, setSuppliesData] = useState<SupplyInputRow[]>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEYS.supplies);
      if (saved) {
        const parsed = JSON.parse(saved);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch {
      // Fallback para base validada
    }
    return INITIAL_SUPPLIES_DATA;
  });

  const [suppliesSourceLabel, setSuppliesSourceLabel] = useState<string>(() => {
    return localStorage.getItem(STORAGE_KEYS.suppliesMeta) || "Base Validada (8 POs • Suprimentos)";
  });

  const [importWarnings, setImportWarnings] = useState<string[]>([]);
  const [importSuccess, setImportSuccess] = useState<string>("");

  const [stockSearch, setStockSearch] = useState("");
  const [stockStatusFilter, setStockStatusFilter] = useState<StockStatusFilter>("TODOS");
  const [stockAbcFilter, setStockAbcFilter] = useState<AbcFilter>("TODOS");
  const [stockSortBy, setStockSortBy] = useState<"valor" | "cobertura">("valor");

  const [supplySearch, setSupplySearch] = useState("");
  const [supplyFilter, setSupplyFilter] = useState<SupplyFilter>("TODOS");

  const [distUfFilter, setDistUfFilter] = useState<string>("TODOS");

  const stockFileInputRef = useRef<HTMLInputElement | null>(null);
  const suppliesFileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.stock, JSON.stringify(stockData));
      localStorage.setItem(STORAGE_KEYS.stockMeta, stockSourceLabel);
    } catch {
      // Ignora erro de cota de storage
    }
  }, [stockData, stockSourceLabel]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.supplies, JSON.stringify(suppliesData));
      localStorage.setItem(STORAGE_KEYS.suppliesMeta, suppliesSourceLabel);
    } catch {
      // Ignora erro de cota de storage
    }
  }, [suppliesData, suppliesSourceLabel]);

  const enrichedStock: EnrichedStockItem[] = useMemo(() => {
    const base = stockData.map((item) => {
      const valorEstoque = item.saldo * item.custo_unit;
      const coberturaDias =
        item.demanda_media_dia > 0 ? item.saldo / item.demanda_media_dia : item.saldo > 0 ? 999 : 0;
      const statusCobertura: "CRITICO" | "SAUDAVEL" | "EXCESSO" =
        coberturaDias < 20 ? "CRITICO" : coberturaDias <= 60 ? "SAUDAVEL" : "EXCESSO";
      const pontoPedido = Math.ceil(item.demanda_media_dia * 20);
      const estoqueAlvo = Math.ceil(item.demanda_media_dia * 35);
      const sugestaoCompra = item.saldo < pontoPedido ? Math.max(0, estoqueAlvo - item.saldo) : 0;
      return {
        ...item,
        valorEstoque,
        coberturaDias,
        statusCobertura,
        pontoPedido,
        sugestaoCompra,
      };
    });

    const sortedByValue = [...base].sort((a, b) => b.valorEstoque - a.valorEstoque);
    const totalValor = sortedByValue.reduce((acc, item) => acc + item.valorEstoque, 0);

    let acumulado = 0;
    const abcMap = new Map<string, { classeAbc: "A" | "B" | "C"; percentualAcumulado: number }>();

    sortedByValue.forEach((item) => {
      acumulado += item.valorEstoque;
      const pct = totalValor > 0 ? (acumulado / totalValor) * 100 : 100;
      const classeAbc: "A" | "B" | "C" = pct <= 80 ? "A" : pct <= 95 ? "B" : "C";
      abcMap.set(item.sku, { classeAbc, percentualAcumulado: pct });
    });

    return base.map((item) => {
      const abcInfo = abcMap.get(item.sku) || { classeAbc: "C", percentualAcumulado: 100 };
      return {
        ...item,
        classeAbc: abcInfo.classeAbc,
        percentualAcumulado: abcInfo.percentualAcumulado,
      };
    });
  }, [stockData]);

  const stockMapBySku = useMemo(() => {
    const map = new Map<string, EnrichedStockItem>();
    enrichedStock.forEach((item) => map.set(item.sku.toUpperCase(), item));
    return map;
  }, [enrichedStock]);

  const enrichedSupplies: EnrichedSupplyItem[] = useMemo(() => {
    return suppliesData.map((po) => {
      const valorAberto = po.qtd_aberta * po.custo_unit;
      const stockMatch = stockMapBySku.get(po.sku.toUpperCase());
      const coberturaAtual = stockMatch ? stockMatch.coberturaDias : 30;
      const reporAgora = coberturaAtual < 20 || po.atraso_dias > 0;
      const statusEntrega: "ATRASADO" | "ATENCAO" | "NO_PRAZO" =
        po.atraso_dias > 0 ? "ATRASADO" : po.lead_time_dias >= 15 ? "ATENCAO" : "NO_PRAZO";

      return {
        ...po,
        valorAberto,
        reporAgora,
        statusEntrega,
      };
    });
  }, [suppliesData, stockMapBySku]);

  const stockKpis = useMemo(() => {
    const valorTotal = enrichedStock.reduce((acc, i) => acc + i.valorEstoque, 0);
    const criticos = enrichedStock.filter((i) => i.statusCobertura === "CRITICO");
    const saudaveis = enrichedStock.filter((i) => i.statusCobertura === "SAUDAVEL");
    const excessos = enrichedStock.filter((i) => i.statusCobertura === "EXCESSO");
    const valorExcesso = excessos.reduce((acc, i) => acc + i.valorEstoque, 0);
    const coberturaMedia =
      enrichedStock.length > 0
        ? enrichedStock.reduce((acc, i) => acc + Math.min(i.coberturaDias, 120), 0) / enrichedStock.length
        : 0;

    return {
      totalSkus: enrichedStock.length,
      valorTotal,
      criticosCount: criticos.length,
      saudaveisCount: saudaveis.length,
      excessosCount: excessos.length,
      valorExcesso,
      coberturaMedia,
    };
  }, [enrichedStock]);

  const supplyKpis = useMemo(() => {
    const valorTotalAberto = enrichedSupplies.reduce((acc, i) => acc + i.valorAberto, 0);
    const atrasadosCount = enrichedSupplies.filter((i) => i.atraso_dias > 0).length;
    const reporAgoraCount = enrichedSupplies.filter((i) => i.reporAgora).length;
    const leadTimeMedio =
      enrichedSupplies.length > 0
        ? enrichedSupplies.reduce((acc, i) => acc + i.lead_time_dias, 0) / enrichedSupplies.length
        : 0;

    return {
      totalPos: enrichedSupplies.length,
      valorTotalAberto,
      atrasadosCount,
      reporAgoraCount,
      leadTimeMedio,
    };
  }, [enrichedSupplies]);

  const pcpKpis = useMemo(() => {
    const totalPlanejado = INITIAL_PCP_DATA.reduce((acc, i) => acc + i.qtdPlanejada, 0);
    const totalRealizado = INITIAL_PCP_DATA.reduce((acc, i) => acc + i.qtdRealizada, 0);
    const aderenciaPlano = totalPlanejado > 0 ? (totalRealizado / totalPlanejado) * 100 : 0;

    const totalCap = INITIAL_PCP_DATA.reduce((acc, i) => acc + i.capacidadeHoras, 0);
    const totalAloc = INITIAL_PCP_DATA.reduce((acc, i) => acc + i.horasAlocadas, 0);
    const ocupacaoMedia = totalCap > 0 ? (totalAloc / totalCap) * 100 : 0;

    const gargalosCount = INITIAL_PCP_DATA.filter((i) => i.horasAlocadas > i.capacidadeHoras).length;
    const ordensAtraso = INITIAL_PCP_DATA.filter((i) => i.atrasoHoras > 0).length;

    return {
      aderenciaPlano,
      ocupacaoMedia,
      gargalosCount,
      ordensAtraso,
      totalOrdens: INITIAL_PCP_DATA.length,
    };
  }, []);

  const distKpis = useMemo(() => {
    const totalEmbarques = INITIAL_DISTRIBUTION_DATA.length;
    const otifCount = INITIAL_DISTRIBUTION_DATA.filter((i) => i.noPrazo && i.completo).length;
    const otifPct = totalEmbarques > 0 ? (otifCount / totalEmbarques) * 100 : 0;
    const valorTransportado = INITIAL_DISTRIBUTION_DATA.reduce((acc, i) => acc + i.valorCarga, 0);
    const leadTimeMedio =
      totalEmbarques > 0
        ? INITIAL_DISTRIBUTION_DATA.reduce((acc, i) => acc + i.leadTimeRealDias, 0) / totalEmbarques
        : 0;
    const atrasosEntrega = INITIAL_DISTRIBUTION_DATA.filter((i) => !i.noPrazo).length;

    return {
      totalEmbarques,
      otifPct,
      valorTransportado,
      leadTimeMedio,
      atrasosEntrega,
    };
  }, []);

  const filteredStock = useMemo(() => {
    return enrichedStock
      .filter((item) => {
        const matchesSearch =
          item.sku.toLowerCase().includes(stockSearch.toLowerCase()) ||
          item.descricao.toLowerCase().includes(stockSearch.toLowerCase());
        const matchesStatus =
          stockStatusFilter === "TODOS" || item.statusCobertura === stockStatusFilter;
        const matchesAbc = stockAbcFilter === "TODOS" || item.classeAbc === stockAbcFilter;
        return matchesSearch && matchesStatus && matchesAbc;
      })
      .sort((a, b) =>
        stockSortBy === "valor" ? b.valorEstoque - a.valorEstoque : a.coberturaDias - b.coberturaDias
      );
  }, [enrichedStock, stockSearch, stockStatusFilter, stockAbcFilter, stockSortBy]);

  const filteredSupplies = useMemo(() => {
    return enrichedSupplies.filter((item) => {
      const matchesSearch =
        item.po_id.toLowerCase().includes(supplySearch.toLowerCase()) ||
        item.sku.toLowerCase().includes(supplySearch.toLowerCase()) ||
        item.descricao.toLowerCase().includes(supplySearch.toLowerCase());
      if (!matchesSearch) return false;
      if (supplyFilter === "REPOR_AGORA") return item.reporAgora;
      if (supplyFilter === "ATRASADO") return item.atraso_dias > 0;
      if (supplyFilter === "NO_PRAZO") return item.atraso_dias === 0;
      return true;
    });
  }, [enrichedSupplies, supplySearch, supplyFilter]);

  const filteredDistribution = useMemo(() => {
    if (distUfFilter === "TODOS") return INITIAL_DISTRIBUTION_DATA;
    return INITIAL_DISTRIBUTION_DATA.filter((d) => d.ufDestino === distUfFilter);
  }, [distUfFilter]);

  const handleStockUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportWarnings([]);
    setImportSuccess("");
    try {
      const result = await parseStockSpreadsheet(file);
      if (result.rows.length > 0) {
        setStockData(result.rows);
        setStockSourceLabel(`Arquivo importado: ${file.name} (${result.rows.length} SKUs)`);
        setImportSuccess(
          `Estoque atualizado com sucesso (${result.rows.length} SKUs carregados e salvos no navegador).`
        );
      } else {
        setImportWarnings(["Nenhuma linha válida de estoque foi encontrada no arquivo."]);
      }
      if (result.warnings.length > 0) {
        setImportWarnings(result.warnings);
      }
    } catch (err) {
      setImportWarnings([
        err instanceof Error ? err.message : "Erro ao ler a planilha de estoque.",
      ]);
    } finally {
      e.target.value = "";
    }
  };

  const handleSuppliesUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportWarnings([]);
    setImportSuccess("");
    try {
      const result = await parseSuppliesSpreadsheet(file);
      if (result.rows.length > 0) {
        setSuppliesData(result.rows);
        setSuppliesSourceLabel(`Arquivo importado: ${file.name} (${result.rows.length} POs)`);
        setImportSuccess(
          `Suprimentos atualizados com sucesso (${result.rows.length} pedidos carregados e salvos no navegador).`
        );
      } else {
        setImportWarnings(["Nenhuma ordem de compra válida foi encontrada no arquivo."]);
      }
      if (result.warnings.length > 0) {
        setImportWarnings(result.warnings);
      }
    } catch (err) {
      setImportWarnings([
        err instanceof Error ? err.message : "Erro ao ler a planilha de suprimentos.",
      ]);
    } finally {
      e.target.value = "";
    }
  };

  const handleResetDefaultData = () => {
    setStockData(INITIAL_STOCK_DATA);
    setSuppliesData(INITIAL_SUPPLIES_DATA);
    setStockSourceLabel("Base Validada (30 SKUs • Auditoria)");
    setSuppliesSourceLabel("Base Validada (8 POs • Suprimentos)");
    setImportWarnings([]);
    setImportSuccess("Base inicial validada restaurada e salva.");
    try {
      localStorage.removeItem(STORAGE_KEYS.stock);
      localStorage.removeItem(STORAGE_KEYS.stockMeta);
      localStorage.removeItem(STORAGE_KEYS.supplies);
      localStorage.removeItem(STORAGE_KEYS.suppliesMeta);
    } catch {
      // Ignora
    }
  };

  const handleExportStockCsv = () => {
    downloadCsv(
      "nexus_business_estoque_cobertura.csv",
      [
        "SKU",
        "Descrição",
        "Classe ABC",
        "Saldo",
        "Demanda Média/Dia",
        "Cobertura (Dias)",
        "Status",
        "Custo Unitário (R$)",
        "Valor em Estoque (R$)",
        "Ponto de Pedido",
        "Sugestão de Compra",
      ],
      filteredStock.map((item) => [
        item.sku,
        item.descricao,
        item.classeAbc,
        item.saldo,
        formatNumber(item.demanda_media_dia, 2),
        formatNumber(item.coberturaDias, 1),
        item.statusCobertura,
        formatNumber(item.custo_unit, 2),
        formatNumber(item.valorEstoque, 2),
        item.pontoPedido,
        item.sugestaoCompra,
      ])
    );
  };

  const handleExportSuppliesCsv = () => {
    downloadCsv(
      "nexus_business_suprimentos_pos.csv",
      [
        "Pedido (PO)",
        "SKU",
        "Descrição",
        "Classe ABC",
        "Qtd Aberta",
        "Custo Unitário (R$)",
        "Valor em Aberto (R$)",
        "Lead Time (Dias)",
        "Atraso (Dias)",
        "Prioridade",
      ],
      filteredSupplies.map((po) => [
        po.po_id,
        po.sku,
        po.descricao,
        po.classe_abc,
        po.qtd_aberta,
        formatNumber(po.custo_unit, 2),
        formatNumber(po.valorAberto, 2),
        po.lead_time_dias,
        po.atraso_dias,
        po.reporAgora ? "REPOR AGORA" : "REGULAR",
      ])
    );
  };

  return (
    <div className="min-h-screen bg-slate-950 text-slate-100 font-sans">
      <input
        ref={stockFileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        className="hidden"
        onChange={handleStockUpload}
      />
      <input
        ref={suppliesFileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        className="hidden"
        onChange={handleSuppliesUpload}
      />

      <header className="border-b border-slate-800 bg-slate-900/90 backdrop-blur sticky top-0 z-20">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-4 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="h-10 w-10 rounded-xl bg-emerald-500/15 border border-emerald-500/40 flex items-center justify-center text-emerald-400">
              <Layers className="h-5 w-5" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="text-lg sm:text-xl font-bold tracking-tight text-white">
                  NEXUS BUSINESS
                </h1>
                <span className="text-[11px] font-semibold uppercase tracking-wider px-2 py-0.5 rounded-full bg-emerald-500/15 text-emerald-300 border border-emerald-500/30">
                  Supply Chain Intelligence
                </span>
              </div>
              <p className="text-xs text-slate-400">
                Governança de Estoques, Suprimentos, PCP e Distribuição • Dados Persistidos Localmente
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              onClick={() => stockFileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 hover:bg-emerald-500 text-white transition cursor-pointer"
            >
              <Upload className="h-3.5 w-3.5" />
              Importar Estoque (.csv/.xlsx)
            </button>
            <button
              onClick={() => suppliesFileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-sky-600 hover:bg-sky-500 text-white transition cursor-pointer"
            >
              <Upload className="h-3.5 w-3.5" />
              Importar Suprimentos
            </button>
            <button
              onClick={handleResetDefaultData}
              title="Restaurar base inicial validada"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 transition cursor-pointer"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              Repor Base Inicial
            </button>
          </div>
        </div>

        <div className="max-w-7xl mx-auto px-4 sm:px-6 flex overflow-x-auto gap-1 border-t border-slate-800/80">
          {[
            { id: "executiva", label: "Visão Executiva", icon: BarChart3 },
            { id: "estoque", label: "Cobertura de Estoque", icon: Package },
            { id: "suprimentos", label: "Suprimentos", icon: ShoppingCart },
            { id: "pcp", label: "PCP", icon: Factory },
            { id: "distribuicao", label: "Distribuição", icon: Truck },
          ].map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                onClick={() => setActiveTab(tab.id as TabId)}
                className={`inline-flex items-center gap-2 px-4 py-3 text-sm font-medium border-b-2 whitespace-nowrap transition cursor-pointer ${
                  active
                    ? "border-emerald-400 text-emerald-300 bg-slate-800/40"
                    : "border-transparent text-slate-400 hover:text-slate-200 hover:bg-slate-900"
                }`}
              >
                <Icon className="h-4 w-4" />
                {tab.label}
              </button>
            );
          })}
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 py-6 space-y-6">
        {importSuccess && (
          <div className="rounded-xl border border-emerald-500/40 bg-emerald-950/40 px-4 py-3 flex items-center justify-between gap-3 text-sm text-emerald-200">
            <div className="flex items-center gap-2">
              <CheckCircle2 className="h-4 w-4 text-emerald-400 shrink-0" />
              <span>{importSuccess}</span>
            </div>
            <button
              onClick={() => setImportSuccess("")}
              className="text-xs text-emerald-300 hover:underline cursor-pointer"
            >
              Fechar
            </button>
          </div>
        )}

        {importWarnings.length > 0 && (
          <div className="rounded-xl border border-amber-500/40 bg-amber-950/40 p-4 space-y-1.5 text-sm text-amber-200">
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-2 font-semibold text-amber-300">
                <AlertTriangle className="h-4 w-4" />
                <span>Avisos de Saneamento da Planilha ({importWarnings.length})</span>
              </div>
              <button
                onClick={() => setImportWarnings([])}
                className="text-xs text-amber-300 hover:underline cursor-pointer"
              >
                Limpar avisos
              </button>
            </div>
            <ul className="list-disc list-inside text-xs space-y-0.5 text-amber-100/90">
              {importWarnings.map((w, idx) => (
                <li key={idx}>{w}</li>
              ))}
            </ul>
          </div>
        )}

        {activeTab === "executiva" && (
          <div className="space-y-6">
            <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
              <div>
                <h2 className="text-lg font-semibold text-white">
                  Painel Executivo Integrado — Ponta a Ponta
                </h2>
                <p className="text-xs text-slate-400">
                  Fontes ativas: {stockSourceLabel} • {suppliesSourceLabel}
                </p>
              </div>
              <div className="inline-flex items-center gap-1.5 text-xs text-emerald-300 bg-emerald-500/10 border border-emerald-500/30 px-3 py-1.5 rounded-lg">
                <ShieldCheck className="h-4 w-4" />
                Alterações salvas automaticamente neste navegador
              </div>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-4 gap-4">
              <div
                onClick={() => setActiveTab("estoque")}
                className="rounded-2xl border border-slate-800 bg-slate-900/80 p-5 hover:border-emerald-500/50 transition cursor-pointer space-y-3"
              >
                <div className="flex items-center justify-between">
                  <span className="text-xs font-semibold uppercase tracking-wider text-emerald-400">
                    Cobertura de Estoque
                  </span>
                  <Package className="h-4 w-4 text-emerald-400" />
                </div>
                <div>
                  <div className="text-2xl font-bold text-white">
                    {formatCurrency(stockKpis.valorTotal)}
                  </div>
                  <div className="text-xs text-slate-400 mt-0.5">
                    {stockKpis.totalSkus} SKUs ativos • Cobertura média{" "}
                    {formatNumber(stockKpis.coberturaMedia, 1)}d
                  </div>
                </div>
                <div className="pt-2 border-t border-slate-800 flex items-center justify-between text-xs">
                  <span className="text-rose-400 font-medium">
                    {stockKpis.criticosCount} críticos (&lt;20d)
                  </span>
                  <span className="text-amber-400 font-medium">
                    {stockKpis.excessosCount} excesso (&gt;60d)
                  </span>
                </div>
              </div>

              <div
                onClick={() => setActiveTab("suprimentos")}
                className="rounded-2xl border border-slate-800 bg-slate-900/80 p-5 hover:border-sky-500/50 transition cursor-pointer space-y-3"
              >
                <div className="flex items-center justify-between">
                  <span className="text-xs font-semibold uppercase tracking-wider text-sky-400">
                    Suprimentos & Compras
                  </span>
                  <ShoppingCart className="h-4 w-4 text-sky-400" />
                </div>
                <div>
                  <div className="text-2xl font-bold text-white">
                    {formatCurrency(supplyKpis.valorTotalAberto)}
                  </div>
                  <div className="text-xs text-slate-400 mt-0.5">
                    {supplyKpis.totalPos} POs em aberto • Lead time médio{" "}
                    {formatNumber(supplyKpis.leadTimeMedio, 1)}d
                  </div>
                </div>
                <div className="pt-2 border-t border-slate-800 flex items-center justify-between text-xs">
                  <span className="text-rose-400 font-medium">
                    {supplyKpis.atrasadosCount} pedidos em atraso
                  </span>
                  <span className="text-sky-300 font-medium">
                    {supplyKpis.reporAgoraCount} repor agora
                  </span>
                </div>
              </div>

              <div
                onClick={() => setActiveTab("pcp")}
                className="rounded-2xl border border-slate-800 bg-slate-900/80 p-5 hover:border-violet-500/50 transition cursor-pointer space-y-3"
              >
                <div className="flex items-center justify-between">
                  <span className="text-xs font-semibold uppercase tracking-wider text-violet-400">
                    PCP & Capacidade
                  </span>
                  <Factory className="h-4 w-4 text-violet-400" />
                </div>
                <div>
                  <div className="text-2xl font-bold text-white">
                    {formatNumber(pcpKpis.aderenciaPlano, 1)}%
                  </div>
                  <div className="text-xs text-slate-400 mt-0.5">
                    Aderência ao MPS • Ocupação {formatNumber(pcpKpis.ocupacaoMedia, 1)}%
                  </div>
                </div>
                <div className="pt-2 border-t border-slate-800 flex items-center justify-between text-xs">
                  <span className="text-amber-400 font-medium">
                    {pcpKpis.gargalosCount} linhas em sobrecarga
                  </span>
                  <span className="text-slate-300">{pcpKpis.totalOrdens} OPs monitoradas</span>
                </div>
              </div>

              <div
                onClick={() => setActiveTab("distribuicao")}
                className="rounded-2xl border border-slate-800 bg-slate-900/80 p-5 hover:border-amber-500/50 transition cursor-pointer space-y-3"
              >
                <div className="flex items-center justify-between">
                  <span className="text-xs font-semibold uppercase tracking-wider text-amber-400">
                    Distribuição & OTIF
                  </span>
                  <Truck className="h-4 w-4 text-amber-400" />
                </div>
                <div>
                  <div className="text-2xl font-bold text-white">
                    {formatNumber(distKpis.otifPct, 1)}%
                  </div>
                  <div className="text-xs text-slate-400 mt-0.5">
                    OTIF Consolidado • Carga {formatCurrency(distKpis.valorTransportado)}
                  </div>
                </div>
                <div className="pt-2 border-t border-slate-800 flex items-center justify-between text-xs">
                  <span className="text-rose-400 font-medium">
                    {distKpis.atrasosEntrega} ocorrências de prazo
                  </span>
                  <span className="text-slate-300">
                    Transit time {formatNumber(distKpis.leadTimeMedio, 1)}d
                  </span>
                </div>
              </div>
            </div>

            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              <div className="rounded-2xl border border-slate-800 bg-slate-900/70 p-5 space-y-4">
                <div className="flex items-center justify-between">
                  <h3 className="text-sm font-semibold text-white flex items-center gap-2">
                    <AlertTriangle className="h-4 w-4 text-rose-400" />
                    Riscos Imediatos de Ruptura (Cobertura &lt; 20 dias)
                  </h3>
                  <button
                    onClick={() => {
                      setStockStatusFilter("CRITICO");
                      setActiveTab("estoque");
                    }}
                    className="text-xs text-emerald-400 hover:underline cursor-pointer"
                  >
                    Ver todos no Estoque →
                  </button>
                </div>
                <div className="space-y-2.5">
                  {enrichedStock
                    .filter((i) => i.statusCobertura === "CRITICO")
                    .sort((a, b) => a.coberturaDias - b.coberturaDias)
                    .slice(0, 5)
                    .map((item) => (
                      <div
                        key={item.sku}
                        className="flex items-center justify-between rounded-xl bg-slate-950/70 border border-slate-800/80 px-3.5 py-2.5 text-xs"
                      >
                        <div>
                          <div className="font-semibold text-slate-100">
                            {item.sku} — {item.descricao}
                          </div>
                          <div className="text-slate-400 mt-0.5">
                            Classe {item.classeAbc} • Saldo: {item.saldo} un • Sugestão compra:{" "}
                            <span className="text-emerald-300 font-medium">
                              {item.sugestaoCompra} un
                            </span>
                          </div>
                        </div>
                        <span className="px-2.5 py-1 rounded-full font-semibold bg-rose-500/15 text-rose-300 border border-rose-500/30">
                          {formatNumber(item.coberturaDias, 1)}d
                        </span>
                      </div>
                    ))}
                </div>
              </div>

              <div className="rounded-2xl border border-slate-800 bg-slate-900/70 p-5 space-y-4">
                <div className="flex items-center justify-between">
                  <h3 className="text-sm font-semibold text-white flex items-center gap-2">
                    <TrendingUp className="h-4 w-4 text-amber-400" />
                    Capital Imobilizado em Excesso (&gt; 60 dias)
                  </h3>
                  <span className="text-xs font-semibold text-amber-300">
                    {formatCurrency(stockKpis.valorExcesso)}
                  </span>
                </div>
                <div className="space-y-2.5">
                  {enrichedStock
                    .filter((i) => i.statusCobertura === "EXCESSO")
                    .sort((a, b) => b.valorEstoque - a.valorEstoque)
                    .slice(0, 5)
                    .map((item) => (
                      <div
                        key={item.sku}
                        className="flex items-center justify-between rounded-xl bg-slate-950/70 border border-slate-800/80 px-3.5 py-2.5 text-xs"
                      >
                        <div>
                          <div className="font-semibold text-slate-100">
                            {item.sku} — {item.descricao}
                          </div>
                          <div className="text-slate-400 mt-0.5">
                            Valor imobilizado:{" "}
                            <span className="text-slate-200 font-medium">
                              {formatCurrency(item.valorEstoque)}
                            </span>
                          </div>
                        </div>
                        <span className="px-2.5 py-1 rounded-full font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30">
                          {formatNumber(item.coberturaDias, 1)}d
                        </span>
                      </div>
                    ))}
                </div>
              </div>
            </div>
          </div>
        )}

        {activeTab === "estoque" && (
          <div className="space-y-5">
            <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-3">
              <div>
                <h2 className="text-lg font-semibold text-white">
                  Cobertura de Estoque, Curva ABC & Ponto de Pedido
                </h2>
                <p className="text-xs text-slate-400">{stockSourceLabel}</p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  onClick={() => stockFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium bg-emerald-600 hover:bg-emerald-500 text-white cursor-pointer"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Importar Planilha (.csv / .xlsx)
                </button>
                <button
                  onClick={handleExportStockCsv}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-100 border border-slate-700 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" />
                  Exportar CSV (.csv)
                </button>
              </div>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Valor Total em Estoque</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatCurrency(stockKpis.valorTotal)}
                </div>
                <div className="text-[11px] text-slate-400 mt-1">{stockKpis.totalSkus} SKUs</div>
              </div>
              <div className="rounded-xl border border-rose-500/30 bg-rose-950/20 p-4">
                <div className="text-xs text-rose-300">Crítico (&lt; 20 dias)</div>
                <div className="text-xl font-bold text-rose-400 mt-1">
                  {stockKpis.criticosCount} SKUs
                </div>
                <div className="text-[11px] text-rose-200/70 mt-1">Ação imediata de reposição</div>
              </div>
              <div className="rounded-xl border border-emerald-500/30 bg-emerald-950/20 p-4">
                <div className="text-xs text-emerald-300">Saudável (20 a 60 dias)</div>
                <div className="text-xl font-bold text-emerald-400 mt-1">
                  {stockKpis.saudaveisCount} SKUs
                </div>
                <div className="text-[11px] text-emerald-200/70 mt-1">Faixa meta operacional</div>
              </div>
              <div className="rounded-xl border border-amber-500/30 bg-amber-950/20 p-4">
                <div className="text-xs text-amber-300">Excesso (&gt; 60 dias)</div>
                <div className="text-xl font-bold text-amber-400 mt-1">
                  {stockKpis.excessosCount} SKUs
                </div>
                <div className="text-[11px] text-amber-200/80 mt-1">
                  {formatCurrency(stockKpis.valorExcesso)} imobilizados
                </div>
              </div>
            </div>

            <div className="rounded-xl border border-slate-800 bg-slate-900/90 p-3.5 flex flex-col lg:flex-row gap-3 justify-between">
              <div className="relative flex-1">
                <Search className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={stockSearch}
                  onChange={(e) => setStockSearch(e.target.value)}
                  placeholder="Filtrar por SKU ou descrição técnica..."
                  className="w-full pl-9 pr-3 py-1.5 rounded-lg bg-slate-950 border border-slate-800 text-xs text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-emerald-500"
                />
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <span className="text-xs text-slate-400 inline-flex items-center gap-1">
                  <Filter className="h-3.5 w-3.5" /> Status:
                </span>
                {(["TODOS", "CRITICO", "SAUDAVEL", "EXCESSO"] as StockStatusFilter[]).map((st) => (
                  <button
                    key={st}
                    onClick={() => setStockStatusFilter(st)}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium cursor-pointer ${
                      stockStatusFilter === st
                        ? "bg-emerald-600 text-white"
                        : "bg-slate-800 text-slate-300 hover:bg-slate-700"
                    }`}
                  >
                    {st === "TODOS"
                      ? "Todos"
                      : st === "CRITICO"
                      ? "Crítico (<20d)"
                      : st === "SAUDAVEL"
                      ? "Saudável (20-60d)"
                      : "Excesso (>60d)"}
                  </button>
                ))}

                <span className="text-xs text-slate-400 ml-2">ABC:</span>
                {(["TODOS", "A", "B", "C"] as AbcFilter[]).map((abc) => (
                  <button
                    key={abc}
                    onClick={() => setStockAbcFilter(abc)}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium cursor-pointer ${
                      stockAbcFilter === abc
                        ? "bg-sky-600 text-white"
                        : "bg-slate-800 text-slate-300 hover:bg-slate-700"
                    }`}
                  >
                    {abc}
                  </button>
                ))}

                <button
                  onClick={() => setStockSortBy(stockSortBy === "valor" ? "cobertura" : "valor")}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs bg-slate-800 text-slate-200 border border-slate-700 cursor-pointer ml-1"
                >
                  <ArrowUpDown className="h-3 w-3" />
                  Ordenar: {stockSortBy === "valor" ? "Valor R$" : "Menor Cobertura"}
                </button>
              </div>
            </div>

            <div className="rounded-2xl border border-slate-800 bg-slate-900/70 overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-800 bg-slate-900 text-slate-400 uppercase text-[11px]">
                      <th className="py-3 px-4">SKU</th>
                      <th className="py-3 px-4">Descrição</th>
                      <th className="py-3 px-3 text-center">ABC</th>
                      <th className="py-3 px-3 text-right">Saldo</th>
                      <th className="py-3 px-3 text-right">Demanda/Dia</th>
                      <th className="py-3 px-3 text-right">Cobertura</th>
                      <th className="py-3 px-3 text-center">Status</th>
                      <th className="py-3 px-3 text-right">Ponto Pedido</th>
                      <th className="py-3 px-3 text-right">Sugestão Compra</th>
                      <th className="py-3 px-4 text-right">Valor Estoque</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/70">
                    {filteredStock.map((item) => (
                      <tr key={item.sku} className="hover:bg-slate-800/40">
                        <td className="py-2.5 px-4 font-mono font-semibold text-slate-200">
                          {item.sku}
                        </td>
                        <td className="py-2.5 px-4 text-slate-200">{item.descricao}</td>
                        <td className="py-2.5 px-3 text-center">
                          <span
                            className={`px-2 py-0.5 rounded font-bold ${
                              item.classeAbc === "A"
                                ? "bg-emerald-500/20 text-emerald-300"
                                : item.classeAbc === "B"
                                ? "bg-sky-500/20 text-sky-300"
                                : "bg-slate-700 text-slate-300"
                            }`}
                          >
                            {item.classeAbc}
                          </span>
                        </td>
                        <td className="py-2.5 px-3 text-right font-medium text-slate-200">
                          {item.saldo.toLocaleString("pt-BR")}
                        </td>
                        <td className="py-2.5 px-3 text-right text-slate-300">
                          {formatNumber(item.demanda_media_dia, 1)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-semibold text-white">
                          {formatNumber(item.coberturaDias, 1)}d
                        </td>
                        <td className="py-2.5 px-3 text-center">
                          <span
                            className={`px-2 py-0.5 rounded-full text-[11px] font-semibold ${
                              item.statusCobertura === "CRITICO"
                                ? "bg-rose-500/15 text-rose-300 border border-rose-500/30"
                                : item.statusCobertura === "SAUDAVEL"
                                ? "bg-emerald-500/15 text-emerald-300 border border-emerald-500/30"
                                : "bg-amber-500/15 text-amber-300 border border-amber-500/30"
                            }`}
                          >
                            {item.statusCobertura === "CRITICO"
                              ? "Crítico"
                              : item.statusCobertura === "SAUDAVEL"
                              ? "Saudável"
                              : "Excesso"}
                          </span>
                        </td>
                        <td className="py-2.5 px-3 text-right text-slate-300">
                          {item.pontoPedido.toLocaleString("pt-BR")}
                        </td>
                        <td className="py-2.5 px-3 text-right font-semibold text-emerald-300">
                          {item.sugestaoCompra > 0
                            ? `${item.sugestaoCompra.toLocaleString("pt-BR")} un`
                            : "—"}
                        </td>
                        <td className="py-2.5 px-4 text-right font-semibold text-white">
                          {formatCurrency(item.valorEstoque)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {activeTab === "suprimentos" && (
          <div className="space-y-5">
            <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-3">
              <div>
                <h2 className="text-lg font-semibold text-white">
                  Carteira de Suprimentos, Follow-Up de POs & Lead Time
                </h2>
                <p className="text-xs text-slate-400">{suppliesSourceLabel}</p>
              </div>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  onClick={() => suppliesFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium bg-sky-600 hover:bg-sky-500 text-white cursor-pointer"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Importar Pedidos (.csv / .xlsx)
                </button>
                <button
                  onClick={handleExportSuppliesCsv}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-100 border border-slate-700 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" />
                  Exportar CSV (.csv)
                </button>
              </div>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Carteira em Aberto</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatCurrency(supplyKpis.valorTotalAberto)}
                </div>
                <div className="text-[11px] text-slate-400 mt-1">
                  {supplyKpis.totalPos} ordens de compra ativas
                </div>
              </div>
              <div className="rounded-xl border border-rose-500/30 bg-rose-950/20 p-4">
                <div className="text-xs text-rose-300">Pedidos em Atraso</div>
                <div className="text-xl font-bold text-rose-400 mt-1">
                  {supplyKpis.atrasadosCount} POs
                </div>
                <div className="text-[11px] text-rose-200/70 mt-1">Cobrança crítica de entrega</div>
              </div>
              <div className="rounded-xl border border-sky-500/30 bg-sky-950/20 p-4">
                <div className="text-xs text-sky-300">Prioridade: Repor Agora</div>
                <div className="text-xl font-bold text-sky-400 mt-1">
                  {supplyKpis.reporAgoraCount} itens
                </div>
                <div className="text-[11px] text-sky-200/70 mt-1">
                  Cruzamento com cobertura &lt; 20d
                </div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Lead Time Médio</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatNumber(supplyKpis.leadTimeMedio, 1)} dias
                </div>
                <div className="text-[11px] text-slate-400 mt-1">Tempo médio de atendimento</div>
              </div>
            </div>

            <div className="rounded-xl border border-slate-800 bg-slate-900/90 p-3.5 flex flex-col md:flex-row gap-3 justify-between">
              <div className="relative flex-1">
                <Search className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={supplySearch}
                  onChange={(e) => setSupplySearch(e.target.value)}
                  placeholder="Buscar por PO, SKU ou descrição..."
                  className="w-full pl-9 pr-3 py-1.5 rounded-lg bg-slate-950 border border-slate-800 text-xs text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-sky-500"
                />
              </div>
              <div className="flex flex-wrap items-center gap-2">
                {(
                  [
                    { id: "TODOS", label: "Todos os Pedidos" },
                    { id: "REPOR_AGORA", label: "Repor Agora" },
                    { id: "ATRASADO", label: "Em Atraso" },
                    { id: "NO_PRAZO", label: "No Prazo" },
                  ] as { id: SupplyFilter; label: string }[]
                ).map((btn) => (
                  <button
                    key={btn.id}
                    onClick={() => setSupplyFilter(btn.id)}
                    className={`px-3 py-1 rounded-md text-xs font-medium cursor-pointer ${
                      supplyFilter === btn.id
                        ? "bg-sky-600 text-white"
                        : "bg-slate-800 text-slate-300 hover:bg-slate-700"
                    }`}
                  >
                    {btn.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="rounded-2xl border border-slate-800 bg-slate-900/70 overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-800 bg-slate-900 text-slate-400 uppercase text-[11px]">
                      <th className="py-3 px-4">PO</th>
                      <th className="py-3 px-4">SKU</th>
                      <th className="py-3 px-4">Descrição</th>
                      <th className="py-3 px-3 text-center">ABC</th>
                      <th className="py-3 px-3 text-right">Qtd Aberta</th>
                      <th className="py-3 px-3 text-right">Lead Time</th>
                      <th className="py-3 px-3 text-right">Atraso</th>
                      <th className="py-3 px-3 text-center">Ação</th>
                      <th className="py-3 px-4 text-right">Valor em Aberto</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/70">
                    {filteredSupplies.map((po) => (
                      <tr key={po.po_id} className="hover:bg-slate-800/40">
                        <td className="py-2.5 px-4 font-mono font-semibold text-sky-300">
                          {po.po_id}
                        </td>
                        <td className="py-2.5 px-4 font-mono text-slate-200">{po.sku}</td>
                        <td className="py-2.5 px-4 text-slate-200">{po.descricao}</td>
                        <td className="py-2.5 px-3 text-center font-bold text-slate-200">
                          {po.classe_abc}
                        </td>
                        <td className="py-2.5 px-3 text-right text-slate-200">
                          {po.qtd_aberta.toLocaleString("pt-BR")}
                        </td>
                        <td className="py-2.5 px-3 text-right text-slate-300">
                          {po.lead_time_dias}d
                        </td>
                        <td className="py-2.5 px-3 text-right">
                          {po.atraso_dias > 0 ? (
                            <span className="text-rose-400 font-semibold">+{po.atraso_dias}d</span>
                          ) : (
                            <span className="text-emerald-400">0d</span>
                          )}
                        </td>
                        <td className="py-2.5 px-3 text-center">
                          {po.reporAgora ? (
                            <span className="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-rose-500/15 text-rose-300 border border-rose-500/30">
                              Repor Agora
                            </span>
                          ) : (
                            <span className="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-500/15 text-emerald-300 border border-emerald-500/30">
                              Regular
                            </span>
                          )}
                        </td>
                        <td className="py-2.5 px-4 text-right font-semibold text-white">
                          {formatCurrency(po.valorAberto)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {activeTab === "pcp" && (
          <div className="space-y-5">
            <div>
              <h2 className="text-lg font-semibold text-white">
                PCP — Programação Mestre (MPS), Carga de Linha & Gargalos
              </h2>
              <p className="text-xs text-slate-400">
                Monitoramento de aderência ao plano semanal, ocupação de capacidade e prioridades ABC
              </p>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-xl border border-violet-500/30 bg-violet-950/20 p-4">
                <div className="text-xs text-violet-300">Aderência ao Plano (MPS)</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatNumber(pcpKpis.aderenciaPlano, 1)}%
                </div>
                <div className="text-[11px] text-violet-200/70 mt-1">Meta executiva: ≥ 92,0%</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Ocupação de Capacidade</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatNumber(pcpKpis.ocupacaoMedia, 1)}%
                </div>
                <div className="text-[11px] text-slate-400 mt-1">Horas alocadas vs. disponíveis</div>
              </div>
              <div className="rounded-xl border border-amber-500/30 bg-amber-950/20 p-4">
                <div className="text-xs text-amber-300">Linhas em Sobrecarga</div>
                <div className="text-xl font-bold text-amber-400 mt-1">
                  {pcpKpis.gargalosCount} linhas
                </div>
                <div className="text-[11px] text-amber-200/80 mt-1">Ocupação acima de 100%</div>
              </div>
              <div className="rounded-xl border border-rose-500/30 bg-rose-950/20 p-4">
                <div className="text-xs text-rose-300">OPs com Desvio de Prazo</div>
                <div className="text-xl font-bold text-rose-400 mt-1">
                  {pcpKpis.ordensAtraso} ordens
                </div>
                <div className="text-[11px] text-rose-200/70 mt-1">Requer sequenciamento</div>
              </div>
            </div>

            <div className="rounded-2xl border border-slate-800 bg-slate-900/70 overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-800 bg-slate-900 text-slate-400 uppercase text-[11px]">
                      <th className="py-3 px-4">Ordem (OP)</th>
                      <th className="py-3 px-4">Célula / Linha Produtiva</th>
                      <th className="py-3 px-4">Produto</th>
                      <th className="py-3 px-3 text-center">ABC</th>
                      <th className="py-3 px-3 text-right">Planejado</th>
                      <th className="py-3 px-3 text-right">Realizado</th>
                      <th className="py-3 px-3 text-right">Ocupação Linha</th>
                      <th className="py-3 px-4 text-center">Status Gargalo</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/70">
                    {INITIAL_PCP_DATA.map((op) => {
                      const ocupacao = (op.horasAlocadas / op.capacidadeHoras) * 100;
                      const sobrecarga = ocupacao > 100;
                      return (
                        <tr key={op.opId} className="hover:bg-slate-800/40">
                          <td className="py-2.5 px-4 font-mono font-semibold text-violet-300">
                            {op.opId}
                          </td>
                          <td className="py-2.5 px-4 text-slate-200">{op.linha}</td>
                          <td className="py-2.5 px-4 text-slate-200">
                            <span className="font-mono text-slate-400 mr-1.5">{op.sku}</span>
                            {op.descricao}
                          </td>
                          <td className="py-2.5 px-3 text-center font-bold text-slate-200">
                            {op.classeAbc}
                          </td>
                          <td className="py-2.5 px-3 text-right text-slate-200">
                            {op.qtdPlanejada} un
                          </td>
                          <td className="py-2.5 px-3 text-right text-slate-200">
                            {op.qtdRealizada} un
                          </td>
                          <td className="py-2.5 px-3 text-right font-semibold text-white">
                            {formatNumber(ocupacao, 1)}%
                          </td>
                          <td className="py-2.5 px-4 text-center">
                            {sobrecarga ? (
                              <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30">
                                Gargalo (+{op.atrasoHoras}h)
                              </span>
                            ) : (
                              <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-500/15 text-emerald-300 border border-emerald-500/30">
                                Balanceada
                              </span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {activeTab === "distribuicao" && (
          <div className="space-y-5">
            <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div>
                <h2 className="text-lg font-semibold text-white">
                  Distribuição & Transporte — OTIF, SLA de Entrega e Transit Time
                </h2>
                <p className="text-xs text-slate-400">
                  Performance de expedição, nível de serviço ao cliente e monitoramento de rotas
                </p>
              </div>
              <div className="flex items-center gap-2">
                <span className="text-xs text-slate-400">UF Destino:</span>
                {["TODOS", "SP", "RJ", "MG", "ES", "PR", "SC", "BA"].map((uf) => (
                  <button
                    key={uf}
                    onClick={() => setDistUfFilter(uf)}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium cursor-pointer ${
                      distUfFilter === uf
                        ? "bg-amber-600 text-white"
                        : "bg-slate-800 text-slate-300 hover:bg-slate-700"
                    }`}
                  >
                    {uf}
                  </button>
                ))}
              </div>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-xl border border-emerald-500/30 bg-emerald-950/20 p-4">
                <div className="text-xs text-emerald-300">OTIF (On-Time In-Full)</div>
                <div className="text-xl font-bold text-emerald-400 mt-1">
                  {formatNumber(distKpis.otifPct, 1)}%
                </div>
                <div className="text-[11px] text-emerald-200/70 mt-1">
                  Entregas no prazo e completas
                </div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Valor Expedido</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatCurrency(distKpis.valorTransportado)}
                </div>
                <div className="text-[11px] text-slate-400 mt-1">
                  {distKpis.totalEmbarques} embarques monitorados
                </div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Transit Time Médio</div>
                <div className="text-xl font-bold text-white mt-1 flex items-center gap-1.5">
                  <Clock className="h-4 w-4 text-amber-400" />
                  {formatNumber(distKpis.leadTimeMedio, 1)} dias
                </div>
                <div className="text-[11px] text-slate-400 mt-1">Média ponderada por rota</div>
              </div>
              <div className="rounded-xl border border-rose-500/30 bg-rose-950/20 p-4">
                <div className="text-xs text-rose-300">Ocorrências de Prazo</div>
                <div className="text-xl font-bold text-rose-400 mt-1">
                  {distKpis.atrasosEntrega} embarques
                </div>
                <div className="text-[11px] text-rose-200/70 mt-1">Tratativa com transportador</div>
              </div>
            </div>

            <div className="rounded-2xl border border-slate-800 bg-slate-900/70 overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-800 bg-slate-900 text-slate-400 uppercase text-[11px]">
                      <th className="py-3 px-4">Embarque</th>
                      <th className="py-3 px-4">Pedido</th>
                      <th className="py-3 px-3 text-center">UF</th>
                      <th className="py-3 px-4">Transportadora</th>
                      <th className="py-3 px-3 text-right">SLA Acordado</th>
                      <th className="py-3 px-3 text-right">Realizado</th>
                      <th className="py-3 px-3 text-center">Status OTIF</th>
                      <th className="py-3 px-4 text-right">Valor Carga</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/70">
                    {filteredDistribution.map((emb) => {
                      const otifOk = emb.noPrazo && emb.completo;
                      return (
                        <tr key={emb.embarqueId} className="hover:bg-slate-800/40">
                          <td className="py-2.5 px-4 font-mono font-semibold text-amber-300">
                            {emb.embarqueId}
                          </td>
                          <td className="py-2.5 px-4 font-mono text-slate-300">{emb.pedidoId}</td>
                          <td className="py-2.5 px-3 text-center font-semibold text-slate-200">
                            {emb.ufDestino}
                          </td>
                          <td className="py-2.5 px-4 text-slate-200">{emb.transportadora}</td>
                          <td className="py-2.5 px-3 text-right text-slate-300">
                            {emb.prazoAcordadoDias}d
                          </td>
                          <td className="py-2.5 px-3 text-right font-semibold text-white">
                            {emb.leadTimeRealDias}d
                          </td>
                          <td className="py-2.5 px-3 text-center">
                            {otifOk ? (
                              <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-500/15 text-emerald-300 border border-emerald-500/30">
                                OTIF 100%
                              </span>
                            ) : !emb.noPrazo ? (
                              <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-rose-500/15 text-rose-300 border border-rose-500/30">
                                Fora do Prazo
                              </span>
                            ) : (
                              <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-amber-500/15 text-amber-300 border border-amber-500/30">
                                Entrega Parcial
                              </span>
                            )}
                          </td>
                          <td className="py-2.5 px-4 text-right font-semibold text-white">
                            {formatCurrency(emb.valorCarga)}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}
      </main>
    </div>
  );
}

export default App;
