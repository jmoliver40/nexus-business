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

interface PcpOrderRow {
  opId: string;
  linha: string;
  sku: string;
  descricao: string;
  qtdPlanejada: number;
  qtdRealizada: number;
  capacidadeHoras: number;
  horasAlocadas: number;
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
}

const STORAGE_KEYS = {
  stock: "nexus_business_stock_v1",
  stockMeta: "nexus_business_stock_meta_v1",
  supplies: "nexus_business_supplies_v1",
  suppliesMeta: "nexus_business_supplies_meta_v1",
  pcp: "nexus_business_pcp_v1",
  pcpMeta: "nexus_business_pcp_meta_v1",
  dist: "nexus_business_dist_v1",
  distMeta: "nexus_business_dist_meta_v1",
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
  { opId: "OP-901", linha: "Linha 01 - Montagem Eletromecanica", sku: "SKU-1001", descricao: "Motor Redutor Industrial 5CV", qtdPlanejada: 40, qtdRealizada: 38, capacidadeHoras: 160, horasAlocadas: 154, atrasoHoras: 0, classeAbc: "A" },
  { opId: "OP-902", linha: "Linha 02 - Automacao e Drive", sku: "SKU-1002", descricao: "Inversor de Frequência 10A Trifásico", qtdPlanejada: 55, qtdRealizada: 49, capacidadeHoras: 160, horasAlocadas: 172, atrasoHoras: 6, classeAbc: "A" },
  { opId: "OP-903", linha: "Linha 03 - Sensores e Instrumentacao", sku: "SKU-1003", descricao: "Sensor Indutivo Alta Precisão M18", qtdPlanejada: 220, qtdRealizada: 215, capacidadeHoras: 160, horasAlocadas: 148, atrasoHoras: 0, classeAbc: "A" },
  { opId: "OP-904", linha: "Linha 04 - Hidraulica Pesada", sku: "SKU-1004", descricao: "Válvula Proporcional Hidráulica 3/4", qtdPlanejada: 25, qtdRealizada: 20, capacidadeHoras: 140, horasAlocadas: 152, atrasoHoras: 8, classeAbc: "A" },
  { opId: "OP-905", linha: "Linha 01 - Montagem Eletromecanica", sku: "SKU-1006", descricao: "Controlador Lógico Programável CLP-24", qtdPlanejada: 18, qtdRealizada: 18, capacidadeHoras: 120, horasAlocadas: 108, atrasoHoras: 0, classeAbc: "B" },
  { opId: "OP-906", linha: "Linha 02 - Automacao e Drive", sku: "SKU-1019", descricao: "Encoder Incremental 1024 Pulsos", qtdPlanejada: 30, qtdRealizada: 28, capacidadeHoras: 120, horasAlocadas: 114, atrasoHoras: 0, classeAbc: "B" },
];

const INITIAL_DISTRIBUTION_DATA: DistributionOrderRow[] = [
  { embarqueId: "EMB-4401", pedidoId: "PED-8812", ufDestino: "SP", transportadora: "Expresso Sudeste", valorCarga: 148200, prazoAcordadoDias: 2, leadTimeRealDias: 2, noPrazo: true, completo: true },
  { embarqueId: "EMB-4402", pedidoId: "PED-8815", ufDestino: "RJ", transportadora: "TransRio Log", valorCarga: 92400, prazoAcordadoDias: 1, leadTimeRealDias: 1, noPrazo: true, completo: true },
  { embarqueId: "EMB-4403", pedidoId: "PED-8819", ufDestino: "MG", transportadora: "Rodoviario Minas", valorCarga: 116800, prazoAcordadoDias: 3, leadTimeRealDias: 4, noPrazo: false, completo: true },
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
  const cleaned = String(raw).replace(/R\$/gi, "").replace(/\s+/g, "").trim();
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

function parseBooleanFlag(raw: unknown): boolean {
  const val = String(raw ?? "")
    .trim()
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "");
  return ["sim", "s", "yes", "y", "true", "1", "ok"].includes(val);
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
      normalizedCells.includes("pedido") ||
      normalizedCells.includes("op_id") ||
      normalizedCells.includes("op") ||
      normalizedCells.includes("embarque_id") ||
      normalizedCells.includes("embarque")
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
    const atraso = Math.max(0, Math.round(parsePtBrNumber(raw.atraso_dias ?? raw.atraso ?? 0)));
    const rawAbc = String(raw.classe_abc ?? raw.abc ?? raw.curva_abc ?? "B")
      .trim()
      .toUpperCase();
    const classeAbc: "A" | "B" | "C" =
      rawAbc === "A" || rawAbc === "B" ||
