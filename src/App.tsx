import React, { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import {
  ArrowRight,
  ArrowUpDown,
  BarChart3,
  CheckCircle2,
  Clock,
  Download,
  Factory,
  Layers,
  Package,
  RefreshCw,
  Search,
  ShoppingCart,
  Truck,
  Upload,
} from "lucide-react";

type TabId = "executiva" | "estoque" | "suprimentos" | "pcp" | "distribuicao";
type StockStatusFilter = "TODOS" | "CRITICO" | "SAUDAVEL" | "EXCESSO";
type AbcFilter = "TODOS" | "A" | "B" | "C";
type SupplyFilter = "TODOS" | "REPOR_AGORA" | "ATRASADO" | "NO_PRAZO";
type ActionAreaFilter = "TODAS" | "ESTOQUE" | "SUPRIMENTOS" | "PCP" | "DISTRIBUICAO";

interface StockInputRow {
  sku: string;
  descricao: string;
  saldo: number;
  demanda_media_dia: number;
  custo_unit: number;
  valor_total?: number;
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

interface ActionPlanItem {
  id: string;
  area: "ESTOQUE" | "SUPRIMENTOS" | "PCP" | "DISTRIBUICAO";
  areaLabel: string;
  prioridade: "ALTA" | "MEDIA" | "BAIXA";
  titulo: string;
  detalhe: string;
  impacto: string;
  targetTab: TabId;
}

const SHEET_CSV_URLS = {
  stock:
    "https://docs.google.com/spreadsheets/d/e/2PACX-1vSlHfl_GWyz6wLmycuBg-esLjViJx2TzdmwcFy7MzukkPxhWYgE_n7abjwnje2t_MYvkmKBRfOIqfJq/pub?gid=705895531&single=true&output=csv",
  dist:
    "https://docs.google.com/spreadsheets/d/e/2PACX-1vSlHfl_GWyz6wLmycuBg-esLjViJx2TzdmwcFy7MzukkPxhWYgE_n7abjwnje2t_MYvkmKBRfOIqfJq/pub?gid=1221242269&single=true&output=csv",
  pcp:
    "https://docs.google.com/spreadsheets/d/e/2PACX-1vSlHfl_GWyz6wLmycuBg-esLjViJx2TzdmwcFy7MzukkPxhWYgE_n7abjwnje2t_MYvkmKBRfOIqfJq/pub?gid=951752998&single=true&output=csv",
  supplies:
    "https://docs.google.com/spreadsheets/d/e/2PACX-1vSlHfl_GWyz6wLmycuBg-esLjViJx2TzdmwcFy7MzukkPxhWYgE_n7abjwnje2t_MYvkmKBRfOIqfJq/pub?gid=493587702&single=true&output=csv",
};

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
  { sku: "SKU-1014", descricao: "Filtro Coalescente Linha Ar Comprimido", saldo: 160, demanda_media_dia: 6.4, custo_unit: 285.0 },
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
  { po_id: "PO-2026-046", sku: "SKU-1014", descricao: "Filtro Coalescente Linha Ar Comprimido", qtd_aberta: 15, custo_unit: 285.0, lead_time_dias: 10, atraso_dias: 1, classe_abc: "B" },
  { po_id: "PO-2026-047", sku: "SKU-1028", descricao: "Válvula Solenoide 5/2 Vias 1/4", qtd_aberta: 12, custo_unit: 185.0, lead_time_dias: 9, atraso_dias: 0, classe_abc: "C" },
  { po_id: "PO-2026-048", sku: "SKU-1024", descricao: "Botoeira Emergência Dupla Blindada", qtd_aberta: 10, custo_unit: 82.0, lead_time_dias: 7, atraso_dias: 0, classe_abc: "C" },
];

const INITIAL_PCP_DATA: PcpOrderRow[] = [
  { opId: "OP-901", linha: "Linha 01 - Montagem Eletromecânica", sku: "SKU-1001", descricao: "Motor Redutor Industrial 5CV", qtdPlanejada: 40, qtdRealizada: 38, capacidadeHoras: 160, horasAlocadas: 154, atrasoHoras: 0, classeAbc: "A" },
  { opId: "OP-902", linha: "Linha 02 - Automação e Drive", sku: "SKU-1002", descricao: "Inversor de Frequência 10A Trifásico", qtdPlanejada: 55, qtdRealizada: 49, capacidadeHoras: 160, horasAlocadas: 172, atrasoHoras: 6, classeAbc: "A" },
  { opId: "OP-903", linha: "Linha 03 - Sensores e Instrumentação", sku: "SKU-1003", descricao: "Sensor Indutivo Alta Precisão M18", qtdPlanejada: 220, qtdRealizada: 215, capacidadeHoras: 160, horasAlocadas: 148, atrasoHoras: 0, classeAbc: "A" },
  { opId: "OP-904", linha: "Linha 04 - Hidráulica Pesada", sku: "SKU-1004", descricao: "Válvula Proporcional Hidráulica 3/4", qtdPlanejada: 25, qtdRealizada: 20, capacidadeHoras: 140, horasAlocadas: 152, atrasoHoras: 8, classeAbc: "A" },
  { opId: "OP-905", linha: "Linha 01 - Montagem Eletromecânica", sku: "SKU-1006", descricao: "Controlador Lógico Programável CLP-24", qtdPlanejada: 18, qtdRealizada: 18, capacidadeHoras: 120, horasAlocadas: 108, atrasoHoras: 0, classeAbc: "B" },
  { opId: "OP-906", linha: "Linha 02 - Automação e Drive", sku: "SKU-1019", descricao: "Encoder Incremental 1024 Pulsos", qtdPlanejada: 30, qtdRealizada: 28, capacidadeHoras: 120, horasAlocadas: 114, atrasoHoras: 0, classeAbc: "B" },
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
  let cleaned = String(raw).replace(/R\$/gi, "").replace(/\s+/g, "").trim();
  if (!cleaned || cleaned === "-") return 0;

  if (cleaned.startsWith("+")) cleaned = cleaned.slice(1);

  if (cleaned.includes(",") && cleaned.includes(".")) {
    const num = Number(cleaned.replace(/\./g, "").replace(",", "."));
    return Number.isFinite(num) ? num : 0;
  }

  if (cleaned.includes(",")) {
    const num = Number(cleaned.replace(",", "."));
    return Number.isFinite(num) ? num : 0;
  }

  // Só remove pontos como separador de milhar quando houver 2 ou mais pontos (ex.: 1.004.040)
  const dotCount = (cleaned.match(/\./g) || []).length;
  if (dotCount >= 2 && /^-?\d{1,3}(\.\d{3})+$/.test(cleaned)) {
    const num = Number(cleaned.replace(/\./g, ""));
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

function workbookToObjects(workbook: XLSX.WorkBook): Record<string, unknown>[] {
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
    const record: Record<string, unknown> = {};
    headers.forEach((h, idx) => {
      record[h] = row[idx] ?? "";
    });
    objects.push(record);
  }
  return objects;
}

function parseCsvTextToObjects(csvText: string): Record<string, unknown>[] {
  const cleanText = csvText.replace(/^\uFEFF/, "");
  const workbook = XLSX.read(cleanText, { type: "string" });
  return workbookToObjects(workbook);
}

async function readSpreadsheetObjects(file: File): Promise<Record<string, unknown>[]> {
  const buffer = await file.arrayBuffer();
  const isCsv = file.name.toLowerCase().endsWith(".csv");

  let workbook: XLSX.WorkBook;
  if (isCsv) {
    let text = new TextDecoder("utf-8").decode(buffer);
    if (text.includes("\uFFFD")) {
      text = new TextDecoder("iso-8859-1").decode(buffer);
    }
    workbook = XLSX.read(text, { type: "string" });
  } else {
    workbook = XLSX.read(buffer, { type: "array" });
  }

  return workbookToObjects(workbook);
}

function mapStockRows(rowsObj: Record<string, unknown>[]): ParseResult<StockInputRow> {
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
    const rawValorTotal =
      raw.valor_total ?? raw.vlr_total ?? raw.total_estoque ?? raw.valor_estoque;
    const temValorTotal =
      rawValorTotal !== undefined &&
      String(rawValorTotal).trim() !== "" &&
      String(rawValorTotal).trim() !== "-";
    const valorTotal = temValorTotal
      ? Math.max(0, parsePtBrNumber(rawValorTotal))
      : undefined;

    rows.push({
      sku,
      descricao: descricao || sku,
      saldo: Math.max(0, saldo),
      demanda_media_dia: Math.max(0, demanda),
      custo_unit: Math.max(0, custo),
      valor_total: valorTotal,
    });
  });

  return { rows, warnings };
}

function mapSuppliesRows(rowsObj: Record<string, unknown>[]): ParseResult<SupplyInputRow> {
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

function mapPcpRows(rowsObj: Record<string, unknown>[]): ParseResult<PcpOrderRow> {
  const rows: PcpOrderRow[] = [];
  const warnings: string[] = [];

  rowsObj.forEach((raw, idx) => {
    const opId = String(raw.op_id ?? raw.op ?? raw.ordem ?? `OP-${idx + 1}`).trim();
    const linha = String(raw.linha ?? raw.celula ?? raw.recurso ?? "Linha Principal").trim();
    const sku = String(raw.sku ?? raw.codigo ?? `SKU-OP-${idx + 1}`).trim();
    const descricao = String(raw.descricao ?? raw.produto ?? sku).trim();
    const qtdPlanejada = Math.max(0, parsePtBrNumber(raw.qtd_planejada ?? raw.planejado ?? raw.meta));
    const qtdRealizada = Math.max(0, parsePtBrNumber(raw.qtd_realizada ?? raw.realizado ?? raw.produzido));
    const capacidadeHoras = Math.max(
      1,
      parsePtBrNumber(raw.capacidade_horas ?? raw.capacidade ?? raw.horas_disponiveis ?? 160)
    );
    const horasAlocadas = Math.max(
      0,
      parsePtBrNumber(raw.horas_alocadas ?? raw.horas_usadas ?? raw.carga_horas)
    );
    const atrasoHoras = Math.max(0, parsePtBrNumber(raw.atraso_horas ?? raw.atraso ?? 0));
    const rawAbc = String(raw.classe_abc ?? raw.abc ?? "B").trim().toUpperCase();
    const classeAbc: "A" | "B" | "C" =
      rawAbc === "A" || rawAbc === "B" || rawAbc === "C" ? rawAbc : "B";

    rows.push({
      opId,
      linha,
      sku,
      descricao,
      qtdPlanejada,
      qtdRealizada,
      capacidadeHoras,
      horasAlocadas,
      atrasoHoras,
      classeAbc,
    });
  });

  if (rows.length === 0) warnings.push("Nenhuma ordem de produção encontrada na planilha.");
  return { rows, warnings };
}

function mapDistributionRows(
  rowsObj: Record<string, unknown>[]
): ParseResult<DistributionOrderRow> {
  const rows: DistributionOrderRow[] = [];
  const warnings: string[] = [];

  rowsObj.forEach((raw, idx) => {
    const embarqueId = String(
      raw.embarque_id ?? raw.embarque ?? raw.romaneio ?? `EMB-${idx + 1}`
    ).trim();
    const pedidoId = String(raw.pedido_id ?? raw.pedido ?? raw.nf ?? `PED-${idx + 1}`).trim();
    const ufDestino = String(raw.uf_destino ?? raw.uf ?? raw.estado ?? "SP")
      .trim()
      .toUpperCase()
      .slice(0, 2);
    const transportadora = String(
      raw.transportadora ?? raw.transp ?? raw.carrier ?? "Transportadora"
    ).trim();
    const valorCarga = Math.max(
      0,
      parsePtBrNumber(raw.valor_carga ?? raw.valor ?? raw.vlr_nf)
    );
    const prazoAcordadoDias = Math.max(
      0,
      Math.round(parsePtBrNumber(raw.prazo_acordado_dias ?? raw.sla_dias ?? raw.prazo ?? 2))
    );
    const leadTimeRealDias = Math.max(
      0,
      Math.round(
        parsePtBrNumber(raw.lead_time_real_dias ?? raw.transit_time ?? raw.realizado_dias ?? prazoAcordadoDias)
      )
    );
    const noPrazo =
      raw.no_prazo !== undefined && String(raw.no_prazo).trim() !== ""
        ? parseBooleanFlag(raw.no_prazo)
        : leadTimeRealDias <= prazoAcordadoDias;
    const completo =
      raw.completo !== undefined && String(raw.completo).trim() !== ""
        ? parseBooleanFlag(raw.completo)
        : true;

    rows.push({
      embarqueId,
      pedidoId,
      ufDestino: ufDestino || "SP",
      transportadora,
      valorCarga,
      prazoAcordadoDias,
      leadTimeRealDias,
      noPrazo,
      completo,
    });
  });

  if (rows.length === 0) warnings.push("Nenhum embarque encontrado na planilha de distribuição.");
  return { rows, warnings };
}

async function parseStockSpreadsheet(file: File): Promise<ParseResult<StockInputRow>> {
  const rowsObj = await readSpreadsheetObjects(file);
  return mapStockRows(rowsObj);
}

async function parseSuppliesSpreadsheet(file: File): Promise<ParseResult<SupplyInputRow>> {
  const rowsObj = await readSpreadsheetObjects(file);
  return mapSuppliesRows(rowsObj);
}

async function parsePcpSpreadsheet(file: File): Promise<ParseResult<PcpOrderRow>> {
  const rowsObj = await readSpreadsheetObjects(file);
  return mapPcpRows(rowsObj);
}

async function parseDistributionSpreadsheet(
  file: File
): Promise<ParseResult<DistributionOrderRow>> {
  const rowsObj = await readSpreadsheetObjects(file);
  return mapDistributionRows(rowsObj);
}

async function fetchCsvObjects(url: string): Promise<Record<string, unknown>[]> {
  if (!url.trim()) return [];
  const sep = url.includes("?") ? "&" : "?";
  const cacheBustedUrl = `${url}${sep}_cb=${Date.now()}`;
  const response = await fetch(cacheBustedUrl, { cache: "no-store" });
  if (!response.ok) {
    throw new Error(`HTTP ${response.status}`);
  }
  const csvText = await response.text();
  return parseCsvTextToObjects(csvText);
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

function readLocalJson<T>(key: string, fallback: T[]): T[] {
  try {
    const saved = localStorage.getItem(key);
    if (saved) {
      const parsed = JSON.parse(saved);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch {
    // Fallback
  }
  return fallback;
}

export function App() {
  const [activeTab, setActiveTab] = useState<TabId>("executiva");

  const [stockData, setStockData] = useState<StockInputRow[]>(() =>
    readLocalJson(STORAGE_KEYS.stock, INITIAL_STOCK_DATA)
  );
  const [stockSourceLabel, setStockSourceLabel] = useState<string>(
    () => localStorage.getItem(STORAGE_KEYS.stockMeta) || "Base Inicial (30 SKUs)"
  );

  const [suppliesData, setSuppliesData] = useState<SupplyInputRow[]>(() =>
    readLocalJson(STORAGE_KEYS.supplies, INITIAL_SUPPLIES_DATA)
  );
  const [suppliesSourceLabel, setSuppliesSourceLabel] = useState<string>(
    () => localStorage.getItem(STORAGE_KEYS.suppliesMeta) || "Base Inicial (8 POs)"
  );

  const [pcpData, setPcpData] = useState<PcpOrderRow[]>(() =>
    readLocalJson(STORAGE_KEYS.pcp, INITIAL_PCP_DATA)
  );
  const [pcpSourceLabel, setPcpSourceLabel] = useState<string>(
    () => localStorage.getItem(STORAGE_KEYS.pcpMeta) || "Base Inicial (6 OPs)"
  );

  const [distData, setDistData] = useState<DistributionOrderRow[]>(() =>
    readLocalJson(STORAGE_KEYS.dist, INITIAL_DISTRIBUTION_DATA)
  );
  const [distSourceLabel, setDistSourceLabel] = useState<string>(
    () => localStorage.getItem(STORAGE_KEYS.distMeta) || "Base Inicial (8 Embarques)"
  );

  const [isSyncingSheets, setIsSyncingSheets] = useState<boolean>(false);
  const [importWarnings, setImportWarnings] = useState<string[]>([]);
  const [importSuccess, setImportSuccess] = useState<string>("");

  const [stockSearch, setStockSearch] = useState("");
  const [stockStatusFilter, setStockStatusFilter] = useState<StockStatusFilter>("TODOS");
  const [stockAbcFilter, setStockAbcFilter] = useState<AbcFilter>("TODOS");
  const [stockSortBy, setStockSortBy] = useState<"valor" | "cobertura">("valor");

  const [supplySearch, setSupplySearch] = useState("");
  const [supplyFilter, setSupplyFilter] = useState<SupplyFilter>("TODOS");

  const [distUfFilter, setDistUfFilter] = useState<string>("TODOS");
  const [actionAreaFilter, setActionAreaFilter] = useState<ActionAreaFilter>("TODAS");

  const stockFileInputRef = useRef<HTMLInputElement | null>(null);
  const suppliesFileInputRef = useRef<HTMLInputElement | null>(null);
  const pcpFileInputRef = useRef<HTMLInputElement | null>(null);
  const distFileInputRef = useRef<HTMLInputElement | null>(null);

  const syncFromGoogleSheets = async (showFeedback = false) => {
    setIsSyncingSheets(true);
    const syncWarnings: string[] = [];
    let updatedCount = 0;

    try {
      if (SHEET_CSV_URLS.stock.trim()) {
        try {
          const rawStock = await fetchCsvObjects(SHEET_CSV_URLS.stock);
          const parsedStock = mapStockRows(rawStock);
          if (parsedStock.rows.length > 0) {
            setStockData(parsedStock.rows);
            setStockSourceLabel(`Google Sheets (${parsedStock.rows.length} SKUs)`);
            updatedCount++;
          }
          if (parsedStock.warnings.length > 0) {
            syncWarnings.push(...parsedStock.warnings.map((w) => `[Estoque] ${w}`));
          }
        } catch (err) {
          syncWarnings.push(
            `[Estoque] Falha ao ler Google Sheets (${err instanceof Error ? err.message : "erro"}).`
          );
        }
      }

      if (SHEET_CSV_URLS.supplies.trim()) {
        try {
          const rawSupplies = await fetchCsvObjects(SHEET_CSV_URLS.supplies);
          const parsedSupplies = mapSuppliesRows(rawSupplies);
          if (parsedSupplies.rows.length > 0) {
            setSuppliesData(parsedSupplies.rows);
            setSuppliesSourceLabel(`Google Sheets (${parsedSupplies.rows.length} POs)`);
            updatedCount++;
          }
          if (parsedSupplies.warnings.length > 0) {
            syncWarnings.push(...parsedSupplies.warnings.map((w) => `[Suprimentos] ${w}`));
          }
        } catch (err) {
          syncWarnings.push(
            `[Suprimentos] Falha ao ler Google Sheets (${err instanceof Error ? err.message : "erro"}).`
          );
        }
      }

      if (SHEET_CSV_URLS.pcp.trim()) {
        try {
          const rawPcp = await fetchCsvObjects(SHEET_CSV_URLS.pcp);
          const parsedPcp = mapPcpRows(rawPcp);
          if (parsedPcp.rows.length > 0) {
            setPcpData(parsedPcp.rows);
            setPcpSourceLabel(`Google Sheets (${parsedPcp.rows.length} OPs)`);
            updatedCount++;
          }
          if (parsedPcp.warnings.length > 0) {
            syncWarnings.push(...parsedPcp.warnings.map((w) => `[PCP] ${w}`));
          }
        } catch (err) {
          syncWarnings.push(
            `[PCP] Falha ao ler Google Sheets (${err instanceof Error ? err.message : "erro"}).`
          );
        }
      }

      if (SHEET_CSV_URLS.dist.trim()) {
        try {
          const rawDist = await fetchCsvObjects(SHEET_CSV_URLS.dist);
          const parsedDist = mapDistributionRows(rawDist);
          if (parsedDist.rows.length > 0) {
            setDistData(parsedDist.rows);
            setDistSourceLabel(`Google Sheets (${parsedDist.rows.length} Embarques)`);
            updatedCount++;
          }
          if (parsedDist.warnings.length > 0) {
            syncWarnings.push(...parsedDist.warnings.map((w) => `[Distribuição] ${w}`));
          }
        } catch (err) {
          syncWarnings.push(
            `[Distribuição] Falha ao ler Google Sheets (${err instanceof Error ? err.message : "erro"}).`
          );
        }
      }

      if (syncWarnings.length > 0) {
        setImportWarnings(syncWarnings);
      }
      if (showFeedback && updatedCount > 0) {
        setImportSuccess(`Dados sincronizados com o Google Sheets (${updatedCount} aba(s)).`);
      }
    } finally {
      setIsSyncingSheets(false);
    }
  };

  useEffect(() => {
    void syncFromGoogleSheets(false);
  }, []);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.stock, JSON.stringify(stockData));
      localStorage.setItem(STORAGE_KEYS.stockMeta, stockSourceLabel);
    } catch {
      // Ignora
    }
  }, [stockData, stockSourceLabel]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.supplies, JSON.stringify(suppliesData));
      localStorage.setItem(STORAGE_KEYS.suppliesMeta, suppliesSourceLabel);
    } catch {
      // Ignora
    }
  }, [suppliesData, suppliesSourceLabel]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.pcp, JSON.stringify(pcpData));
      localStorage.setItem(STORAGE_KEYS.pcpMeta, pcpSourceLabel);
    } catch {
      // Ignora
    }
  }, [pcpData, pcpSourceLabel]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEYS.dist, JSON.stringify(distData));
      localStorage.setItem(STORAGE_KEYS.distMeta, distSourceLabel);
    } catch {
      // Ignora
    }
  }, [distData, distSourceLabel]);

  const enrichedStock: EnrichedStockItem[] = useMemo(() => {
    const base = stockData.map((item) => {
      const valorEstoque =
        typeof item.valor_total === "number" && Number.isFinite(item.valor_total)
          ? item.valor_total
          : item.saldo * item.custo_unit;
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
      return {
        ...po,
        valorAberto,
        reporAgora,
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
    const totalPlanejado = pcpData.reduce((acc, i) => acc + i.qtdPlanejada, 0);
    const totalRealizado = pcpData.reduce((acc, i) => acc + i.qtdRealizada, 0);
    const aderenciaPlano = totalPlanejado > 0 ? (totalRealizado / totalPlanejado) * 100 : 0;

    const totalCap = pcpData.reduce((acc, i) => acc + i.capacidadeHoras, 0);
    const totalAloc = pcpData.reduce((acc, i) => acc + i.horasAlocadas, 0);
    const ocupacaoMedia = totalCap > 0 ? (totalAloc / totalCap) * 100 : 0;

    const gargalosCount = pcpData.filter((i) => i.horasAlocadas > i.capacidadeHoras).length;
    const ordensAtraso = pcpData.filter((i) => i.atrasoHoras > 0).length;

    return {
      aderenciaPlano,
      ocupacaoMedia,
      gargalosCount,
      ordensAtraso,
      totalOrdens: pcpData.length,
    };
  }, [pcpData]);

  const distKpis = useMemo(() => {
    const totalEmbarques = distData.length;
    const otifCount = distData.filter((i) => i.noPrazo && i.completo).length;
    const otifPct = totalEmbarques > 0 ? (otifCount / totalEmbarques) * 100 : 0;
    const valorTransportado = distData.reduce((acc, i) => acc + i.valorCarga, 0);
    const leadTimeMedio =
      totalEmbarques > 0
        ? distData.reduce((acc, i) => acc + i.leadTimeRealDias, 0) / totalEmbarques
        : 0;
    const atrasosEntrega = distData.filter((i) => !i.noPrazo).length;

    return {
      totalEmbarques,
      otifPct,
      valorTransportado,
      leadTimeMedio,
      atrasosEntrega,
    };
  }, [distData]);

  const stockActions: ActionPlanItem[] = useMemo(() => {
    const list: ActionPlanItem[] = [];
    const criticos = enrichedStock
      .filter((i) => i.statusCobertura === "CRITICO")
      .sort((a, b) => a.coberturaDias - b.coberturaDias);

    if (criticos.length > 0) {
      const sugestaoTotal = criticos.reduce((acc, i) => acc + i.sugestaoCompra, 0);
      const top = criticos
        .slice(0, 3)
        .map((i) => `${i.sku} (${formatNumber(i.coberturaDias, 1)}d)`)
        .join(", ");
      list.push({
        id: "st-critico",
        area: "ESTOQUE",
        areaLabel: "Cobertura e Inteligência de Estoque",
        prioridade: "ALTA",
        titulo: `Repor ${criticos.length} SKU(s) em risco crítico (< 20d)`,
        detalhe: `${top} • Compra sugerida: ${sugestaoTotal.toLocaleString("pt-BR")} un.`,
        impacto: "Evita ruptura",
        targetTab: "estoque",
      });
    }

    if (stockKpis.excessosCount > 0) {
      list.push({
        id: "st-excesso",
        area: "ESTOQUE",
        areaLabel: "Cobertura e Inteligência de Estoque",
        prioridade: "MEDIA",
        titulo: `Reduzir excesso em ${stockKpis.excessosCount} SKU(s) (> 60d)`,
        detalhe: `Capital imobilizado: ${formatCurrency(stockKpis.valorExcesso)}`,
        impacto: "Libera caixa",
        targetTab: "estoque",
      });
    }

    if (list.length === 0) {
      list.push({
        id: "st-ok",
        area: "ESTOQUE",
        areaLabel: "Cobertura e Inteligência de Estoque",
        prioridade: "BAIXA",
        titulo: "Cobertura de estoque dentro da meta (20d a 60d)",
        detalhe: "Sem risco imediato de ruptura ou excesso relevante",
        impacto: "Operação estável",
        targetTab: "estoque",
      });
    }

    return list;
  }, [enrichedStock, stockKpis]);

  const supplyActions: ActionPlanItem[] = useMemo(() => {
    const list: ActionPlanItem[] = [];
    const atrasados = enrichedSupplies.filter((p) => p.atraso_dias > 0);
    const reporAgora = enrichedSupplies.filter((p) => p.reporAgora);

    if (atrasados.length > 0) {
      const maiorAtraso = Math.max(...atrasados.map((p) => p.atraso_dias));
      const valorAtraso = atrasados.reduce((acc, p) => acc + p.valorAberto, 0);
      list.push({
        id: "sp-atraso",
        area: "SUPRIMENTOS",
        areaLabel: "Suprimentos e Procurement",
        prioridade: "ALTA",
        titulo: `Cobrar ${atrasados.length} PO(s) em atraso (até +${maiorAtraso}d)`,
        detalhe: `${atrasados
          .slice(0, 3)
          .map((p) => p.po_id)
          .join(", ")} • Carteira em atraso: ${formatCurrency(valorAtraso)}`,
        impacto: "Antecipa entrega",
        targetTab: "suprimentos",
      });
    }

    if (reporAgora.length > 0) {
      list.push({
        id: "sp-repor",
        area: "SUPRIMENTOS",
        areaLabel: "Suprimentos e Procurement",
        prioridade: "ALTA",
        titulo: `Priorizar ${reporAgora.length} item(ns) sinalizados para Repor Agora`,
        detalhe: `SKUs: ${reporAgora
          .slice(0, 4)
          .map((p) => p.sku)
          .join(", ")}`,
        impacto: "Evita falta na fábrica",
        targetTab: "suprimentos",
      });
    }

    if (list.length === 0) {
      list.push({
        id: "sp-ok",
        area: "SUPRIMENTOS",
        areaLabel: "Suprimentos e Procurement",
        prioridade: "BAIXA",
        titulo: "Carteira de compras em dia",
        detalhe: "Nenhum pedido com atraso ativo",
        impacto: "Abastecimento regular",
        targetTab: "suprimentos",
      });
    }

    return list;
  }, [enrichedSupplies]);

  const pcpActions: ActionPlanItem[] = useMemo(() => {
    const list: ActionPlanItem[] = [];
    const gargalos = pcpData.filter((op) => op.horasAlocadas > op.capacidadeHoras);
    const atrasadas = pcpData.filter((op) => op.atrasoHoras > 0);

    if (gargalos.length > 0) {
      list.push({
        id: "pcp-gargalo",
        area: "PCP",
        areaLabel: "Planejamento e Controle da Produção",
        prioridade: "ALTA",
        titulo: `Rebalancear ${gargalos.length} linha(s) acima de 100% de capacidade`,
        detalhe: gargalos
          .map((g) => `${g.linha} (${formatNumber((g.horasAlocadas / g.capacidadeHoras) * 100, 0)}%)`)
          .join(" • "),
        impacto: "Elimina gargalo",
        targetTab: "pcp",
      });
    }

    if (atrasadas.length > 0) {
      const totalHoras = atrasadas.reduce((acc, o) => acc + o.atrasoHoras, 0);
      list.push({
        id: "pcp-atraso",
        area: "PCP",
        areaLabel: "Planejamento e Controle da Produção",
        prioridade: "MEDIA",
        titulo: `Recuperar ${totalHoras}h de atraso em ${atrasadas.length} OP(s)`,
        detalhe: `Ordens: ${atrasadas.map((o) => `${o.opId} (+${o.atrasoHoras}h)`).join(", ")}`,
        impacto: "Eleva aderência",
        targetTab: "pcp",
      });
    }

    if (list.length === 0) {
      list.push({
        id: "pcp-ok",
        area: "PCP",
        areaLabel: "Planejamento e Controle da Produção",
        prioridade: "BAIXA",
        titulo: "Linhas balanceadas e dentro da capacidade",
        detalhe: `Aderência ao plano em ${formatNumber(pcpKpis.aderenciaPlano, 1)}%`,
        impacto: "Produção no ritmo",
        targetTab: "pcp",
      });
    }

    return list;
  }, [pcpData, pcpKpis.aderenciaPlano]);

  const distributionActions: ActionPlanItem[] = useMemo(() => {
    const list: ActionPlanItem[] = [];
    const foraPrazo = distData.filter((d) => !d.noPrazo);
    const incompletos = distData.filter((d) => !d.completo);

    if (foraPrazo.length > 0) {
      const valorAtraso = foraPrazo.reduce((acc, d) => acc + d.valorCarga, 0);
      list.push({
        id: "dist-prazo",
        area: "DISTRIBUICAO",
        areaLabel: "Distribuição e Performance Logística",
        prioridade: "ALTA",
        titulo: `Auditar ${foraPrazo.length} entrega(s) fora do prazo (${formatCurrency(valorAtraso)})`,
        detalhe: `Transportadoras: ${Array.from(new Set(foraPrazo.map((d) => d.transportadora))).join(", ")}`,
        impacto: `Eleva OTIF (atual ${formatNumber(distKpis.otifPct, 1)}%)`,
        targetTab: "distribuicao",
      });
    }

    if (incompletos.length > 0) {
      list.push({
        id: "dist-incompleto",
        area: "DISTRIBUICAO",
        areaLabel: "Distribuição e Performance Logística",
        prioridade: "MEDIA",
        titulo: `Resolver ${incompletos.length} embarque(s) com entrega parcial`,
        detalhe: `Pedidos: ${incompletos.map((d) => `${d.pedidoId} (${d.ufDestino})`).join(", ")}`,
        impacto: "Recupera In-Full",
        targetTab: "distribuicao",
      });
    }

    if (list.length === 0) {
      list.push({
        id: "dist-ok",
        area: "DISTRIBUICAO",
        areaLabel: "Distribuição e Performance Logística",
        prioridade: "BAIXA",
        titulo: "Entregas dentro do SLA e completude",
        detalhe: `OTIF em ${formatNumber(distKpis.otifPct, 1)}%`,
        impacto: "SLA atendido",
        targetTab: "distribuicao",
      });
    }

    return list;
  }, [distData, distKpis.otifPct]);

  const executiveActionPlan: ActionPlanItem[] = useMemo(() => {
    const all = [...stockActions, ...supplyActions, ...pcpActions, ...distributionActions];
    const rank = { ALTA: 0, MEDIA: 1, BAIXA: 2 };
    return all.sort((a, b) => rank[a.prioridade] - rank[b.prioridade]);
  }, [stockActions, supplyActions, pcpActions, distributionActions]);

  const filteredActionPlan = useMemo(() => {
    if (actionAreaFilter === "TODAS") return executiveActionPlan;
    return executiveActionPlan.filter((a) => a.area === actionAreaFilter);
  }, [executiveActionPlan, actionAreaFilter]);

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
    if (distUfFilter === "TODOS") return distData;
    return distData.filter((d) => d.ufDestino === distUfFilter);
  }, [distData, distUfFilter]);

  const handleStockUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportWarnings([]);
    setImportSuccess("");
    try {
      const result = await parseStockSpreadsheet(file);
      if (result.rows.length > 0) {
        setStockData(result.rows);
        setStockSourceLabel(`${file.name} (${result.rows.length} SKUs)`);
        setImportSuccess(`Estoque atualizado (${result.rows.length} SKUs).`);
      } else {
        setImportWarnings(["Nenhuma linha válida de estoque foi encontrada."]);
      }
      if (result.warnings.length > 0) setImportWarnings(result.warnings);
    } catch (err) {
      setImportWarnings([err instanceof Error ? err.message : "Erro ao ler planilha de estoque."]);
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
        setSuppliesSourceLabel(`${file.name} (${result.rows.length} POs)`);
        setImportSuccess(`Suprimentos atualizados (${result.rows.length} POs).`);
      } else {
        setImportWarnings(["Nenhuma ordem de compra válida foi encontrada."]);
      }
      if (result.warnings.length > 0) setImportWarnings(result.warnings);
    } catch (err) {
      setImportWarnings([err instanceof Error ? err.message : "Erro ao ler planilha de suprimentos."]);
    } finally {
      e.target.value = "";
    }
  };

  const handlePcpUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportWarnings([]);
    setImportSuccess("");
    try {
      const result = await parsePcpSpreadsheet(file);
      if (result.rows.length > 0) {
        setPcpData(result.rows);
        setPcpSourceLabel(`${file.name} (${result.rows.length} OPs)`);
        setImportSuccess(`PCP atualizado (${result.rows.length} OPs).`);
      } else {
        setImportWarnings(["Nenhuma ordem de produção válida foi encontrada."]);
      }
      if (result.warnings.length > 0) setImportWarnings(result.warnings);
    } catch (err) {
      setImportWarnings([err instanceof Error ? err.message : "Erro ao ler planilha de PCP."]);
    } finally {
      e.target.value = "";
    }
  };

  const handleDistUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportWarnings([]);
    setImportSuccess("");
    try {
      const result = await parseDistributionSpreadsheet(file);
      if (result.rows.length > 0) {
        setDistData(result.rows);
        setDistSourceLabel(`${file.name} (${result.rows.length} Embarques)`);
        setImportSuccess(`Distribuição atualizada (${result.rows.length} embarques).`);
      } else {
        setImportWarnings(["Nenhum embarque válido foi encontrado."]);
      }
      if (result.warnings.length > 0) setImportWarnings(result.warnings);
    } catch (err) {
      setImportWarnings([
        err instanceof Error ? err.message : "Erro ao ler planilha de distribuição.",
      ]);
    } finally {
      e.target.value = "";
    }
  };

  const handleResetDefaultData = () => {
    setStockData(INITIAL_STOCK_DATA);
    setSuppliesData(INITIAL_SUPPLIES_DATA);
    setPcpData(INITIAL_PCP_DATA);
    setDistData(INITIAL_DISTRIBUTION_DATA);
    setStockSourceLabel("Base Inicial (30 SKUs)");
    setSuppliesSourceLabel("Base Inicial (8 POs)");
    setPcpSourceLabel("Base Inicial (6 OPs)");
    setDistSourceLabel("Base Inicial (8 Embarques)");
    setImportWarnings([]);
    setImportSuccess("Base inicial restaurada.");
    Object.values(STORAGE_KEYS).forEach((key) => {
      try {
        localStorage.removeItem(key);
      } catch {
        // Ignora
      }
    });
  };

  const handleExportActionPlanCsv = (areaName: string, items: ActionPlanItem[]) => {
    downloadCsv(
      `nexus_plano_acao_${areaName.toLowerCase()}.csv`,
      ["Area", "Prioridade", "Acao", "Detalhe", "Impacto"],
      items.map((a) => [a.areaLabel, a.prioridade, a.titulo, a.detalhe, a.impacto])
    );
  };

  const handleExportStockCsv = () => {
    downloadCsv(
      "nexus_estoque_auditoria.csv",
      [
        "SKU",
        "Descricao",
        "Classe ABC",
        "Saldo",
        "Demanda Media Dia",
        "Cobertura Dias",
        "Status",
        "Custo Unitario",
        "Valor Estoque",
        "Ponto Pedido",
        "Sugestao Compra",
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
      "nexus_suprimentos_auditoria.csv",
      [
        "PO ID",
        "SKU",
        "Descricao",
        "Classe ABC",
        "Qtd Aberta",
        "Custo Unitario",
        "Valor Aberto",
        "Lead Time Dias",
        "Atraso Dias",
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

  const handleExportPcpCsv = () => {
    downloadCsv(
      "nexus_pcp_auditoria.csv",
      [
        "OP ID",
        "Linha",
        "SKU",
        "Descricao",
        "Classe ABC",
        "Qtd Planejada",
        "Qtd Realizada",
        "Aderencia %",
        "Capacidade Horas",
        "Horas Alocadas",
        "Ocupacao %",
        "Atraso Horas",
      ],
      pcpData.map((op) => {
        const aderencia = op.qtdPlanejada > 0 ? (op.qtdRealizada / op.qtdPlanejada) * 100 : 0;
        const ocupacao = op.capacidadeHoras > 0 ? (op.horasAlocadas / op.capacidadeHoras) * 100 : 0;
        return [
          op.opId,
          op.linha,
          op.sku,
          op.descricao,
          op.classeAbc,
          op.qtdPlanejada,
          op.qtdRealizada,
          formatNumber(aderencia, 1),
          op.capacidadeHoras,
          op.horasAlocadas,
          formatNumber(ocupacao, 1),
          op.atrasoHoras,
        ];
      })
    );
  };

  const handleExportDistCsv = () => {
    downloadCsv(
      "nexus_distribuicao_auditoria.csv",
      [
        "Embarque ID",
        "Pedido ID",
        "UF Destino",
        "Transportadora",
        "SLA Acordado Dias",
        "Lead Time Real Dias",
        "No Prazo",
        "Completo",
        "OTIF",
        "Valor Carga",
      ],
      filteredDistribution.map((emb) => [
        emb.embarqueId,
        emb.pedidoId,
        emb.ufDestino,
        emb.transportadora,
        emb.prazoAcordadoDias,
        emb.leadTimeRealDias,
        emb.noPrazo ? "SIM" : "NAO",
        emb.completo ? "SIM" : "NAO",
        emb.noPrazo && emb.completo ? "SIM" : "NAO",
        formatNumber(emb.valorCarga, 2),
      ])
    );
  };

  const renderCleanSectorActionStrip = (sectorKey: string, actions: ActionPlanItem[]) => (
    <div className="rounded-xl border border-slate-800 bg-slate-900/60 divide-y divide-slate-800/80">
      <div className="px-4 py-2.5 flex items-center justify-between">
        <span className="text-xs font-semibold uppercase tracking-wider text-slate-300">
          Plano de Ação Prioritário
        </span>
        <button
          onClick={() => handleExportActionPlanCsv(sectorKey, actions)}
          className="text-xs text-slate-400 hover:text-white inline-flex items-center gap-1 cursor-pointer"
        >
          <Download className="h-3 w-3" />
          Exportar plano
        </button>
      </div>
      {actions.map((act) => (
        <div
          key={act.id}
          className="px-4 py-3 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2"
        >
          <div className="flex items-start sm:items-center gap-3">
            <span
              className={`mt-0.5 sm:mt-0 h-2 w-2 rounded-full shrink-0 ${
                act.prioridade === "ALTA"
                  ? "bg-rose-400"
                  : act.prioridade === "MEDIA"
                  ? "bg-amber-400"
                  : "bg-emerald-400"
              }`}
            />
            <div>
              <div className="text-sm font-medium text-white">{act.titulo}</div>
              <div className="text-xs text-slate-400">{act.detalhe}</div>
            </div>
          </div>
          <span className="text-xs font-medium text-emerald-300 shrink-0">{act.impacto}</span>
        </div>
      ))}
    </div>
  );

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
      <input
        ref={pcpFileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        className="hidden"
        onChange={handlePcpUpload}
      />
      <input
        ref={distFileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        className="hidden"
        onChange={handleDistUpload}
      />

      <header className="border-b border-slate-800/90 bg-slate-900/90 backdrop-blur sticky top-0 z-20">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-3 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3">
            <div className="h-8 w-8 rounded-lg bg-emerald-500/15 border border-emerald-500/30 flex items-center justify-center text-emerald-400">
              <Layers className="h-4 w-4" />
            </div>
            <div className="flex items-center gap-2.5">
              <h1 className="text-base font-bold tracking-tight text-white">
                NEXUS BUSINESS
              </h1>
              <span className="hidden sm:inline-block text-[11px] font-medium px-2 py-0.5 rounded bg-slate-800 text-slate-300">
                Supply Chain Intelligence
              </span>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              onClick={() => void syncFromGoogleSheets(true)}
              disabled={isSyncingSheets}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium text-emerald-200 hover:text-white bg-emerald-950/40 hover:bg-emerald-900/50 border border-emerald-500/30 transition cursor-pointer shrink-0 disabled:opacity-60"
            >
              <RefreshCw className={`h-3.5 w-3.5 ${isSyncingSheets ? "animate-spin" : ""}`} />
              {isSyncingSheets ? "Sincronizando..." : "Atualizar Sheets"}
            </button>

            <button
              onClick={handleResetDefaultData}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium text-slate-300 hover:text-white hover:bg-slate-800 border border-slate-800 transition cursor-pointer shrink-0"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              Repor Base
            </button>
          </div>
        </div>

        <nav className="max-w-7xl mx-auto px-3 sm:px-6 flex items-center justify-between gap-1 border-t border-slate-800/60 overflow-x-auto">
          {[
            { id: "executiva", label: "Visão Executiva", icon: BarChart3 },
            { id: "estoque", label: "Cobertura e Inteligência de Estoque", icon: Package },
            { id: "suprimentos", label: "Suprimentos e Procurement", icon: ShoppingCart },
            { id: "pcp", label: "Planejamento e Controle da Produção", icon: Factory },
            { id: "distribuicao", label: "Distribuição e Performance Logística", icon: Truck },
          ].map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                onClick={() => setActiveTab(tab.id as TabId)}
                className={`inline-flex items-center justify-center gap-1.5 px-2 py-2 text-[11px] xl:text-xs font-medium border-b-2 transition cursor-pointer whitespace-nowrap shrink-0 ${
                  active
                    ? "border-emerald-400 text-white"
                    : "border-transparent text-slate-400 hover:text-slate-200"
                }`}
              >
                <Icon className="h-3.5 w-3.5 shrink-0" />
                <span>{tab.label}</span>
              </button>
            );
          })}
        </nav>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 py-6 space-y-6">
        {importSuccess && (
          <div className="rounded-lg border border-emerald-500/30 bg-emerald-950/30 px-4 py-2.5 flex items-center justify-between text-xs text-emerald-200">
            <span className="flex items-center gap-2">
              <CheckCircle2 className="h-4 w-4 text-emerald-400" />
              {importSuccess}
            </span>
            <button onClick={() => setImportSuccess("")} className="hover:underline cursor-pointer">
              Fechar
            </button>
          </div>
        )}

        {importWarnings.length > 0 && (
          <div className="rounded-lg border border-amber-500/30 bg-amber-950/30 p-3.5 text-xs text-amber-200 space-y-1">
            <div className="flex items-center justify-between font-semibold text-amber-300">
              <span>Avisos de importação ({importWarnings.length})</span>
              <button onClick={() => setImportWarnings([])} className="hover:underline cursor-pointer">
                Limpar
              </button>
            </div>
            <ul className="list-disc list-inside text-amber-100/85">
              {importWarnings.map((w, idx) => (
                <li key={idx}>{w}</li>
              ))}
            </ul>
          </div>
        )}

        {activeTab === "executiva" && (
          <div className="space-y-6">
            <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
              <button
                onClick={() => setActiveTab("estoque")}
                className={`text-left rounded-xl border border-slate-800 bg-slate-900/80 p-5 border-l-4 ${
                  stockKpis.criticosCount > 0 ? "border-l-rose-500" : "border-l-emerald-500"
                } hover:bg-slate-900 transition cursor-pointer space-y-2`}
              >
                <div className="flex items-center justify-between text-xs text-slate-400">
                  <span className="font-semibold uppercase tracking-wider">Cobertura e Estoque</span>
                  <Package className="h-4 w-4 text-slate-400" />
                </div>
                <div className="text-2xl font-bold text-white">
                  {formatCurrency(stockKpis.valorTotal)}
                </div>
                <div className="text-xs text-slate-300">
                  {stockKpis.criticosCount > 0 ? (
                    <span className="text-rose-400 font-medium">
                      {stockKpis.criticosCount} críticos (&lt;20d)
                    </span>
                  ) : (
                    <span className="text-emerald-400 font-medium">Sem ruptura crítica</span>
                  )}
                  <span className="text-slate-500"> • </span>
                  <span className="text-slate-400">{stockKpis.excessosCount} em excesso</span>
                </div>
              </button>

              <button
                onClick={() => setActiveTab("suprimentos")}
                className={`text-left rounded-xl border border-slate-800 bg-slate-900/80 p-5 border-l-4 ${
                  supplyKpis.atrasadosCount > 0 ? "border-l-rose-500" : "border-l-emerald-500"
                } hover:bg-slate-900 transition cursor-pointer space-y-2`}
              >
                <div className="flex items-center justify-between text-xs text-slate-400">
                  <span className="font-semibold uppercase tracking-wider">Suprimentos</span>
                  <ShoppingCart className="h-4 w-4 text-slate-400" />
                </div>
                <div className="text-2xl font-bold text-white">
                  {formatCurrency(supplyKpis.valorTotalAberto)}
                </div>
                <div className="text-xs text-slate-300">
                  {supplyKpis.atrasadosCount > 0 ? (
                    <span className="text-rose-400 font-medium">
                      {supplyKpis.atrasadosCount} POs em atraso
                    </span>
                  ) : (
                    <span className="text-emerald-400 font-medium">POs no prazo</span>
                  )}
                  <span className="text-slate-500"> • </span>
                  <span className="text-slate-400">{supplyKpis.reporAgoraCount} repor agora</span>
                </div>
              </button>

              <button
                onClick={() => setActiveTab("pcp")}
                className={`text-left rounded-xl border border-slate-800 bg-slate-900/80 p-5 border-l-4 ${
                  pcpKpis.gargalosCount > 0 ? "border-l-amber-500" : "border-l-emerald-500"
                } hover:bg-slate-900 transition cursor-pointer space-y-2`}
              >
                <div className="flex items-center justify-between text-xs text-slate-400">
                  <span className="font-semibold uppercase tracking-wider">PCP</span>
                  <Factory className="h-4 w-4 text-slate-400" />
                </div>
                <div className="text-2xl font-bold text-white">
                  {formatNumber(pcpKpis.aderenciaPlano, 1)}%
                </div>
                <div className="text-xs text-slate-300">
                  {pcpKpis.gargalosCount > 0 ? (
                    <span className="text-amber-400 font-medium">
                      {pcpKpis.gargalosCount} linhas em gargalo
                    </span>
                  ) : (
                    <span className="text-emerald-400 font-medium">Capacidade balanceada</span>
                  )}
                  <span className="text-slate-500"> • </span>
                  <span className="text-slate-400">Ocupação {formatNumber(pcpKpis.ocupacaoMedia, 0)}%</span>
                </div>
              </button>

              <button
                onClick={() => setActiveTab("distribuicao")}
                className={`text-left rounded-xl border border-slate-800 bg-slate-900/80 p-5 border-l-4 ${
                  distKpis.otifPct < 90 ? "border-l-rose-500" : "border-l-emerald-500"
                } hover:bg-slate-900 transition cursor-pointer space-y-2`}
              >
                <div className="flex items-center justify-between text-xs text-slate-400">
                  <span className="font-semibold uppercase tracking-wider">Distribuição</span>
                  <Truck className="h-4 w-4 text-slate-400" />
                </div>
                <div className="text-2xl font-bold text-white">
                  {formatNumber(distKpis.otifPct, 1)}% OTIF
                </div>
                <div className="text-xs text-slate-300">
                  {distKpis.atrasosEntrega > 0 ? (
                    <span className="text-rose-400 font-medium">
                      {distKpis.atrasosEntrega} fora do prazo
                    </span>
                  ) : (
                    <span className="text-emerald-400 font-medium">100% no prazo</span>
                  )}
                  <span className="text-slate-500"> • </span>
                  <span className="text-slate-400">LT {formatNumber(distKpis.leadTimeMedio, 1)}d</span>
                </div>
              </button>
            </div>

            <div className="rounded-xl border border-slate-800 bg-slate-900/70 overflow-hidden">
              <div className="px-5 py-4 border-b border-slate-800 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
                <div>
                  <h2 className="text-base font-semibold text-white">
                    Plano de Ação Executivo ({filteredActionPlan.length})
                  </h2>
                  <p className="text-xs text-slate-400">
                    Prioridades imediatas ordenadas por criticidade operacional
                  </p>
                </div>

                <div className="flex flex-wrap items-center gap-1.5">
                  {(
                    [
                      { id: "TODAS", label: "Todos" },
                      { id: "ESTOQUE", label: "Cobertura e Estoque" },
                      { id: "SUPRIMENTOS", label: "Suprimentos e Procurement" },
                      { id: "PCP", label: "PCP" },
                      { id: "DISTRIBUICAO", label: "Distribuição" },
                    ] as { id: ActionAreaFilter; label: string }[]
                  ).map((btn) => (
                    <button
                      key={btn.id}
                      onClick={() => setActionAreaFilter(btn.id)}
                      className={`px-2.5 py-1 rounded-md text-xs font-medium cursor-pointer transition ${
                        actionAreaFilter === btn.id
                          ? "bg-emerald-600 text-white"
                          : "bg-slate-800 text-slate-300 hover:bg-slate-700"
                      }`}
                    >
                      {btn.label}
                    </button>
                  ))}
                  <button
                    onClick={() => handleExportActionPlanCsv("executivo", filteredActionPlan)}
                    className="ml-1 inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs text-slate-300 hover:text-white bg-slate-800 border border-slate-700 cursor-pointer"
                  >
                    <Download className="h-3 w-3" />
                    CSV
                  </button>
                </div>
              </div>

              <div className="divide-y divide-slate-800/80">
                {filteredActionPlan.map((act) => (
                  <div
                    key={act.id}
                    className="px-5 py-4 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3 hover:bg-slate-800/30 transition"
                  >
                    <div className="flex items-start gap-3.5">
                      <span
                        className={`mt-1.5 h-2.5 w-2.5 rounded-full shrink-0 ${
                          act.prioridade === "ALTA"
                            ? "bg-rose-500"
                            : act.prioridade === "MEDIA"
                            ? "bg-amber-400"
                            : "bg-emerald-400"
                        }`}
                      />
                      <div className="space-y-0.5">
                        <div className="flex flex-wrap items-center gap-2">
                          <span className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                            {act.areaLabel}
                          </span>
                          <span className="text-slate-600">•</span>
                          <span
                            className={`text-[11px] font-semibold ${
                              act.prioridade === "ALTA"
                                ? "text-rose-400"
                                : act.prioridade === "MEDIA"
                                ? "text-amber-400"
                                : "text-emerald-400"
                            }`}
                          >
                            {act.prioridade === "ALTA"
                              ? "Alta Prioridade"
                              : act.prioridade === "MEDIA"
                              ? "Média Prioridade"
                              : "Normal"}
                          </span>
                          <span className="text-slate-600">•</span>
                          <span className="text-xs text-emerald-300 font-medium">{act.impacto}</span>
                        </div>
                        <div className="text-sm font-semibold text-white">{act.titulo}</div>
                        <div className="text-xs text-slate-400">{act.detalhe}</div>
                      </div>
                    </div>

                    <button
                      onClick={() => setActiveTab(act.targetTab)}
                      className="self-start lg:self-center inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium text-slate-200 hover:text-white bg-slate-800 hover:bg-slate-700 whitespace-nowrap cursor-pointer"
                    >
                      Resolver
                      <ArrowRight className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            </div>
          </div>
        )}

        {activeTab === "estoque" && (
          <div className="space-y-5">
            <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div>
                <h2 className="text-lg font-semibold text-white">Cobertura e Inteligência de Estoque</h2>
                <p className="text-xs text-slate-400">{stockSourceLabel}</p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => stockFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 hover:bg-emerald-500 text-white cursor-pointer"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Importar Planilha
                </button>
                <button
                  onClick={handleExportStockCsv}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" />
                  Exportar CSV
                </button>
              </div>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Valor Total</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatCurrency(stockKpis.valorTotal)}
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">{stockKpis.totalSkus} SKUs</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-rose-500">
                <div className="text-xs text-slate-400">Crítico (&lt; 20d)</div>
                <div className="text-xl font-bold text-rose-400 mt-1">{stockKpis.criticosCount} SKUs</div>
                <div className="text-[11px] text-slate-500 mt-0.5">Risco de ruptura</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-emerald-500">
                <div className="text-xs text-slate-400">Saudável (20-60d)</div>
                <div className="text-xl font-bold text-emerald-400 mt-1">{stockKpis.saudaveisCount} SKUs</div>
                <div className="text-[11px] text-slate-500 mt-0.5">Faixa ideal</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-amber-500">
                <div className="text-xs text-slate-400">Excesso (&gt; 60d)</div>
                <div className="text-xl font-bold text-amber-400 mt-1">{stockKpis.excessosCount} SKUs</div>
                <div className="text-[11px] text-slate-500 mt-0.5">
                  {formatCurrency(stockKpis.valorExcesso)}
                </div>
              </div>
            </div>

            {renderCleanSectorActionStrip("estoque", stockActions)}

            <div className="flex flex-col lg:flex-row gap-3 justify-between">
              <div className="relative flex-1">
                <Search className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={stockSearch}
                  onChange={(e) => setStockSearch(e.target.value)}
                  placeholder="Filtrar por SKU ou descrição..."
                  className="w-full pl-9 pr-3 py-1.5 rounded-lg bg-slate-900 border border-slate-800 text-xs text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-emerald-500"
                />
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                {(["TODOS", "CRITICO", "SAUDAVEL", "EXCESSO"] as StockStatusFilter[]).map((st) => (
                  <button
                    key={st}
                    onClick={() => setStockStatusFilter(st)}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium cursor-pointer ${
                      stockStatusFilter === st
                        ? "bg-emerald-600 text-white"
                        : "bg-slate-900 text-slate-300 border border-slate-800 hover:bg-slate-800"
                    }`}
                  >
                    {st === "TODOS"
                      ? "Todos"
                      : st === "CRITICO"
                      ? "Crítico"
                      : st === "SAUDAVEL"
                      ? "Saudável"
                      : "Excesso"}
                  </button>
                ))}

                {(["TODOS", "A", "B", "C"] as AbcFilter[]).map((abc) => (
                  <button
                    key={abc}
                    onClick={() => setStockAbcFilter(abc)}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium cursor-pointer ${
                      stockAbcFilter === abc
                        ? "bg-slate-700 text-white"
                        : "bg-slate-900 text-slate-400 border border-slate-800 hover:bg-slate-800"
                    }`}
                  >
                    {abc === "TODOS" ? "ABC" : `Classe ${abc}`}
                  </button>
                ))}

                <button
                  onClick={() => setStockSortBy(stockSortBy === "valor" ? "cobertura" : "valor")}
                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs bg-slate-900 text-slate-300 border border-slate-800 cursor-pointer"
                >
                  <ArrowUpDown className="h-3 w-3" />
                  {stockSortBy === "valor" ? "Valor R$" : "Menor Cobertura"}
                </button>
              </div>
            </div>

            <div className="rounded-xl border border-slate-800 bg-slate-900/70 overflow-hidden">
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
                      <th className="py-3 px-3 text-right">Sugestão</th>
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
                        <td className="py-2.5 px-3 text-center font-bold text-slate-200">
                          {item.classeAbc}
                        </td>
                        <td className="py-2.5 px-3 text-right text-slate-200">
                          {item.saldo.toLocaleString("pt-BR")}
                        </td>
                        <td className="py-2.5 px-3 text-right text-slate-400">
                          {formatNumber(item.demanda_media_dia, 1)}
                        </td>
                        <td className="py-2.5 px-3 text-right font-semibold text-white">
                          {formatNumber(item.coberturaDias, 1)}d
                        </td>
                        <td className="py-2.5 px-3 text-center">
                          <span
                            className={`px-2 py-0.5 rounded-full text-[11px] font-medium ${
                              item.statusCobertura === "CRITICO"
                                ? "bg-rose-500/15 text-rose-300"
                                : item.statusCobertura === "SAUDAVEL"
                                ? "bg-emerald-500/15 text-emerald-300"
                                : "bg-amber-500/15 text-amber-300"
                            }`}
                          >
                            {item.statusCobertura === "CRITICO"
                              ? "Crítico"
                              : item.statusCobertura === "SAUDAVEL"
                              ? "Saudável"
                              : "Excesso"}
                          </span>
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
            <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div>
                <h2 className="text-lg font-semibold text-white">Suprimentos e Procurement</h2>
                <p className="text-xs text-slate-400">{suppliesSourceLabel}</p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => suppliesFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 hover:bg-emerald-500 text-white cursor-pointer"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Importar Planilha
                </button>
                <button
                  onClick={handleExportSuppliesCsv}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" />
                  Exportar CSV
                </button>
              </div>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Carteira em Aberto</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatCurrency(supplyKpis.valorTotalAberto)}
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">{supplyKpis.totalPos} POs</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-rose-500">
                <div className="text-xs text-slate-400">Pedidos em Atraso</div>
                <div className="text-xl font-bold text-rose-400 mt-1">
                  {supplyKpis.atrasadosCount} POs
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">Atraso &gt; 0 dia</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-amber-500">
                <div className="text-xs text-slate-400">Repor Agora</div>
                <div className="text-xl font-bold text-amber-400 mt-1">
                  {supplyKpis.reporAgoraCount} itens
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">Prioridade imediata</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Lead Time Médio</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatNumber(supplyKpis.leadTimeMedio, 1)} dias
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">Média dos POs</div>
              </div>
            </div>

            {renderCleanSectorActionStrip("suprimentos", supplyActions)}

            <div className="flex flex-col md:flex-row gap-3 justify-between">
              <div className="relative flex-1">
                <Search className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={supplySearch}
                  onChange={(e) => setSupplySearch(e.target.value)}
                  placeholder="Buscar por PO, SKU ou descrição..."
                  className="w-full pl-9 pr-3 py-1.5 rounded-lg bg-slate-900 border border-slate-800 text-xs text-slate-100 placeholder:text-slate-500 focus:outline-none focus:border-emerald-500"
                />
              </div>
              <div className="flex flex-wrap items-center gap-1.5">
                {(
                  [
                    { id: "TODOS", label: "Todos" },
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
                        ? "bg-emerald-600 text-white"
                        : "bg-slate-900 text-slate-300 border border-slate-800 hover:bg-slate-800"
                    }`}
                  >
                    {btn.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="rounded-xl border border-slate-800 bg-slate-900/70 overflow-hidden">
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
                        <td className="py-2.5 px-4 font-mono font-semibold text-slate-200">
                          {po.po_id}
                        </td>
                        <td className="py-2.5 px-4 font-mono text-slate-300">{po.sku}</td>
                        <td className="py-2.5 px-4 text-slate-200">{po.descricao}</td>
                        <td className="py-2.5 px-3 text-center font-bold text-slate-200">
                          {po.classe_abc}
                        </td>
                        <td className="py-2.5 px-3 text-right text-slate-200">
                          {po.qtd_aberta.toLocaleString("pt-BR")}
                        </td>
                        <td className="py-2.5 px-3 text-right text-slate-400">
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
                            <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-rose-500/15 text-rose-300">
                              Repor Agora
                            </span>
                          ) : (
                            <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-emerald-500/15 text-emerald-300">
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
            <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
              <div>
                <h2 className="text-lg font-semibold text-white">Planejamento e Controle da Produção</h2>
                <p className="text-xs text-slate-400">{pcpSourceLabel}</p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => pcpFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 hover:bg-emerald-500 text-white cursor-pointer"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Importar Planilha
                </button>
                <button
                  onClick={handleExportPcpCsv}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" />
                  Exportar CSV
                </button>
              </div>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Aderência ao Plano</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatNumber(pcpKpis.aderenciaPlano, 1)}%
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">Realizado / Planejado</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Ocupação de Capacidade</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatNumber(pcpKpis.ocupacaoMedia, 1)}%
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">Alocadas / Capacidade</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-amber-500">
                <div className="text-xs text-slate-400">Linhas em Sobrecarga</div>
                <div className="text-xl font-bold text-amber-400 mt-1">
                  {pcpKpis.gargalosCount} linhas
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">Ocupação &gt; 100%</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-rose-500">
                <div className="text-xs text-slate-400">OPs com Atraso</div>
                <div className="text-xl font-bold text-rose-400 mt-1">
                  {pcpKpis.ordensAtraso} ordens
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">Atraso horas &gt; 0</div>
              </div>
            </div>

            {renderCleanSectorActionStrip("pcp", pcpActions)}

            <div className="rounded-xl border border-slate-800 bg-slate-900/70 overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-800 bg-slate-900 text-slate-400 uppercase text-[11px]">
                      <th className="py-3 px-4">OP</th>
                      <th className="py-3 px-4">Linha</th>
                      <th className="py-3 px-4">Produto</th>
                      <th className="py-3 px-3 text-center">ABC</th>
                      <th className="py-3 px-3 text-right">Planejado</th>
                      <th className="py-3 px-3 text-right">Realizado</th>
                      <th className="py-3 px-3 text-right">Ocupação</th>
                      <th className="py-3 px-4 text-center">Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/70">
                    {pcpData.map((op) => {
                      const ocupacao = op.capacidadeHoras > 0 ? (op.horasAlocadas / op.capacidadeHoras) * 100 : 0;
                      const sobrecarga = ocupacao > 100;
                      return (
                        <tr key={op.opId} className="hover:bg-slate-800/40">
                          <td className="py-2.5 px-4 font-mono font-semibold text-slate-200">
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
                          <td className="py-2.5 px-3 text-right text-slate-200">{op.qtdPlanejada}</td>
                          <td className="py-2.5 px-3 text-right text-slate-200">{op.qtdRealizada}</td>
                          <td className="py-2.5 px-3 text-right font-semibold text-white">
                            {formatNumber(ocupacao, 1)}%
                          </td>
                          <td className="py-2.5 px-4 text-center">
                            {sobrecarga ? (
                              <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-amber-500/15 text-amber-300">
                                Gargalo (+{op.atrasoHoras}h)
                              </span>
                            ) : (
                              <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-emerald-500/15 text-emerald-300">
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
                <h2 className="text-lg font-semibold text-white">Distribuição e Performance Logística</h2>
                <p className="text-xs text-slate-400">{distSourceLabel}</p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  onClick={() => distFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-emerald-600 hover:bg-emerald-500 text-white cursor-pointer"
                >
                  <Upload className="h-3.5 w-3.5" />
                  Importar Planilha
                </button>
                <button
                  onClick={handleExportDistCsv}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" />
                  Exportar CSV
                </button>
              </div>
            </div>

            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-emerald-500">
                <div className="text-xs text-slate-400">OTIF</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatNumber(distKpis.otifPct, 1)}%
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">No prazo e completo</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Valor Carga</div>
                <div className="text-xl font-bold text-white mt-1">
                  {formatCurrency(distKpis.valorTransportado)}
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">
                  {distKpis.totalEmbarques} embarques
                </div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4">
                <div className="text-xs text-slate-400">Lead Time Médio</div>
                <div className="text-xl font-bold text-white mt-1 flex items-center gap-1.5">
                  <Clock className="h-4 w-4 text-slate-400" />
                  {formatNumber(distKpis.leadTimeMedio, 1)} dias
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">Realizado médio</div>
              </div>
              <div className="rounded-xl border border-slate-800 bg-slate-900 p-4 border-l-4 border-l-rose-500">
                <div className="text-xs text-slate-400">Fora do Prazo</div>
                <div className="text-xl font-bold text-rose-400 mt-1">
                  {distKpis.atrasosEntrega} embarques
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">No prazo = NAO</div>
              </div>
            </div>

            {renderCleanSectorActionStrip("distribuicao", distributionActions)}

            <div className="flex items-center gap-1.5 flex-wrap">
              <span className="text-xs text-slate-400 mr-1">UF:</span>
              {["TODOS", "SP", "RJ", "MG", "ES", "PR", "SC", "BA"].map((uf) => (
                <button
                  key={uf}
                  onClick={() => setDistUfFilter(uf)}
                  className={`px-2.5 py-1 rounded-md text-xs font-medium cursor-pointer ${
                    distUfFilter === uf
                      ? "bg-emerald-600 text-white"
                      : "bg-slate-900 text-slate-300 border border-slate-800 hover:bg-slate-800"
                  }`}
                >
                  {uf}
                </button>
              ))}
            </div>

            <div className="rounded-xl border border-slate-800 bg-slate-900/70 overflow-hidden">
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-800 bg-slate-900 text-slate-400 uppercase text-[11px]">
                      <th className="py-3 px-4">Embarque</th>
                      <th className="py-3 px-4">Pedido</th>
                      <th className="py-3 px-3 text-center">UF</th>
                      <th className="py-3 px-4">Transportadora</th>
                      <th className="py-3 px-3 text-right">SLA</th>
                      <th className="py-3 px-3 text-right">Realizado</th>
                      <th className="py-3 px-3 text-center">OTIF</th>
                      <th className="py-3 px-4 text-right">Valor Carga</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-800/70">
                    {filteredDistribution.map((emb) => {
                      const otifOk = emb.noPrazo && emb.completo;
                      return (
                        <tr key={emb.embarqueId} className="hover:bg-slate-800/40">
                          <td className="py-2.5 px-4 font-mono font-semibold text-slate-200">
                            {emb.embarqueId}
                          </td>
                          <td className="py-2.5 px-4 font-mono text-slate-400">{emb.pedidoId}</td>
                          <td className="py-2.5 px-3 text-center font-semibold text-slate-200">
                            {emb.ufDestino}
                          </td>
                          <td className="py-2.5 px-4 text-slate-200">{emb.transportadora}</td>
                          <td className="py-2.5 px-3 text-right text-slate-400">
                            {emb.prazoAcordadoDias}d
                          </td>
                          <td className="py-2.5 px-3 text-right font-semibold text-white">
                            {emb.leadTimeRealDias}d
                          </td>
                          <td className="py-2.5 px-3 text-center">
                            {otifOk ? (
                              <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-emerald-500/15 text-emerald-300">
                                OTIF OK
                              </span>
                            ) : !emb.noPrazo ? (
                              <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-rose-500/15 text-rose-300">
                                Fora do Prazo
                              </span>
                            ) : (
                              <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-amber-500/15 text-amber-300">
                                Parcial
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
