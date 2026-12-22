import * as XLSX from "xlsx";
import Papa from "papaparse";
import type { StockRow } from "../components/StockModule";
import type { SupplyItem } from "../components/SuppliesModule";

export interface StockInputRow {
  sku: string;
  descricao: string;
  saldo: number;
  demanda_media_dia: number;
  custo_unit: number;
}

export interface SupplyInputRow {
  po_id: string;
  sku: string;
  descricao: string;
  qtd_aberta: number;
  custo_unit: number;
  lead_time_dias: number;
  atraso_dias: number;
  classe_abc: "A" | "B" | "C";
}

export interface ImportResult<T> {
  items: T[];
  warnings: string[];
}

export const CLOUD_SHEET_URLS = {
  estoque: import.meta.env.VITE_SHEET_ESTOQUE_URL as string | undefined,
  distribuicao: import.meta.env.VITE_SHEET_DISTRIBUICAO_URL as string | undefined,
  pcp: import.meta.env.VITE_SHEET_PCP_URL as string | undefined,
  suprimentos: import.meta.env.VITE_SHEET_SUPRIMENTOS_URL as string | undefined,
};

function normalizeHeader(value: unknown): string {
  return String(value ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
}

export function parsePtBrNumber(value: unknown): number {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }
  const raw = String(value ?? "").trim();
  if (!raw) return 0;

  let cleaned = raw.replace(/\s+/g, "").replace(/^[']+/, "");
  const hasComma = cleaned.includes(",");
  const hasDot = cleaned.includes(".");

  if (hasComma && hasDot) {
    if (cleaned.lastIndexOf(",") > cleaned.lastIndexOf(".")) {
      cleaned = cleaned.replace(/\./g, "").replace(",", ".");
    } else {
      cleaned = cleaned.replace(/,/g, "");
    }
  } else if (hasComma) {
    cleaned = cleaned.replace(/\./g, "").replace(",", ".");
  } else {
    const dotParts = cleaned.split(".");
    if (
      dotParts.length > 2 ||
      (dotParts.length === 2 && dotParts[1].length === 3 && /^\d+$/.test(dotParts[0]))
    ) {
      cleaned = cleaned.replace(/\./g, "");
    }
  }

  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : 0;
}

function detectHeaderRowIndex(matrix: unknown[][], expectedKeys: string[]): number {
  let bestIdx = 0;
  let bestScore = -1;

  const limit = Math.min(matrix.length, 25);
  for (let i = 0; i < limit; i++) {
    const row = matrix[i] ?? [];
    const normalizedCells = row.map(normalizeHeader).filter(Boolean);
    if (normalizedCells.length === 0) continue;

    let score = 0;
    for (const key of expectedKeys) {
      if (normalizedCells.includes(key)) {
        score += 3;
      } else if (normalizedCells.some((cell) => cell.includes(key) || key.includes(cell))) {
        score += 1;
      }
    }

    if (score > bestScore) {
      bestScore = score;
      if (bestScore > 0) bestIdx = i;
    }
  }

  return bestIdx;
}

function findColumnIndex(headers: string[], candidates: string[]): number {
  for (const cand of candidates) {
    const exactIdx = headers.indexOf(cand);
    if (exactIdx !== -1) return exactIdx;
  }
  for (const cand of candidates) {
    const partialIdx = headers.findIndex((h) => h.includes(cand) || cand.includes(h));
    if (partialIdx !== -1) return partialIdx;
  }
  return -1;
}

function parseCsvMatrix(csvText: string): unknown[][] {
  const cleanedText = csvText.replace(/^\uFEFF/, "");
  const parsed = Papa.parse<unknown[]>(cleanedText, {
    header: false,
    skipEmptyLines: false,
  });
  return Array.isArray(parsed.data) ? parsed.data : [];
}

async function readMatrixFromFile(file: File): Promise<unknown[][]> {
  const lowerName = file.name.toLowerCase();

  if (lowerName.endsWith(".csv")) {
    const text = await file.text();
    return parseCsvMatrix(text);
  }

  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });
  const firstSheetName = workbook.SheetNames[0];
  if (!firstSheetName) return [];
  const sheet = workbook.Sheets[firstSheetName];
  return XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    raw: true,
    defval: "",
  });
}

function parseStockMatrix(matrix: unknown[][]): ImportResult<StockRow> {
  const warnings: string[] = [];

  if (matrix.length === 0) {
    return { items: [], warnings: ["Arquivo vazio ou sem linhas legíveis."] };
  }

  const headerRowIdx = detectHeaderRowIndex(matrix, [
    "sku",
    "descricao",
    "saldo",
    "custo_unit",
    "demanda_media_dia",
  ]);

  const rawHeaders = matrix[headerRowIdx] ?? [];
  const headers = rawHeaders.map((h, idx) => normalizeHeader(h) || `col_${idx}`);

  const skuIdx = findColumnIndex(headers, ["sku", "codigo", "cod_item", "item"]);
  const descIdx = findColumnIndex(headers, ["descricao", "desc", "produto", "item_descricao"]);
  const catIdx = findColumnIndex(headers, ["categoria", "grupo", "familia", "classe_abc"]);
  const stockIdx = findColumnIndex(headers, ["saldo", "estoque", "qtd_estoque", "saldo_estoque"]);
  const demandIdx = findColumnIndex(headers, [
    "demanda_media_dia",
    "demanda_dia",
    "consumo_medio_dia",
    "consumo_dia",
    "demanda",
  ]);
  const costIdx = findColumnIndex(headers, ["custo_unit", "custo_unitario", "custo", "vl_unit"]);

  if (skuIdx === -1 && descIdx === -1) {
    return { items: [], warnings: ["Não foi possível identificar as colunas de SKU ou Descrição."] };
  }

  const items: StockRow[] = [];

  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const nonEmpty = row.some((cell) => String(cell ?? "").trim() !== "");
    if (!nonEmpty) continue;

    const sku = skuIdx !== -1 ? String(row[skuIdx] ?? "").trim() : "";
    const description = descIdx !== -1 ? String(row[descIdx] ?? "").trim() : "";

    if (!sku) {
      if (description) {
        warnings.push(`Linha ${r + 1} (${description}) ignorada por estar sem SKU.`);
      }
      continue;
    }

    const lowerSku = sku.toLowerCase();
    if (lowerSku.startsWith("total") || lowerSku.startsWith("subtotal")) {
      continue;
    }

    const rawStock = stockIdx !== -1 ? parsePtBrNumber(row[stockIdx]) : 0;
    const rawDemand = demandIdx !== -1 ? parsePtBrNumber(row[demandIdx]) : 0;
    const rawCost = costIdx !== -1 ? parsePtBrNumber(row[costIdx]) : 0;

    if (rawStock < 0) {
      warnings.push(`${sku}: saldo negativo (${rawStock}) ajustado para 0 na análise.`);
    }

    items.push({
      sku,
      description: description || sku,
      category:
        catIdx !== -1 && String(row[catIdx] ?? "").trim() ? String(row[catIdx]).trim() : "Geral",
      stockQty: Math.max(0, rawStock),
      dailyDemand: Math.max(0, rawDemand),
      unitCost: Math.max(0, rawCost),
    });
  }

  if (items.length === 0) {
    warnings.push("Nenhum SKU válido encontrado após a linha de cabeçalho.");
  }

  return { items, warnings };
}

function parseSuppliesMatrix(matrix: unknown[][]): ImportResult<SupplyItem> {
  const warnings: string[] = [];

  if (matrix.length === 0) {
    return { items: [], warnings: ["Arquivo de suprimentos vazio ou sem linhas legíveis."] };
  }

  const headerRowIdx = detectHeaderRowIndex(matrix, [
    "po_id",
    "sku",
    "fornecedor",
    "qtd_aberta",
    "custo_unit",
    "lead_time_dias",
  ]);

  const rawHeaders = matrix[headerRowIdx] ?? [];
  const headers = rawHeaders.map((h, idx) => normalizeHeader(h) || `col_${idx}`);

  const poIdx = findColumnIndex(headers, ["po_id", "pedido", "ordem", "codigo", "id"]);
  const skuIdx = findColumnIndex(headers, ["sku", "cod_item"]);
  const descIdx = findColumnIndex(headers, ["descricao", "insumo", "nome", "produto"]);
  const catIdx = findColumnIndex(headers, ["fornecedor", "categoria", "classe_abc"]);
  const openQtyIdx = findColumnIndex(headers, ["qtd_aberta", "saldo_atual", "saldo", "quantidade"]);
  const reorderIdx = findColumnIndex(headers, ["ponto_de_pedido", "ponto_pedido", "rop"]);
  const leadIdx = findColumnIndex(headers, ["lead_time_dias", "lead_time", "lt_dias"]);
  const costIdx = findColumnIndex(headers, ["custo_unit", "custo_unitario", "custo"]);

  const items: SupplyItem[] = [];

  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const nonEmpty = row.some((cell) => String(cell ?? "").trim() !== "");
    if (!nonEmpty) continue;

    const poId = poIdx !== -1 ? String(row[poIdx] ?? "").trim() : "";
    const sku = skuIdx !== -1 ? String(row[skuIdx] ?? "").trim() : "";
    const desc = descIdx !== -1 ? String(row[descIdx] ?? "").trim() : "";

    const id = poId || sku;
    if (!id) {
      if (desc) {
        warnings.push(`Linha ${r + 1} (${desc}) ignorada por estar sem ID/SKU.`);
      }
      continue;
    }

    const lowerId = id.toLowerCase();
    if (lowerId.startsWith("total") || lowerId.startsWith("subtotal")) {
      continue;
    }

    const openQty = openQtyIdx !== -1 ? Math.max(0, parsePtBrNumber(row[openQtyIdx])) : 0;
    const reorderPoint = reorderIdx !== -1 ? Math.max(0, parsePtBrNumber(row[reorderIdx])) : openQty;
    const leadTimeDays = leadIdx !== -1 ? Math.max(0, parsePtBrNumber(row[leadIdx])) : 0;
    const unitCost = costIdx !== -1 ? Math.max(0, parsePtBrNumber(row[costIdx])) : 0;
    const category =
      catIdx !== -1 && String(row[catIdx] ?? "").trim()
        ? String(row[catIdx]).trim()
        : "Suprimentos";

    items.push({
      id: poId && sku ? `${poId} (${sku})` : id,
      name: desc || sku || poId,
      category,
      currentStock: openQty,
      reorderPoint,
      leadTimeDays,
      unitCost,
    });
  }

  if (items.length === 0) {
    warnings.push("Nenhum item válido encontrado na planilha de suprimentos.");
  }

  return { items, warnings };
}

export async function importStockFile(file: File): Promise<ImportResult<StockRow>> {
  const matrix = await readMatrixFromFile(file);
  return parseStockMatrix(matrix);
}

export async function importSuppliesFile(file: File): Promise<ImportResult<SupplyItem>> {
  const matrix = await readMatrixFromFile(file);
  return parseSuppliesMatrix(matrix);
}

export async function fetchSheetCsvText(url?: string): Promise<string> {
  const trimmed = String(url ?? "").trim();
  if (!trimmed) {
    throw new Error("URL da planilha não configurada nas variáveis de ambiente.");
  }
  const sep = trimmed.includes("?") ? "&" : "?";
  const response = await fetch(`${trimmed}${sep}_t=${Date.now()}`, {
    cache: "no-store",
  });
  if (!response.ok) {
    throw new Error(`Falha ao carregar CSV (${response.status})`);
  }
  return response.text();
}

export async function fetchAndImportStockFromEnv(): Promise<ImportResult<StockRow>> {
  const csv = await fetchSheetCsvText(CLOUD_SHEET_URLS.estoque);
  const matrix = parseCsvMatrix(csv);
  return parseStockMatrix(matrix);
}

export async function fetchStockCloudRows(): Promise<ImportResult<StockInputRow>> {
  const { items, warnings } = await fetchAndImportStockFromEnv();
  const mapped: StockInputRow[] = items.map((row) => ({
    sku: String(row.sku ?? "").trim(),
    descricao: String(row.description ?? row.sku ?? "").trim(),
    saldo: Math.max(0, Number(row.stockQty) || 0),
    demanda_media_dia: Math.max(0, Number(row.dailyDemand) || 0),
    custo_unit: Math.max(0, Number(row.unitCost) || 0),
  }));
  return { items: mapped, warnings };
}

export async function fetchSuppliesCloudRows(): Promise<ImportResult<SupplyInputRow>> {
  const csv = await fetchSheetCsvText(CLOUD_SHEET_URLS.suprimentos);
  const matrix = parseCsvMatrix(csv);
  const warnings: string[] = [];

  if (matrix.length === 0) {
    return { items: [], warnings: ["Arquivo de suprimentos vazio ou sem linhas legíveis."] };
  }

  const headerRowIdx = detectHeaderRowIndex(matrix, [
    "po_id",
    "sku",
    "descricao",
    "qtd_aberta",
    "custo_unit",
    "lead_time_dias",
    "atraso_dias",
    "classe_abc",
  ]);

  const rawHeaders = matrix[headerRowIdx] ?? [];
  const headers = rawHeaders.map((h, idx) => normalizeHeader(h) || `col_${idx}`);

  const poIdx = findColumnIndex(headers, ["po_id", "po", "pedido", "ordem", "codigo", "id"]);
  const skuIdx = findColumnIndex(headers, ["sku", "cod_item"]);
  const descIdx = findColumnIndex(headers, ["descricao", "insumo", "nome", "produto"]);
  const openQtyIdx = findColumnIndex(headers, ["qtd_aberta", "saldo_atual", "saldo", "quantidade"]);
  const costIdx = findColumnIndex(headers, ["custo_unit", "custo_unitario", "custo", "preco_unit"]);
  const leadIdx = findColumnIndex(headers, ["lead_time_dias", "lead_time", "lt_dias", "lt"]);
  const atrasoIdx = findColumnIndex(headers, [
    "atraso_dias",
    "dias_atraso",
    "atraso",
    "delay_days",
  ]);
  const abcIdx = findColumnIndex(headers, ["classe_abc", "curva_abc", "abc", "categoria"]);

  const mapped: SupplyInputRow[] = [];

  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] ?? [];
    const nonEmpty = row.some((cell) => String(cell ?? "").trim() !== "");
    if (!nonEmpty) continue;

    const po_id = poIdx !== -1 ? String(row[poIdx] ?? "").trim() : `PO-${r}`;
    const sku = skuIdx !== -1 ? String(row[skuIdx] ?? "").trim() : "";
    const descricao = descIdx !== -1 ? String(row[descIdx] ?? "").trim() : sku;

    if (!sku && !po_id) continue;
    const lowerId = (po_id || sku).toLowerCase();
    if (lowerId.startsWith("total") || lowerId.startsWith("subtotal")) continue;

    const catUpper = abcIdx !== -1 ? String(row[abcIdx] ?? "").trim().toUpperCase() : "C";
    const classe_abc: "A" | "B" | "C" =
      catUpper === "A" || catUpper === "B" || catUpper === "C" ? catUpper : "C";

    mapped.push({
      po_id: po_id || sku,
      sku: sku || po_id,
      descricao: descricao || sku || po_id,
      qtd_aberta: openQtyIdx !== -1 ? Math.max(0, parsePtBrNumber(row[openQtyIdx])) : 0,
      custo_unit: costIdx !== -1 ? Math.max(0, parsePtBrNumber(row[costIdx])) : 0,
      lead_time_dias: leadIdx !== -1 ? Math.max(0, Math.round(parsePtBrNumber(row[leadIdx]))) : 0,
      atraso_dias: atrasoIdx !== -1 ? Math.max(0, Math.round(parsePtBrNumber(row[atrasoIdx]))) : 0,
      classe_abc,
    });
  }

  if (mapped.length === 0) {
    warnings.push("Nenhum item válido encontrado na planilha de suprimentos.");
  }

  return { items: mapped, warnings };
}

export async function fetchAndImportSuppliesFromEnv(): Promise<ImportResult<SupplyItem>> {
  const csv = await fetchSheetCsvText(CLOUD_SHEET_URLS.suprimentos);
  const matrix = parseCsvMatrix(csv);
  return parseSuppliesMatrix(matrix);
}
