import Papa from "papaparse";
import * as XLSX from "xlsx";

export interface ImportedStockRow {
  sku: string;
  description: string;
  category: string;
  stockQty: number;
  dailyDemand: number;
  unitCost: number;
}

function cleanText(value: unknown): string {
  return String(value ?? "")
    .replace(/\u00A0/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function parseNumber(value: unknown): number {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }
  const raw = cleanText(value);
  if (!raw) return 0;

  // Suporta formatos pt-BR (1.234,56) e padrão internacional (1234.56)
  const normalized =
    raw.includes(",") && raw.includes(".")
      ? raw.replace(/\./g, "").replace(",", ".")
      : raw.includes(",")
      ? raw.replace(",", ".")
      : raw;

  const parsed = Number(normalized.replace(/[^0-9.-]/g, ""));
  return Number.isFinite(parsed) ? parsed : 0;
}

function normalizeRecord(rawRow: Record<string, unknown>, index: number): ImportedStockRow | null {
  const entries = Object.entries(rawRow).reduce<Record<string, unknown>>((acc, [k, v]) => {
    acc[cleanText(k).toLowerCase()] = v;
    return acc;
  }, {});

  const sku = cleanText(entries["sku"] ?? entries["codigo"] ?? entries["código"] ?? entries["id"] ?? "");
  const description = cleanText(
    entries["description"] ?? entries["descricao"] ?? entries["descrição"] ?? entries["item"] ?? entries["produto"] ?? "",
  );
  const category = cleanText(entries["category"] ?? entries["categoria"] ?? "Geral") || "Geral";
  const stockQty = parseNumber(
    entries["stockqty"] ?? entries["estoque"] ?? entries["saldo"] ?? entries["saldo_estoque"] ?? entries["qtd"] ?? 0,
  );
  const dailyDemand = parseNumber(
    entries["dailydemand"] ??
      entries["demanda_diaria"] ??
      entries["demanda diária"] ??
      entries["demanda diaria"] ??
      entries["demanda"] ??
      0,
  );
  const unitCost = parseNumber(
    entries["unitcost"] ??
      entries["custo_unitario"] ??
      entries["custo unitário"] ??
      entries["custo unitario"] ??
      entries["custo"] ??
      0,
  );

  if (!sku && !description && stockQty === 0 && dailyDemand === 0 && unitCost === 0) {
    return null;
  }

  return {
    sku: sku || `SKU-${index + 1}`,
    description: description || `Item ${index + 1}`,
    category,
    stockQty: Math.max(0, stockQty),
    dailyDemand: Math.max(0, dailyDemand),
    unitCost: Math.max(0, unitCost),
  };
}

export async function parseLocalStockFile(file: File): Promise<ImportedStockRow[]> {
  const extension = file.name.split(".").pop()?.toLowerCase() ?? "";

  if (extension === "csv") {
    const text = (await file.text()).replace(/^\uFEFF/, "").replace(/\u00A0/g, " ");
    return new Promise<ImportedStockRow[]>((resolve, reject) => {
      Papa.parse<Record<string, unknown>>(text, {
        header: true,
        skipEmptyLines: true,
        complete: (results) => {
          const rows = (results.data ?? [])
            .map((row, idx) => normalizeRecord(row, idx))
            .filter((item): item is ImportedStockRow => item !== null);
          resolve(rows);
        },
        error: (err: Error) => reject(err),
      });
    });
  }

  if (extension === "xlsx" || extension === "xls") {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const firstSheetName = workbook.SheetNames[0];
    if (!firstSheetName) return [];
    const sheet = workbook.Sheets[firstSheetName];
    const jsonRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: "" });
    return jsonRows
      .map((row, idx) => normalizeRecord(row, idx))
      .filter((item): item is ImportedStockRow => item !== null);
  }

  throw new Error("Formato não suportado. Utilize arquivos .csv, .xlsx ou .xls.");
}
