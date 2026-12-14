export function sanitizeCSVValue(value: unknown): string {
  const cleaned = String(value ?? "")
    .replace(/\u00A0/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  const safe = /^[\s]*[=+@\-\t\r]/.test(cleaned) ? `'${cleaned}` : cleaned;
  return `"${safe.replace(/"/g, '""')}"`;
}

export function buildPTBRCSV(
  headers: string[],
  rows: (string | number | null | undefined)[][],
): string {
  const lines = [headers, ...rows].map((row) => row.map(sanitizeCSVValue).join(";"));
  return "\uFEFF" + lines.join("\r\n");
}

export function downloadCSVFile(filename: string, csvContent: string): void {
  const url = URL.createObjectURL(new Blob([csvContent], { type: "text/csv;charset=utf-8;" }));
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
