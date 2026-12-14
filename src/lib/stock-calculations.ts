export type CoverageStatus = "Crítico (<20d)" | "Saudável (20–60d)" | "Excesso (>60d)";
export type ABCClass = "A" | "B" | "C";

export interface StockInputItem {
  sku: string;
  description: string;
  category?: string;
  stockQty: number;
  dailyDemand: number;
  unitCost: number;
  daysWithoutMovement?: number;
}

export interface CalculatedStockItem {
  sku: string;
  description: string;
  category: string;
  stockQty: number;
  dailyDemand: number;
  unitCost: number;
  totalValue: number;
  coverageDays: number;
  coverageStatus: CoverageStatus;
  abcClass: ABCClass;
  daysWithoutMovement: number;
  isNonMoving: boolean;
  recommendedDiscountPct: number;
}

export function getCoverageStatus(coverageDays: number): CoverageStatus {
  if (coverageDays < 20) return "Crítico (<20d)";
  if (coverageDays > 60) return "Excesso (>60d)";
  return "Saudável (20–60d)";
}

export function getSlowMovingDiscountPct(daysWithoutMovement: number): number {
  const days = Math.max(0, Number(daysWithoutMovement) || 0);
  if (days <= 30) return 0;
  if (days <= 60) return 10;
  if (days <= 90) return 20;
  if (days <= 120) return 30;
  return 40;
}

export function calculateStockPortfolio(items: StockInputItem[]): CalculatedStockItem[] {
  const baseItems = items.map((item) => {
    const stockQty = Math.max(0, Number(item.stockQty) || 0);
    const dailyDemand = Math.max(0, Number(item.dailyDemand) || 0);
    const unitCost = Math.max(0, Number(item.unitCost) || 0);
    const totalValue = stockQty * unitCost;
    const coverageDays = dailyDemand > 0 ? stockQty / dailyDemand : stockQty > 0 ? 999 : 0;
    const coverageStatus = getCoverageStatus(coverageDays);
    const daysWithoutMovement = Math.max(0, Number(item.daysWithoutMovement) || 0);
    const isNonMoving = stockQty > 0 && dailyDemand === 0;
    const recommendedDiscountPct = getSlowMovingDiscountPct(daysWithoutMovement);

    return {
      sku: item.sku,
      description: item.description,
      category: item.category?.trim() || "Geral",
      stockQty,
      dailyDemand,
      unitCost,
      totalValue,
      coverageDays,
      coverageStatus,
      daysWithoutMovement,
      isNonMoving,
      recommendedDiscountPct,
    };
  });

  const grandTotalValue = baseItems.reduce((acc, row) => acc + row.totalValue, 0);
  const sortedByValue = [...baseItems].sort((a, b) => b.totalValue - a.totalValue);

  let cumulativeValue = 0;
  const abcBySku = new Map<string, ABCClass>();

  for (const row of sortedByValue) {
    cumulativeValue += row.totalValue;
    const sharePct = grandTotalValue > 0 ? (cumulativeValue / grandTotalValue) * 100 : 100;
    if (sharePct <= 80) {
      abcBySku.set(row.sku, "A");
    } else if (sharePct <= 95) {
      abcBySku.set(row.sku, "B");
    } else {
      abcBySku.set(row.sku, "C");
    }
  }

  return baseItems.map((row) => ({
    ...row,
    abcClass: abcBySku.get(row.sku) ?? "C",
  }));
}
