export interface SupplyInput {
  id: string;
  name: string;
  category: string;
  currentStock: number;
  reorderPoint: number;
  leadTimeDays: number;
  unitCost: number;
}

export interface CalculatedSupply extends SupplyInput {
  needsOrder: boolean;
  suggestedQty: number;
  orderValue: number;
  statusLabel: "Repor Agora" | "OK";
}

export function evaluateSupplies(items: SupplyInput[]): CalculatedSupply[] {
  return items.map((item) => {
    const currentStock = Math.max(0, Number(item.currentStock) || 0);
    const reorderPoint = Math.max(0, Number(item.reorderPoint) || 0);
    const leadTimeDays = Math.max(0, Number(item.leadTimeDays) || 0);
    const unitCost = Math.max(0, Number(item.unitCost) || 0);

    const needsOrder = currentStock <= reorderPoint;
    const suggestedQty = needsOrder ? Math.max(0, reorderPoint * 2 - currentStock) : 0;
    const orderValue = suggestedQty * unitCost;

    return {
      ...item,
      currentStock,
      reorderPoint,
      leadTimeDays,
      unitCost,
      needsOrder,
      suggestedQty,
      orderValue,
      statusLabel: needsOrder ? "Repor Agora" : "OK",
    };
  });
}

export function getTotalReplenishmentValue(items: SupplyInput[]): number {
  return evaluateSupplies(items).reduce((acc, row) => acc + row.orderValue, 0);
}
