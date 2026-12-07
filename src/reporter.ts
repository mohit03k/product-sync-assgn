import * as XLSX from "xlsx";
import type { Change, Result } from "./types";
export function reportWorkbook(
  title: string,
  rows: Record<string, unknown>[],
  headers: string[],
  notes: string[],
  extra?: Record<string, unknown>[],
): Buffer {
  const wb = XLSX.utils.book_new();
  const safe = rows.map((r) =>
    Object.fromEntries(
      Object.entries(r).map(([k, v]) => [
        k,
        v == null ? "" : typeof v === "object" ? JSON.stringify(v) : v,
      ]),
    ),
  );
  const ws = XLSX.utils.json_to_sheet(safe, { header: headers });
  ws["!cols"] = headers.map((h) => ({
    wch: Math.min(
      65,
      Math.max(
        16,
        h.length + 2,
        ...safe.slice(0, 100).map((r) => String(r[h] ?? "").length),
      ),
    ),
  }));
  ws["!autofilter"] = { ref: ws["!ref"] ?? "A1" };
  XLSX.utils.book_append_sheet(wb, ws, title);
  XLSX.utils.book_append_sheet(
    wb,
    XLSX.utils.aoa_to_sheet([
      ["How to read this report"],
      ...notes.map((n) => [n]),
    ]),
    "Read me",
  );
  if (extra)
    XLSX.utils.book_append_sheet(
      wb,
      XLSX.utils.json_to_sheet(
        extra.length
          ? extra
          : [{ Issue: "No catalogue validation issues found" }],
      ),
      "Catalogue issues",
    );
  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" }) as Buffer;
}
export const resultHeaders = [
  "Farmer product",
  "Source sheet",
  "Source row",
  "Status",
  "Catalogue product",
  "Target row",
  "Strategy",
  "Confidence (0–1)",
  "Reason",
  "Alternative candidates",
  "Source data",
];
export function resultRow(r: Result): Record<string, unknown> {
  return {
    "Farmer product": r.source.name,
    "Source sheet": r.source.sheet,
    "Source row": r.source.row,
    Status: r.status,
    "Catalogue product": r.target?.name ?? "",
    "Target row": r.target?.row ?? "",
    Strategy: r.strategy,
    "Confidence (0–1)": r.score ?? "",
    Reason: r.reason,
    "Alternative candidates": r.alternatives
      .map(
        (c) => `Row ${c.row}: ${c.name} (${c.score.toFixed(4)}; ${c.reason})`,
      )
      .join("\n"),
    "Source data": r.source.raw,
  };
}
export const auditHeaders = [
  ...resultHeaders,
  "Old Sale Price",
  "New Sale Price",
  "Old MRP",
  "New MRP",
  "Stock before delivery",
  "Delivered Quantity added",
  "Stock after delivery",
  "Pack count (reference only)",
];
export function auditRow(c: Change): Record<string, unknown> {
  return {
    ...resultRow(c.result),
    "Old Sale Price": c.oldSale,
    "New Sale Price": c.sale,
    "Old MRP": c.oldMrp,
    "New MRP": c.mrp,
    "Stock before delivery": c.oldStock,
    "Delivered Quantity added": c.delivered,
    "Stock after delivery": c.newStock,
    "Pack count (reference only)": c.result.source.values.packs,
  };
}
