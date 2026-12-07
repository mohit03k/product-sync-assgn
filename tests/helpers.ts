import * as XLSX from "xlsx";
import fs from "node:fs/promises";
import type { RecordRow } from "../src/types";
export const defaults = {
  threshold: 0.92,
  margin: 0.08,
  reviewThreshold: 0.65,
};
export function row(
  name: string,
  values: Record<string, unknown> = {},
  n = 2,
): RecordRow {
  return {
    name,
    row: n,
    sheet: "Data",
    values: { name, sale: 10, mrp: 12, delivered: 2, ...values },
    raw: { name, ...values },
  };
}
export async function workbook(
  file: string,
  rows: unknown[][],
  other = true,
  type: "xlsx" | "biff8" = "xlsx",
): Promise<void> {
  const b = XLSX.utils.book_new();
  const w = XLSX.utils.aoa_to_sheet(rows);
  w["!cols"] = [{ wch: 35 }, { wch: 20 }];
  w["!rows"] = [{ hpt: 25 }];
  if (w.B2) w.B2.z = "0.00";
  XLSX.utils.book_append_sheet(b, w, "Data");
  if (other) {
    const notes = XLSX.utils.aoa_to_sheet([
      ["Unrelated", 42],
      ["Formula", 0],
    ]);
    notes.B2 = { t: "n", f: "B1*2", v: 84 };
    notes["!merges"] = [{ s: { r: 2, c: 0 }, e: { r: 2, c: 2 } }];
    XLSX.utils.book_append_sheet(b, notes, "Notes");
  }
  await fs.writeFile(file, XLSX.write(b, { type: "buffer", bookType: type }));
}
export const productHeaders = [
  "product name",
  "price",
  "mrp",
  "stock",
  "quantity",
  "unit",
  "sku",
  "brand",
  "category",
  "unrelated",
];
export const farmerHeaders = [
  "product name",
  "sale price",
  "mrp",
  "delivered quantity",
  "pack size",
  "unit",
  "sku",
  "brand",
  "product category",
  "delivery id",
];
