import { z } from "zod";
import { namedPacks, pack } from "./normalizer";
import type { RecordRow } from "./types";
export function numberValue(value: unknown): number | undefined {
  if (typeof value === "string") {
    const text = value.trim();
    if (!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(text)) return;
    value = Number(text.replace(/,/g, ""));
  }
  const parsed = z
    .number()
    .finite()
    .nonnegative()
    .max(Number.MAX_SAFE_INTEGER)
    .safeParse(value);
  return parsed.success ? parsed.data : undefined;
}
export function validateFarmer(row: RecordRow): string[] {
  const errors: string[] = [];
  if (!row.name.trim() || !/[\p{L}\p{N}]/u.test(row.name))
    errors.push("Missing product name");
  for (const field of ["sale", "mrp", "delivered"] as const)
    if (numberValue(row.values[field]) === undefined)
      errors.push(
        `Missing or invalid ${field}: expected a nonnegative number within the safe numeric range`,
      );
  if (
    numberValue(row.values.mrp) !== undefined &&
    numberValue(row.values.sale) !== undefined &&
    numberValue(row.values.mrp)! < numberValue(row.values.sale)!
  )
    errors.push("MRP is lower than Sale Price");
  if (row.values.size != null || row.values.unit != null) {
    const p = pack(row.values.size, row.values.unit);
    if (!p) errors.push("Missing or invalid package size/unit");
    else if (
      namedPacks(row.name).some(
        (n) =>
          n.dimension !== p.dimension || Math.abs(n.amount - p.amount) > 1e-8,
      )
    )
      errors.push("Name and package size/unit disagree");
  }
  return errors;
}
