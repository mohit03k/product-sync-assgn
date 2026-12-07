import type { Change, Options, RecordRow, Result, Table } from "./types";
import { match } from "./matcher";
import { numberValue, validateFarmer } from "./validator";
import { pack } from "./normalizer";
import * as XLSX from "xlsx";

// Sum decimal representations without introducing binary floating point drift (0.1 + 0.2).
export function addStock(a: number, b: number): number {
  const parts = (n: number): { coefficient: bigint; scale: number } => {
    const [mantissa, exponent] = n.toString().split("e");
    const decimals = mantissa!.split(".")[1]?.length ?? 0;
    const scale = decimals - Number(exponent ?? 0);
    const coefficient = BigInt(mantissa!.replace(".", ""));
    return scale < 0
      ? { coefficient: coefficient * 10n ** BigInt(-scale), scale: 0 }
      : { coefficient, scale };
  };
  const x = parts(a),
    y = parts(b),
    scale = Math.max(x.scale, y.scale);
  const total =
    x.coefficient * 10n ** BigInt(scale - x.scale) +
    y.coefficient * 10n ** BigInt(scale - y.scale);
  return Number(`${total}e-${scale}`);
}
export function planUpdates(
  products: Table,
  farmer: Table,
  options: Pick<Options, "threshold" | "margin" | "reviewThreshold">,
): { results: Result[]; changes: Change[] } {
  const results = farmer.rows.map((source) => {
    const errors = validateFarmer(source);
    return errors.length
      ? {
          source,
          status: "INVALID" as const,
          strategy: "none" as const,
          reason: errors.join("; "),
          alternatives: [],
        }
      : match(source, products.rows, options);
  });
  // Repeated delivery IDs are unsafe, including repetitions with conflicting contents.
  const ids = new Map<string, Result[]>();
  for (const r of results) {
    const id = String(r.source.values.deliveryId ?? "").trim();
    if (id) ids.set(id, [...(ids.get(id) ?? []), r]);
  }
  for (const group of ids.values())
    if (group.length > 1)
      for (const r of group) {
        r.status = "INVALID";
        r.reason =
          "Repeated delivery line ID; no record with this ID is applied";
        delete r.target;
      }
  const groups = new Map<number, Result[]>();
  for (const r of results)
    if (r.status === "MATCHED" && r.target)
      groups.set(r.target.row, [...(groups.get(r.target.row) ?? []), r]);
  const changes: Change[] = [];
  for (const group of groups.values()) {
    const first = group[0]!,
      target = first.target!;
    const mark = (status: "INVALID" | "AMBIGUOUS", reason: string) => {
      for (const r of group) {
        r.status = status;
        r.reason = reason;
        r.alternatives = [
          { row: target.row, name: target.name, score: r.score ?? 1, reason },
        ];
        delete r.target;
      }
    };
    const prices = new Set(
      group.map((r) =>
        JSON.stringify([
          numberValue(r.source.values.sale),
          numberValue(r.source.values.mrp),
        ]),
      ),
    );
    if (prices.size > 1) {
      mark(
        "AMBIGUOUS",
        "Conflicting prices for the same catalogue row; entire group withheld",
      );
      continue;
    }
    if (
      group.length > 1 &&
      group.some((r) => !String(r.source.values.deliveryId ?? "").trim())
    ) {
      mark(
        "AMBIGUOUS",
        "Multiple deliveries target this row without distinct reliable delivery line IDs; entire group withheld to prevent double-counting",
      );
      continue;
    }
    const oldStock = numberValue(target.values.stock);
    if (oldStock === undefined) {
      mark(
        "INVALID",
        "Catalogue stock is missing, negative or invalid; cannot safely add delivery",
      );
      continue;
    }
    const ws = products.workbook.Sheets[products.sheet]!;
    const formula = ["sale", "mrp", "stock"].some(
      (f) =>
        ws[
          XLSX.utils.encode_cell({
            r: target.row - 1,
            c: products.columns[f as "sale" | "mrp" | "stock"]!,
          })
        ]?.f,
    );
    if (formula) {
      mark(
        "INVALID",
        "Catalogue pricing or stock contains a formula; manual review required",
      );
      continue;
    }
    let stock = oldStock;
    for (const r of group) {
      const delivered = numberValue(r.source.values.delivered)!;
      const next = addStock(stock, delivered);
      if (!Number.isFinite(next) || Math.abs(next) > Number.MAX_SAFE_INTEGER) {
        mark("INVALID", "Stock addition exceeds safe numeric range");
        break;
      }
      stock = next;
    }
    if (first.status !== "MATCHED") continue;
    stock = oldStock;
    for (const [i, r] of group.entries()) {
      const delivered = numberValue(r.source.values.delivered)!;
      const next = addStock(stock, delivered);
      changes.push({
        result: r,
        oldSale:
          i === 0 ? target.values.sale : numberValue(r.source.values.sale)!,
        oldMrp: i === 0 ? target.values.mrp : numberValue(r.source.values.mrp)!,
        oldStock: stock,
        sale: numberValue(r.source.values.sale)!,
        mrp: numberValue(r.source.values.mrp)!,
        delivered,
        newStock: next,
      });
      stock = next;
    }
  }
  return { results, changes };
}
export function catalogueIssues(rows: RecordRow[]): Record<string, unknown>[] {
  const issues: Record<string, unknown>[] = [];
  for (const r of rows) {
    const errors: string[] = [];
    if (!r.name.trim()) errors.push("Missing product name");
    if (!pack(r.values.size, r.values.unit))
      errors.push("Unrecognized or missing package size/unit");
    for (const k of ["sale", "mrp", "stock"] as const)
      if (numberValue(r.values[k]) === undefined) errors.push(`Invalid ${k}`);
    if (
      numberValue(r.values.mrp) !== undefined &&
      numberValue(r.values.sale) !== undefined &&
      numberValue(r.values.mrp)! < numberValue(r.values.sale)!
    )
      errors.push("Existing MRP lower than Sale Price");
    if (errors.length)
      issues.push({
        "Catalogue row": r.row,
        Product: r.name,
        Issue: errors.join("; "),
      });
  }
  return issues;
}
