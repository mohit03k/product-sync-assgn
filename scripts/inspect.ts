import fs from "node:fs/promises";
import * as XLSX from "xlsx";
import { readTable } from "../src/excel";
import { aliases, normalize, pack, tokenKey } from "../src/normalizer";
import { hash } from "../src/sync";
import { catalogueIssues } from "../src/updater";
async function main(): Promise<void> {
  const products = await readTable("XL/Product Details XL.xls", "products");
  const farmer = await readTable("XL/Farmer Extract XL.xls", "farmer");
  const profiles = [products, farmer].map((t) => {
    const ws = t.workbook.Sheets[t.sheet]!;
    const range = XLSX.utils.decode_range(ws["!ref"]!);
    const columns = Array.from({ length: range.e.c + 1 }, (_, c) => {
      const header = String(
        ws[XLSX.utils.encode_cell({ r: t.headerRow - 1, c })]?.v ?? "",
      );
      const cells = t.rows.map(
        (r) => ws[XLSX.utils.encode_cell({ r: r.row - 1, c })],
      );
      return {
        column: XLSX.utils.encode_col(c),
        header,
        missing: cells.filter((x) => x?.v == null || String(x.v).trim() === "")
          .length,
        types: Object.fromEntries(
          ["s", "n", "e", "b"].map((k) => [
            k,
            cells.filter((x) => x?.t === k).length,
          ]),
        ),
        unique: new Set(cells.map((x) => x?.v)).size,
      };
    });
    const duplicates = (key: (r: (typeof t.rows)[number]) => string) => {
      const groups = new Map<string, number[]>();
      for (const r of t.rows) {
        const k = key(r);
        if (k) groups.set(k, [...(groups.get(k) ?? []), r.row]);
      }
      return [...groups]
        .filter(([, rows]) => rows.length > 1)
        .map(([value, rows]) => ({ value, rows }));
    };
    return {
      sha256: hash(t.bytes),
      format: t.format,
      sheets: t.workbook.SheetNames,
      selectedSheet: t.sheet,
      range: ws["!ref"],
      dataRows: t.rows.length,
      emptyRows: t.emptyRows,
      headerRow: t.headerRow,
      columns,
      units: [...new Set(t.rows.map((r) => r.values.unit))],
      formulas: Object.entries(ws)
        .filter(([, c]) => c?.f)
        .map(([address, c]) => ({ address, formula: c.f, cachedValue: c.v })),
      duplicateProductIds: duplicates((r) => String(r.values.id ?? "")),
      duplicateSkus: duplicates((r) => String(r.values.sku ?? "")),
      duplicateNames: duplicates((r) => normalize(r.name)),
      duplicateNamePackageBrand: duplicates(
        (r) =>
          `${tokenKey(r.name)}|${JSON.stringify(pack(r.values.size, r.values.unit))}|${r.values.brand ?? ""}`,
      ),
      rows: t === farmer ? t.rows : undefined,
    };
  });
  const relevant = farmer.rows.map((r) => ({
    farmer: r.name,
    row: r.row,
    package: pack(r.values.size, r.values.unit),
    catalogueCandidates: products.rows
      .filter(
        (p) =>
          aliases(r.name).some((a) =>
            aliases(p.name).some((b) => b.includes(a) || a.includes(b)),
          ) ||
          normalize(p.name)
            .split(" ")
            .some(
              (w) => w.length > 3 && normalize(r.name).split(" ").includes(w),
            ),
      )
      .map((p) => ({
        row: p.row,
        name: p.name,
        quantity: p.values.size,
        unit: p.values.unit,
        category: p.values.category,
        subcategory: p.raw["Sub-category"],
      })),
  }));
  const analysis = {
    profiles,
    catalogueIssues: catalogueIssues(products.rows),
    relevant,
  };
  await fs.mkdir("analysis", { recursive: true });
  await fs.writeFile(
    "analysis/workbook_analysis.json",
    JSON.stringify(analysis, null, 2) + "\n",
  );
  console.log(
    JSON.stringify(
      profiles.map(({ rows, ...p }) => p),
      null,
      2,
    ),
  );
}
main().catch((e) => {
  console.error(e);
  process.exitCode = 1;
});
