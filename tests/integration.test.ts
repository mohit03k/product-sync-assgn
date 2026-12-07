import { afterEach, beforeEach, describe, expect, it } from "vitest";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import * as XLSX from "xlsx";
import { unzipSync, strFromU8, zipSync, strToU8 } from "fflate";
import { synchronize, hash } from "../src/sync";
import { readTable, detectFormat } from "../src/excel";
import { optionsSchema } from "../src/config";
import { planUpdates } from "../src/updater";
import { workbook, productHeaders, farmerHeaders } from "./helpers";
let dir: string;
beforeEach(async () => {
  dir = await fs.mkdtemp(path.join(os.tmpdir(), "product-sync-test-"));
});
afterEach(async () => {
  await fs.rm(dir, { recursive: true, force: true });
});
async function setup(
  products: unknown[][] = [
    ["Apple", 10, 12, 5, 500, "g", "A", "Brand", "Fruits", "untouched"],
  ],
  farmers: unknown[][] = [
    ["Apple", 15, 18, 2, 0.5, "kg", "A", "Brand", "Fruits"],
  ],
) {
  const p = path.join(dir, "catalogue.xls"),
    f = path.join(dir, "delivery.xlsx");
  await Promise.all([
    workbook(p, [productHeaders, ...products]),
    workbook(f, [farmerHeaders, ...farmers]),
  ]);
  return {
    p,
    f,
    options: optionsSchema.parse({
      products: p,
      farmer: f,
      output: path.join(dir, "output"),
    }),
  };
}
describe("end to end workbook processing", () => {
  it("overwrites prices, adds stock and preserves every unrelated cell, formula, sheet and archive member", async () => {
    const { p, f, options } = await setup();
    const original = await fs.readFile(p),
      farmer = await fs.readFile(f);
    const { summary } = await synchronize(options);
    expect(summary.matchedRecords).toBe(1);
    expect(summary.updatedCatalogueRows).toBe(1);
    expect(summary.verification.changedCells).toEqual([
      "Data!B2",
      "Data!C2",
      "Data!D2",
    ]);
    const b = XLSX.read(
      await fs.readFile(path.join(options.output, "updated_products.xlsx")),
      { cellStyles: true },
    );
    const w = b.Sheets.Data!;
    expect(w.B2!.v).toBe(15);
    expect(w.C2!.v).toBe(18);
    expect(w.D2!.v).toBe(7);
    expect(w.J2!.v).toBe("untouched");
    expect(w.B2!.z).toBe("0.00");
    expect(b.Sheets.Notes!.B2!.f).toBe("B1*2");
    expect(hash(await fs.readFile(p))).toBe(hash(original));
    expect(hash(await fs.readFile(f))).toBe(hash(farmer));
    for (const name of [
      "unmatched_products.xlsx",
      "ambiguous_matches.xlsx",
      "invalid_records.xlsx",
      "update_report.xlsx",
    ]) {
      const report = XLSX.read(
        await fs.readFile(path.join(options.output, name)),
      );
      expect(report.SheetNames).toContain("Read me");
    }
  });
  it("does not overwrite existing outputs", async () => {
    const { options } = await setup();
    await synchronize(options);
    await expect(synchronize(options)).rejects.toThrow("Output already exists");
  });
  it("dry run emits review reports without a catalogue", async () => {
    const { options } = await setup();
    options.dryRun = true;
    const { summary } = await synchronize(options);
    expect(summary.updatedCatalogueRows).toBe(0);
    expect(summary.plannedCatalogueRows).toBe(1);
    await expect(
      fs.stat(path.join(options.output, "updated_products.xlsx")),
    ).rejects.toThrow();
    expect(await fs.readdir(options.output)).toHaveLength(5);
  });
  it("rejects unsafe input reuse", async () => {
    const { options } = await setup();
    options.farmer = options.products;
    await expect(synchronize(options)).rejects.toThrow("different files");
  });
  it("keeps all unsafe farmer records out of the catalogue", async () => {
    const { options } = await setup(undefined, [
      ["Apple", null, 18, 2, 500, "g"],
      ["Apple", 15, 14, 2, 500, "g"],
      ["Apple", 15, 18, -2, 500, "g"],
      ["", 15, 18, 2, 500, "g"],
      ["Apple", 15, 18, null, 500, "g"],
    ]);
    const { summary } = await synchronize(options);
    expect(summary.invalidRecords).toBe(5);
    expect(summary.updatedCatalogueRows).toBe(0);
    expect(summary.verification.changedCells).toHaveLength(0);
  });
  it("treats blank rows as empty, not zero deliveries", async () => {
    const { options } = await setup(undefined, [
      [null, null, null, null],
      ["Apple", 15, 18, 0, 500, "g", "A", "Brand", "Fruits"],
    ]);
    const { summary } = await synchronize(options);
    expect(summary.totalProcessedRecords).toBe(1);
    expect(summary.inputs.farmer.emptyRows).toBe(1);
    expect(summary.matchedRecords).toBe(1);
  });
  it("blocks missing or invalid catalogue stock", async () => {
    const { options } = await setup([
      ["Apple", 10, 12, null, 500, "g", "A", "Brand", "Fruits"],
    ]);
    const { summary } = await synchronize(options);
    expect(summary.invalidRecords).toBe(1);
    expect(summary.updatedCatalogueRows).toBe(0);
  });
  it("refuses to replace target formulas", async () => {
    const { p, options } = await setup();
    const bytes = unzipSync(await fs.readFile(p));
    bytes["xl/worksheets/sheet1.xml"] = strToU8(
      strFromU8(bytes["xl/worksheets/sheet1.xml"]!).replace(
        /<c r="D2"[^>]*>[\s\S]*?<\/c>/,
        '<c r="D2"><f>2+3</f><v>5</v></c>',
      ),
    );
    await fs.writeFile(p, zipSync(bytes));
    const { summary } = await synchronize(options);
    expect(summary.invalidRecords).toBe(1);
    expect(summary.updatedCatalogueRows).toBe(0);
  });
  it("handles numbers encoded as strings without losing zero", async () => {
    const { options } = await setup(
      [["Apple", "10", "12", "5", 500, "g", "A", "Brand", "Fruits"]],
      [["Apple", "0", "0", "2", 500, "g", "A", "Brand", "Fruits"]],
    );
    const { changes } = await synchronize(options);
    expect(changes[0]).toMatchObject({ sale: 0, mrp: 0, newStock: 7 });
  });
  it("quarantines duplicate catalogue products", async () => {
    const { options } = await setup(
      [
        ["Apple", 10, 12, 5, 500, "g", "A", "Brand", "Fruits"],
        ["Apple", 10, 12, 6, 500, "g", "B", "Brand", "Fruits"],
      ],
      [["Apple", 15, 18, 2, 500, "g"]],
    );
    const { summary } = await synchronize(options);
    expect(summary.ambiguousRecords).toBe(1);
    expect(summary.updatedCatalogueRows).toBe(0);
  });
  it("fails on missing columns with an actionable message", async () => {
    const { f } = await setup();
    const p = path.join(dir, "bad.xlsx");
    await workbook(p, [
      ["name", "price"],
      ["Apple", 12],
    ]);
    await expect(readTable(p, "products")).rejects.toThrow("Required fields");
    await expect(readTable(f, "farmer", "Missing")).rejects.toThrow(
      "Available",
    );
  });
  it("rejects duplicate header names", async () => {
    const p = path.join(dir, "bad.xlsx");
    await workbook(p, [
      ["product name", "price", "sale price", "mrp", "stock"],
      ["Apple", 10, 10, 12, 5],
    ]);
    await expect(readTable(p, "products")).rejects.toThrow("ambiguous headers");
  });
  it("supports explicit column mapping and header detection after title rows", async () => {
    const p = path.join(dir, "custom.xlsx");
    await workbook(
      p,
      [
        ["Title"],
        ["Item", "Retail", "Maximum", "Balance"],
        ["Apple", 10, 12, 5],
      ],
      false,
    );
    const table = await readTable(p, "products", undefined, {
      name: "Item",
      sale: "Retail",
      mrp: "Maximum",
      stock: "Balance",
    });
    expect(table.headerRow).toBe(2);
    expect(table.rows[0]?.row).toBe(3);
  });
  it("requires explicit selection when several sheets contain a valid table", async () => {
    const p = path.join(dir, "multi.xlsx");
    const b = XLSX.utils.book_new();
    for (const name of ["One", "Two"])
      XLSX.utils.book_append_sheet(
        b,
        XLSX.utils.aoa_to_sheet([productHeaders, ["Apple", 10, 12, 5]]),
        name,
      );
    await fs.writeFile(p, XLSX.write(b, { type: "buffer", bookType: "xlsx" }));
    await expect(readTable(p, "products")).rejects.toThrow(
      "Multiple matching sheets",
    );
    expect((await readTable(p, "products", "Two")).sheet).toBe("Two");
  });
  it("detects true BIFF XLS and converts it automatically", async () => {
    const { p, options } = await setup();
    await workbook(
      p,
      [
        productHeaders,
        ["Apple", 10, 12, 5, 500, "g", "A", "Brand", "Fruits", "untouched"],
      ],
      true,
      "biff8",
    );
    expect(detectFormat(await fs.readFile(p))).toBe("xls");
    const { summary } = await synchronize(options);
    expect(summary.matchedRecords).toBe(1);
    expect(summary.warnings.some((w) => w.includes("Binary XLS"))).toBe(true);
    expect(
      detectFormat(
        await fs.readFile(path.join(options.output, "updated_products.xlsx")),
      ),
    ).toBe("xlsx");
  });
  it("rejects nonworkbooks regardless of extension", () =>
    expect(() => detectFormat(Buffer.from("not excel"))).toThrow(
      "Unsupported workbook",
    ));
});
describe("delivery collisions", () => {
  it.each([
    ["identical", 2, 15],
    ["different quantities", 3, 15],
    ["conflicting prices", 2, 16],
  ])("withholds %s deliveries without IDs", async (_, quantity, price) => {
    const { options } = await setup(undefined, [
      ["Apple", 15, 18, 2, 500, "g", "A", "Brand", "Fruits"],
      ["Apple", price, 18, quantity, 500, "g", "A", "Brand", "Fruits"],
    ]);
    const { summary } = await synchronize(options);
    expect(summary.ambiguousRecords).toBe(2);
    expect(summary.updatedCatalogueRows).toBe(0);
  });
  it("applies distinct delivery line IDs with agreeing prices once each", async () => {
    const { options } = await setup(undefined, [
      ["Apple", 15, 18, 2, 500, "g", "A", "Brand", "Fruits", "D1"],
      ["Apple", 15, 18, 3, 500, "g", "A", "Brand", "Fruits", "D2"],
    ]);
    const { summary, changes } = await synchronize(options);
    expect(summary.matchedRecords).toBe(2);
    expect(summary.updatedCatalogueRows).toBe(1);
    expect(changes.map((c) => c.newStock)).toEqual([7, 10]);
  });
  it("blocks repeated delivery IDs even with different contents", async () => {
    const { options } = await setup(undefined, [
      ["Apple", 15, 18, 2, 500, "g", "A", "Brand", "Fruits", "D1"],
      ["Apple", 15, 18, 3, 500, "g", "A", "Brand", "Fruits", "D1"],
    ]);
    const { summary } = await synchronize(options);
    expect(summary.invalidRecords).toBe(2);
    expect(summary.updatedCatalogueRows).toBe(0);
  });
  it("does not sum conflicting prices even with distinct IDs", async () => {
    const { options } = await setup(undefined, [
      ["Apple", 15, 18, 2, 500, "g", "A", "Brand", "Fruits", "D1"],
      ["Apple", 16, 18, 3, 500, "g", "A", "Brand", "Fruits", "D2"],
    ]);
    const { summary } = await synchronize(options);
    expect(summary.ambiguousRecords).toBe(2);
    expect(summary.updatedCatalogueRows).toBe(0);
  });
});
describe("supplied workbooks", () => {
  it("runs the actual assignment dataset and verifies all updates", async () => {
    const options = optionsSchema.parse({
      products: "XL/Product Details XL.xls",
      farmer: "XL/Farmer Extract XL.xls",
      output: path.join(dir, "actual"),
    });
    const { summary, changes, results } = await synchronize(options);
    expect(summary.inputs.products.records).toBe(814);
    expect(summary.inputs.products.format).toBe("xlsx");
    expect(summary.inputs.farmer.format).toBe("xlsx");
    expect(summary.totalProcessedRecords).toBe(9);
    expect(summary.matchedRecords).toBe(4);
    expect(summary.ambiguousRecords).toBe(1);
    expect(summary.unmatchedRecords).toBe(4);
    expect(summary.invalidRecords).toBe(0);
    expect(
      changes.map((c) => [
        c.result.target!.row,
        c.oldStock,
        c.delivered,
        c.newStock,
        c.sale,
        c.mrp,
      ]),
    ).toEqual([
      [89, 990, 45, 1035, 29, 30],
      [517, 0, 2, 2, 55, 55],
      [527, 1, 4, 5, 21, 25],
      [522, 3, 5, 8, 55, 55],
    ]);
    expect(
      results
        .filter((r) => ["Rose Apple"].includes(r.source.name))
        .every((r) => r.status === "AMBIGUOUS"),
    ).toBe(true);
    expect(summary.verification.changedCells).toEqual([
      "Products!G89",
      "Products!E517",
      "Products!F517",
      "Products!G517",
      "Products!G522",
      "Products!E527",
      "Products!G527",
    ]);
    expect(summary.verification.unchangedArchiveParts).toBe(10);
    const [products, farmer] = await Promise.all([
      readTable(options.products, "products"),
      readTable(options.farmer, "farmer"),
    ]);
    expect(planUpdates(products, farmer, options).changes).toHaveLength(4);
  });
});

describe("numeric accuracy", () => {
  it("adds fractional stock without decimal drift", async () => {
    const { options } = await setup(
      [["Apple", 10, 12, 0.1, 500, "g", "A", "Brand", "Fruits"]],
      [["Apple", 15, 18, 0.2, 500, "g", "A", "Brand", "Fruits"]],
    );
    const { changes } = await synchronize(options);
    expect(changes[0]?.newStock).toBe(0.3);
  });
  it("withholds stock overflow", async () => {
    const { options } = await setup([
      [
        "Apple",
        10,
        12,
        Number.MAX_SAFE_INTEGER,
        500,
        "g",
        "A",
        "Brand",
        "Fruits",
      ],
    ]);
    const { summary } = await synchronize(options);
    expect(summary.invalidRecords).toBe(1);
    expect(summary.updatedCatalogueRows).toBe(0);
  });
});
