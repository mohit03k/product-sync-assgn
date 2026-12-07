import fs from "node:fs/promises";
import path from "node:path";
import assert from "node:assert/strict";
import * as XLSX from "xlsx";
import { readTable } from "../src/excel";
import { optionsSchema } from "../src/config";
import { planUpdates } from "../src/updater";
import { hash } from "../src/sync";
import { verifyOutput } from "../src/verification";
async function main(): Promise<void> {
  const directory = path.resolve(process.argv[2] ?? "output");
  const summary = JSON.parse(
    await fs.readFile(path.join(directory, "summary.json"), "utf8"),
  ) as {
    inputs: { products: { sha256: string }; farmer: { sha256: string } };
    matchedRecords: number;
    ambiguousRecords: number;
    invalidRecords: number;
    unmatchedRecords: number;
  };
  const [products, farmer] = await Promise.all([
    readTable("XL/Product Details XL.xls", "products"),
    readTable("XL/Farmer Extract XL.xls", "farmer"),
  ]);
  assert.equal(
    hash(products.bytes),
    summary.inputs.products.sha256,
    "Original product input hash differs",
  );
  assert.equal(
    hash(farmer.bytes),
    summary.inputs.farmer.sha256,
    "Original farmer input hash differs",
  );
  const options = optionsSchema.parse({
    products: "XL/Product Details XL.xls",
    farmer: "XL/Farmer Extract XL.xls",
    output: directory,
  });
  const { changes } = planUpdates(products, farmer, options);
  const result = verifyOutput(
    products,
    await fs.readFile(path.join(directory, "updated_products.xlsx")),
    changes,
  );
  const counts: Record<string, number> = {
    "update_report.xlsx": summary.matchedRecords,
    "ambiguous_matches.xlsx": summary.ambiguousRecords,
    "unmatched_products.xlsx": summary.unmatchedRecords,
    "invalid_records.xlsx": summary.invalidRecords,
  };
  for (const [file, count] of Object.entries(counts)) {
    const wb = XLSX.read(await fs.readFile(path.join(directory, file)), {
      type: "buffer",
    });
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]!]!);
    assert.equal(rows.length, count, file);
    assert.ok(wb.SheetNames.includes("Read me"));
  }
  console.log(
    JSON.stringify(
      {
        ...result,
        verifiedReports: Object.keys(counts),
        originalHashesUnchanged: true,
      },
      null,
      2,
    ),
  );
}
main().catch((e) => {
  console.error(e);
  process.exitCode = 1;
});
