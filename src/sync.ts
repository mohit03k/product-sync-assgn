import fs from "node:fs/promises";
import path from "node:path";
import { createHash } from "node:crypto";
import { columnConfigSchema, optionsSchema } from "./config";
import { readTable, updatedBytes } from "./excel";
import { planUpdates, catalogueIssues } from "./updater";
import { verifyOutput } from "./verification";
import {
  auditHeaders,
  auditRow,
  reportWorkbook,
  resultHeaders,
  resultRow,
} from "./reporter";
import type { ColumnConfig, Options } from "./types";
export const hash = (bytes: Buffer): string =>
  createHash("sha256").update(bytes).digest("hex");
export async function synchronize(raw: Options) {
  const options = optionsSchema.parse(raw);
  const config: ColumnConfig = options.config
    ? columnConfigSchema.parse(
        JSON.parse(await fs.readFile(options.config, "utf8")),
      )
    : {};
  const inputPaths = await Promise.all([
    fs.realpath(options.products),
    fs.realpath(options.farmer),
  ]);
  if (inputPaths[0] === inputPaths[1])
    throw new Error("Product and farmer inputs must be different files.");
  const [products, farmer] = await Promise.all([
    readTable(
      options.products,
      "products",
      options.productsSheet,
      config.products,
    ),
    readTable(options.farmer, "farmer", options.farmerSheet, config.farmer),
  ]);
  const { results, changes } = planUpdates(products, farmer, options);
  const issues = catalogueIssues(products.rows);
  const warnings = [
    "Stock is incremented by Delivered Quantity, not Count of Pack. Confirm the stock business unit before operational use.",
    "No persistent delivery ledger is kept. Reprocessing deliveries against an updated catalogue can double-count stock.",
    ...(products.format === "xls"
      ? [
          "Binary XLS is converted using SheetJS CE; unsupported formatting, drawings, macros and workbook metadata may not survive conversion. No lossless legacy formatting guarantee.",
        ]
      : []),
    ...(issues.length
      ? [
          `${issues.length} existing catalogue validation issues are listed in invalid_records.xlsx; unrelated rows are preserved.`,
        ]
      : []),
    ...(!farmer.columns.deliveryId
      ? [
          "No delivery line ID column found; repeated deliveries to one catalogue row are withheld.",
        ]
      : []),
  ];
  const duplicateIds = products.rows.filter(
    (r, i, all) =>
      r.values.id != null &&
      all.findIndex((x) => x.values.id === r.values.id) !== i,
  ).length;
  if (duplicateIds)
    warnings.push(
      `${duplicateIds} duplicate catalogue product ID occurrences; identifiers are never assumed unique.`,
    );
  const bytes = updatedBytes(products, changes);
  const verification = verifyOutput(products, bytes, changes);
  const counts = Object.fromEntries(
    (["MATCHED", "AMBIGUOUS", "UNMATCHED", "INVALID"] as const).map((s) => [
      s,
      results.filter((r) => r.status === s).length,
    ]),
  );
  const summary = {
    totalProcessedRecords: results.length,
    matchedRecords: counts.MATCHED!,
    ambiguousRecords: counts.AMBIGUOUS!,
    unmatchedRecords: counts.UNMATCHED!,
    invalidRecords: counts.INVALID!,
    exactMatches: results.filter(
      (r) => r.status === "MATCHED" && ["exact", "tokens"].includes(r.strategy),
    ).length,
    identifierMatches: results.filter(
      (r) => r.status === "MATCHED" && r.strategy === "identifier",
    ).length,
    fuzzyMatches: results.filter(
      (r) => r.status === "MATCHED" && r.strategy === "fuzzy",
    ).length,
    updatedCatalogueRows: options.dryRun
      ? 0
      : new Set(changes.map((c) => c.result.target!.row)).size,
    plannedCatalogueRows: new Set(changes.map((c) => c.result.target!.row))
      .size,
    dryRun: options.dryRun,
    thresholds: {
      automatic: options.threshold,
      review: options.reviewThreshold,
      margin: options.margin,
    },
    inputs: {
      products: {
        path: inputPaths[0],
        format: products.format,
        sheet: products.sheet,
        records: products.rows.length,
        emptyRows: products.emptyRows,
        sha256: hash(products.bytes),
      },
      farmer: {
        path: inputPaths[1],
        format: farmer.format,
        sheet: farmer.sheet,
        emptyRows: farmer.emptyRows,
        sha256: hash(farmer.bytes),
      },
    },
    verification,
    warnings,
    outputPaths: [] as string[],
  };
  const notes = [
    "Row numbers refer to original Excel rows (including the header).",
    "Confidence is a similarity measure, not a probability. Ambiguous records never update the catalogue.",
    ...warnings,
  ];
  const outputs: Record<string, Buffer> = {
    "unmatched_products.xlsx": reportWorkbook(
      "Unmatched",
      results.filter((r) => r.status === "UNMATCHED").map(resultRow),
      resultHeaders,
      notes,
    ),
    "ambiguous_matches.xlsx": reportWorkbook(
      "Manual review",
      results.filter((r) => r.status === "AMBIGUOUS").map(resultRow),
      resultHeaders,
      notes,
    ),
    "invalid_records.xlsx": reportWorkbook(
      "Invalid farmer records",
      results.filter((r) => r.status === "INVALID").map(resultRow),
      resultHeaders,
      notes,
      issues,
    ),
    "update_report.xlsx": reportWorkbook(
      options.dryRun ? "Planned updates" : "Applied updates",
      changes.map(auditRow),
      auditHeaders,
      [
        options.dryRun
          ? "DRY RUN: these updates were planned, not saved."
          : "These deliveries were applied successfully.",
        ...notes,
      ],
    ),
  };
  if (!options.dryRun) outputs["updated_products.xlsx"] = bytes;
  // Never overwrite inputs, existing results, or stale dry-run catalogues. Stage before publication.
  const output = path.resolve(options.output);
  await fs.mkdir(output, { recursive: true });
  const names = [
    "updated_products.xlsx",
    "unmatched_products.xlsx",
    "ambiguous_matches.xlsx",
    "invalid_records.xlsx",
    "update_report.xlsx",
    "summary.json",
  ];
  for (const name of names) {
    const dest = path.join(output, name);
    try {
      await fs.lstat(dest);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === "ENOENT") continue;
      throw error;
    }
    throw new Error(
      `Output already exists: ${dest}. Use a new or empty output directory.`,
    );
  }
  // Recheck original bytes before publishing, detecting concurrent changes.
  for (const [i, input] of [products, farmer].entries())
    if (hash(await fs.readFile(inputPaths[i]!)) !== hash(input.bytes))
      throw new Error(
        "An input changed during execution; no results published.",
      );
  summary.outputPaths = [...Object.keys(outputs), "summary.json"].map((n) =>
    path.join(output, n),
  );
  outputs["summary.json"] = Buffer.from(
    JSON.stringify(summary, null, 2) + "\n",
  );
  const stage = await fs.mkdtemp(path.join(output, ".sync-"));
  const published: string[] = [];
  try {
    for (const [name, data] of Object.entries(outputs))
      await fs.writeFile(path.join(stage, name), data, { flag: "wx" });
    for (const name of Object.keys(outputs)) {
      const dest = path.join(output, name);
      await fs.link(path.join(stage, name), dest);
      published.push(dest);
    }
  } catch (error) {
    await Promise.all(published.map((p) => fs.unlink(p)));
    throw error;
  } finally {
    await fs.rm(stage, { recursive: true, force: true });
  }
  return { summary, results, changes };
}
