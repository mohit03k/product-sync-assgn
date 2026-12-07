import { Command } from "commander";
import { synchronize } from "./sync";
const program = new Command();
program
  .name("product-sync")
  .description(
    "Safely synchronize catalogue pricing and delivered stock. Originals are never modified.",
  )
  .requiredOption("--products <path>", "Product XLS/XLSX workbook")
  .requiredOption("--farmer <path>", "Farmer XLS/XLSX workbook")
  .requiredOption("--output <directory>", "New or empty output directory")
  .option(
    "--threshold <number>",
    "Automatic matching threshold (0.8–1)",
    "0.92",
  )
  .option("--margin <number>", "Minimum best/runner-up margin (0.01–1)", "0.08")
  .option(
    "--review-threshold <number>",
    "Minimum similarity for manual review (0.3–1)",
    "0.65",
  )
  .option("--products-sheet <name>", "Select catalogue sheet")
  .option("--farmer-sheet <name>", "Select farmer sheet")
  .option(
    "--config <path>",
    'JSON column-header overrides: {products:{name:"..."},farmer:{...}}',
  )
  .option(
    "--dry-run",
    "Write review reports and planned audit; omit updated catalogue",
    false,
  );
async function main(): Promise<void> {
  program.parse();
  const { summary: s } = await synchronize(program.opts());
  console.log(
    `Farmer records: ${s.totalProcessedRecords}\nMatched: ${s.matchedRecords} (exact/token: ${s.exactMatches}, identifier: ${s.identifierMatches}, fuzzy: ${s.fuzzyMatches})\nAmbiguous: ${s.ambiguousRecords}\nUnmatched: ${s.unmatchedRecords}\nInvalid: ${s.invalidRecords}\nUpdated catalogue rows: ${s.updatedCatalogueRows}${s.dryRun ? ` (dry run; ${s.plannedCatalogueRows} planned)` : ""}\nOutputs:\n${s.outputPaths.map((p) => `  ${p}`).join("\n")}`,
  );
  for (const warning of s.warnings) console.warn(`Warning: ${warning}`);
}
main().catch((error: unknown) => {
  console.error(
    `Synchronization failed: ${error instanceof Error ? error.message : String(error)}`,
  );
  process.exitCode = 1;
});
