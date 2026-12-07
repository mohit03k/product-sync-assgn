import fs from "node:fs/promises";
import * as XLSX from "xlsx";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import type { Change, Field, RecordRow, Table } from "./types";
import { normalize } from "./normalizer";

const aliases: Record<Field, string[]> = {
  name: ["parent_product_name", "product name", "product", "name"],
  sale: ["price", "sale price"],
  mrp: ["mrp_price", "mrp"],
  stock: ["stock", "stock quantity"],
  delivered: ["delivered qnty", "delivered quantity"],
  size: ["quantity", "pack size"],
  packageLabel: ["child_product_name", "package label", "package description"],
  unit: ["unit"],
  category: ["product category", "category"],
  brand: ["brand"],
  sku: ["item_code", "sku"],
  id: ["product_id", "product id"],
  barcode: ["barcode"],
  deliveryId: ["delivery id"],
  packs: ["count of pack"],
};
export function detectFormat(bytes: Buffer): "xlsx" | "xls" {
  if (bytes.subarray(0, 8).equals(Buffer.from("d0cf11e0a1b11ae1", "hex")))
    return "xls";
  if (bytes[0] === 0x50 && bytes[1] === 0x4b) {
    const zip = unzipSync(bytes);
    if (zip["xl/workbook.xml"] && zip["[Content_Types].xml"]) return "xlsx";
  }
  throw new Error(
    "Unsupported workbook: expected an XLSX OOXML archive or XLS OLE/BIFF file (extension is ignored).",
  );
}
export async function readTable(
  file: string,
  role: "products" | "farmer",
  selected?: string,
  mappings: Partial<Record<Field, string>> = {},
): Promise<Table> {
  const bytes = await fs.readFile(file);
  const format = detectFormat(bytes);
  const workbook = XLSX.read(bytes, {
    type: "buffer",
    cellStyles: true,
    cellNF: true,
    cellFormula: true,
    cellDates: false,
    sheetStubs: true,
  });
  if (selected && !workbook.Sheets[selected])
    throw new Error(
      `Sheet "${selected}" not found in ${file}. Available: ${workbook.SheetNames.join(", ")}`,
    );
  const required: Field[] =
    role === "products"
      ? ["name", "sale", "mrp", "stock"]
      : ["name", "sale", "mrp", "delivered"];
  const tables: Table[] = [];
  for (const sheet of selected ? [selected] : workbook.SheetNames) {
    const ws = workbook.Sheets[sheet]!;
    if (!ws["!ref"]) continue;
    const range = XLSX.utils.decode_range(ws["!ref"]);
    for (let r = range.s.r; r <= Math.min(range.e.r, range.s.r + 49); r++) {
      const columns: Partial<Record<Field, number>> = {};
      let collision = false;
      for (const [field, names] of Object.entries(aliases) as [
        Field,
        string[],
      ][]) {
        const accepted = (mappings[field] ? [mappings[field]!] : names).map(
          normalize,
        );
        const found: number[] = [];
        for (let c = range.s.c; c <= range.e.c; c++) {
          const value = ws[XLSX.utils.encode_cell({ r, c })]?.v;
          if (value != null && accepted.includes(normalize(String(value))))
            found.push(c);
        }
        if (found.length > 1) collision = true;
        if (found.length >= 1) columns[field] = found[0]!;
      }
      if (!required.every((f) => columns[f] !== undefined)) continue;
      if (collision)
        throw new Error(
          `Duplicate/ambiguous headers at ${sheet}!${r + 1}; provide an explicit --config column mapping.`,
        );
      if (
        new Set(Object.values(columns)).size !== Object.values(columns).length
      )
        throw new Error("A column cannot represent two fields.");
      for (const key of Object.keys(mappings) as Field[])
        if (columns[key] === undefined)
          throw new Error(
            `Configured ${key} column "${mappings[key]}" is missing.`,
          );
      const rows: RecordRow[] = [];
      let emptyRows = 0;
      for (let rr = r + 1; rr <= range.e.r; rr++) {
        const raw: Record<string, unknown> = {};
        const values: Partial<Record<Field, unknown>> = {};
        let populated = false;
        for (let c = range.s.c; c <= range.e.c; c++) {
          const cell = ws[XLSX.utils.encode_cell({ r: rr, c })];
          const v =
            cell?.t === "e" ? `Excel error ${cell.w ?? cell.v}` : cell?.v;
          const header = String(
            ws[XLSX.utils.encode_cell({ r, c })]?.v ?? XLSX.utils.encode_col(c),
          );
          raw[header] = v ?? null;
          if (v != null && String(v).trim() !== "") populated = true;
        }
        if (!populated) {
          emptyRows++;
          continue;
        }
        for (const [f, c] of Object.entries(columns) as [Field, number][]) {
          const cell = ws[XLSX.utils.encode_cell({ r: rr, c })];
          values[f] = cell?.t === "e" ? undefined : cell?.v;
        }
        rows.push({
          row: rr + 1,
          sheet,
          name: typeof values.name === "string" ? values.name : "",
          values,
          raw,
        });
      }
      tables.push({
        bytes,
        format,
        workbook,
        sheet,
        columns,
        rows,
        emptyRows,
        headerRow: r + 1,
      });
      break;
    }
  }
  if (tables.length !== 1)
    throw new Error(
      tables.length
        ? "Multiple matching sheets found; select one with --products-sheet or --farmer-sheet."
        : `No ${role} table found in ${file}. Required fields: ${required.join(", ")}. Check headers or use --config.`,
    );
  return tables[0]!;
}
export function updatedBytes(table: Table, changes: Change[]): Buffer {
  const updates = new Map<string, number>();
  for (const change of changes) {
    for (const [field, value] of [
      ["sale", change.sale],
      ["mrp", change.mrp],
      ["stock", change.newStock],
    ] as const) {
      const addr = XLSX.utils.encode_cell({
        r: change.result.target!.row - 1,
        c: table.columns[field]!,
      });
      const cell = table.workbook.Sheets[table.sheet]![addr];
      if (cell?.f)
        throw new Error(`Refusing to overwrite formula ${table.sheet}!${addr}`);
      updates.set(addr, value);
    }
  }
  if (table.format === "xlsx") {
    // Patch only numeric cells in the existing ZIP; retain every other XML part verbatim.
    const entries = unzipSync(table.bytes);
    const book = strFromU8(entries["xl/workbook.xml"]!);
    const sheetTag = [...book.matchAll(/<sheet\b[^>]*\/>/g)].find((m) =>
      m[0].includes(`name="${escapeXml(table.sheet)}"`),
    )?.[0];
    const id = sheetTag?.match(/r:id="([^"]+)"/)?.[1];
    const rels = strFromU8(entries["xl/_rels/workbook.xml.rels"]!);
    const rel = [...rels.matchAll(/<Relationship\b[^>]*\/>/g)].find(
      (m) => m[0].match(/\bId="([^"]+)"/)?.[1] === id,
    )?.[0];
    const target = rel?.match(/\bTarget="([^"]+)"/)?.[1];
    if (!target) throw new Error("Cannot resolve worksheet relationship");
    const part = target.startsWith("/")
      ? target.slice(1)
      : `xl/${target.replace(/^\.\//, "")}`;
    const original = entries[part];
    if (!original) throw new Error(`Missing worksheet part ${part}`);
    const applied = new Set<string>();
    const xml = strFromU8(original).replace(
      /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g,
      (full: string, attrs: string, body: string | undefined) => {
        const addr = attrs.match(/\br="([^"]+)"/)?.[1];
        if (!addr || !updates.has(addr)) return full;
        if (body && /<f\b/.test(body))
          throw new Error(`Refusing to replace formula at ${addr}`);
        applied.add(addr);
        const clean = attrs.replace(/\s+t="[^"]*"/g, "");
        const retained = (body ?? "")
          .replace(/<v\b[^>]*>[\s\S]*?<\/v>/g, "")
          .replace(/<is\b[^>]*>[\s\S]*?<\/is>/g, "");
        return `<c${clean} t="n"><v>${updates.get(addr)}</v>${retained}</c>`;
      },
    );
    if (applied.size !== updates.size)
      throw new Error("A target cell is absent; no output written.");
    entries[part] = strToU8(xml);
    return Buffer.from(zipSync(entries));
  }
  const wb = structuredClone(table.workbook);
  for (const [addr, value] of updates) {
    const cell = wb.Sheets[table.sheet]![addr] ?? { t: "n" };
    cell.t = "n";
    cell.v = value;
    delete cell.w;
    wb.Sheets[table.sheet]![addr] = cell;
  }
  return XLSX.write(wb, {
    type: "buffer",
    bookType: "xlsx",
    cellStyles: true,
  }) as Buffer;
}
function escapeXml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}
