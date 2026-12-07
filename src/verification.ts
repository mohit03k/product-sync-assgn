import assert from "node:assert/strict";
import * as XLSX from "xlsx";
import { unzipSync, strFromU8 } from "fflate";
import type { Change, Table } from "./types";

export function verifyOutput(
  input: Table,
  output: Buffer,
  changes: Change[],
): {
  checkedCells: number;
  changedCells: string[];
  unchangedArchiveParts: number;
} {
  const wb = XLSX.read(output, {
    type: "buffer",
    cellFormula: true,
    cellNF: true,
    sheetStubs: true,
  });
  assert.deepEqual(
    wb.SheetNames,
    input.workbook.SheetNames,
    "Worksheet names/order changed",
  );
  const expected = new Map<string, number>();
  for (const c of changes)
    for (const [f, v] of [
      ["sale", c.sale],
      ["mrp", c.mrp],
      ["stock", c.newStock],
    ] as const)
      expected.set(
        XLSX.utils.encode_cell({
          r: c.result.target!.row - 1,
          c: input.columns[f]!,
        }),
        v,
      );
  let checkedCells = 0;
  const changedCells: string[] = [];
  for (const sheet of wb.SheetNames) {
    const before = input.workbook.Sheets[sheet]!,
      after = wb.Sheets[sheet]!;
    assert.equal(after["!ref"], before["!ref"], "Worksheet bounds changed");
    assert.deepEqual(
      after["!merges"],
      before["!merges"],
      "Merged cells changed",
    );
    for (const addr of new Set([
      ...Object.keys(before),
      ...Object.keys(after),
    ])) {
      if (addr.startsWith("!")) continue;
      checkedCells++;
      const a = before[addr],
        b = after[addr];
      if (sheet === input.sheet && expected.has(addr)) {
        assert.equal(b?.v, expected.get(addr), `Wrong update ${sheet}!${addr}`);
        assert.equal(b?.f, undefined);
        if (a?.v !== b?.v || a?.t !== b?.t)
          changedCells.push(`${sheet}!${addr}`);
      } else
        assert.deepEqual(
          { v: b?.v, f: b?.f, t: b?.t },
          { v: a?.v, f: a?.f, t: a?.t },
          `Unrelated cell changed: ${sheet}!${addr}`,
        );
    }
  }
  let unchangedArchiveParts = 0;
  if (input.format === "xlsx") {
    const before = unzipSync(input.bytes),
      after = unzipSync(output);
    assert.deepEqual(
      Object.keys(after).sort(),
      Object.keys(before).sort(),
      "Archive members changed",
    );
    for (const [name, bytes] of Object.entries(before)) {
      if (Buffer.from(bytes).equals(Buffer.from(after[name]!))) {
        unchangedArchiveParts++;
        continue;
      }
      assert.match(
        name,
        /^xl\/worksheets\/.*\.xml$/,
        "Nonworksheet archive part changed",
      );
      const strip = (xml: string) =>
        xml.replace(
          /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g,
          (cell: string, attrs: string) =>
            expected.has(attrs.match(/\br="([^"]+)"/)?.[1] ?? "") ? "" : cell,
        );
      assert.equal(
        strip(strFromU8(bytes)),
        strip(strFromU8(after[name]!)),
        "XML outside approved cells changed",
      );
    }
  }
  return { checkedCells, changedCells, unchangedArchiveParts };
}
