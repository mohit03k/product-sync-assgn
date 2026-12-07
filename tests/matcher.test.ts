import { describe, expect, it } from "vitest";
import { aliases, normalize, pack } from "../src/normalizer";
import { match, similarity } from "../src/matcher";
import { numberValue, validateFarmer } from "../src/validator";
import { row, defaults } from "./helpers";
describe("normalization and attribute extraction", () => {
  it.each([
    ["  APPLE—Red  ", "apple red"],
    ["Apple 1kg", "apple 1000g"],
    ["Milk 1 Litre", "milk 1000ml"],
    ["５００ grams", "500g"],
    ["1 pc", "1 piece"],
  ])("normalizes %s", (a, b) => expect(normalize(a)).toBe(b));
  it("recognizes equivalent package units", () =>
    expect(pack(1, "kg")).toEqual(pack(1000, "gm")));
  it("preserves meaningful variants", () => {
    expect(normalize("Red Apple")).not.toBe(normalize("Green Apple"));
    expect(aliases("Raw Banana (For Curry) - Natural")).toEqual(["raw banana"]);
  });
});
describe("deterministic matching", () => {
  it.each(["Red Apple", " RED apple ", "Ｒｅｄ Apple"])(
    "matches exact/case/unicode %s",
    (name) =>
      expect(match(row(name), [row("Red Apple")], defaults).status).toBe(
        "MATCHED",
      ),
  );
  it("matches reordered tokens", () =>
    expect(
      match(row("Apple Red 500g"), [row("Red Apple 500g")], defaults).strategy,
    ).toBe("tokens"));
  it("matches minor spelling differences", () => {
    const r = match(row("Fresh Tomatto"), [row("Fresh Tomato")], defaults);
    expect(r.status).toBe("MATCHED");
    expect(r.strategy).toBe("fuzzy");
    expect(r.score).toBeGreaterThanOrEqual(defaults.threshold);
  });
  it("matches equivalent units", () =>
    expect(match(row("Apple 1kg"), [row("Apple 1000g")], defaults).status).toBe(
      "MATCHED",
    ));
  it("rejects different packages even with identical names", () =>
    expect(
      match(
        row("Apple", { size: 500, unit: "g" }),
        [row("Apple", { size: 1, unit: "kg" })],
        defaults,
      ).status,
    ).toBe("AMBIGUOUS"));
  it("selects the compatible package", () =>
    expect(
      match(
        row("Apple", { size: 500, unit: "g" }),
        [
          row("Apple", { size: 1, unit: "kg" }),
          row("Apple", { size: 500, unit: "g" }, 3),
        ],
        defaults,
      ).target?.row,
    ).toBe(3));
  it("quarantines duplicate catalogue names", () => {
    const r = match(
      row("Apple"),
      [row("Apple"), row("Apple", {}, 3)],
      defaults,
    );
    expect(r.status).toBe("AMBIGUOUS");
    expect(r.target).toBeUndefined();
    expect(r.alternatives).toHaveLength(2);
  });
  it("withholds closely scored alternatives", () =>
    expect(
      match(
        row("Fresh Tomatto"),
        [row("Fresh Tomato"), row("Fresh Tomattoo", {}, 3)],
        defaults,
      ).status,
    ).toBe("AMBIGUOUS"));
  it("does not equate unrelated products", () =>
    expect(match(row("Zucchini"), [row("Milk")], defaults).status).toBe(
      "UNMATCHED",
    ));
  it("prioritizes shared sku", () =>
    expect(
      match(
        row("New name", { sku: "001" }),
        [row("Old name", { sku: "001" })],
        defaults,
      ).strategy,
    ).toBe("identifier"));
  it("does not fall back from a missing identifier", () =>
    expect(
      match(
        row("Apple", { sku: "999" }),
        [row("Apple", { sku: "001" })],
        defaults,
      ).status,
    ).toBe("UNMATCHED"));
  it("detects identifier disagreement", () =>
    expect(
      match(
        row("Apple", { sku: "1", id: "2" }),
        [
          row("Apple", { sku: "1", id: "1" }),
          row("Pear", { sku: "2", id: "2" }, 3),
        ],
        defaults,
      ).status,
    ).toBe("INVALID"));
  it("does not resolve a duplicate SKU arbitrarily", () =>
    expect(
      match(
        row("Apple", { sku: "1" }),
        [row("Apple", { sku: "1" }), row("Pear", { sku: "1" }, 3)],
        defaults,
      ).status,
    ).toBe("AMBIGUOUS"));
  it("validates attributes even with identifier match", () =>
    expect(
      match(
        row("Apple", { sku: "1", size: 1, unit: "kg" }),
        [row("Apple", { sku: "1", size: 500, unit: "g" })],
        defaults,
      ).status,
    ).toBe("AMBIGUOUS"));
  it("blocks brand and category conflicts", () => {
    for (const key of ["brand", "category"])
      expect(
        match(
          row("Apple", { [key]: "A" }),
          [row("Apple", { [key]: "B" })],
          defaults,
        ).status,
      ).toBe("AMBIGUOUS");
  });
  it("similarity has sensible boundaries", () => {
    expect(similarity("", "abc")).toBe(0);
    expect(similarity("abc", "abc")).toBe(1);
    expect(similarity("abc", "abd")).toBe(similarity("abd", "abc"));
  });
});
describe("validation", () => {
  it.each([
    null,
    undefined,
    "",
    "  ",
    "oops",
    NaN,
    Infinity,
    -1,
    "-4",
    "1,2",
    "1e3",
    true,
  ])("rejects unsafe numeric value %s", (v) =>
    expect(numberValue(v)).toBeUndefined(),
  );
  it.each([
    [0, 0],
    ["0", 0],
    ["1,000.25", 1000.25],
    [" 12.5 ", 12.5],
  ])("parses %s", (v, n) => expect(numberValue(v)).toBe(n));
  it("detects missing required fields", () => {
    expect(
      validateFarmer(row("", { sale: null, mrp: null, delivered: null })),
    ).toHaveLength(4);
  });
  it("rejects MRP below sale", () =>
    expect(validateFarmer(row("Apple", { sale: 12, mrp: 10 }))).toContain(
      "MRP is lower than Sale Price",
    ));
  it("validates name/package agreement", () =>
    expect(
      validateFarmer(row("Apple 500g", { size: 1, unit: "kg" })),
    ).toContain("Name and package size/unit disagree"));
  it("allows zero delivery and prices", () =>
    expect(
      validateFarmer(row("Apple", { sale: 0, mrp: 0, delivered: 0 })),
    ).toEqual([]));
});

describe("conservative variant and threshold gates", () => {
  it("does not accept a fuzzy colour substitution in a long name", () =>
    expect(
      match(
        row("Premium Red Apple 500g"),
        [row("Premium Green Apple 500g")],
        defaults,
      ).status,
    ).not.toBe("MATCHED"));
  it("requires a farmer package when catalogue package exists", () =>
    expect(
      match(row("Apple"), [row("Apple", { size: 500, unit: "g" })], defaults)
        .status,
    ).toBe("AMBIGUOUS"));
  it("recognizes a culinary-use qualifier without changing identity", () =>
    expect(
      match(
        row("Raw Banana"),
        [row("Raw Banana (For Curry) - Natural")],
        defaults,
      ).status,
    ).toBe("MATCHED"));
  it("honours a stricter automatic threshold", () =>
    expect(
      match(row("Fresh Tomatto"), [row("Fresh Tomato")], {
        ...defaults,
        threshold: 0.99,
      }).status,
    ).toBe("AMBIGUOUS"));
});

it("rejects a partially conflicting set of identifiers", () => {
  expect(
    match(
      row("Apple", { sku: "missing", id: "1" }),
      [row("Apple", { sku: "A", id: "1" })],
      defaults,
    ).status,
  ).toBe("INVALID");
});

describe("explicit one-piece weight evidence", () => {
  it.each(["950 - 1050 gm", "0.95–1.05 kg"])(
    "recognizes a 1kg sale package described as %s",
    (label) => {
      const result = match(
        row("Melon", { size: 1, unit: "kg" }),
        [row("Melon", { size: 1, unit: "Piece", packageLabel: label })],
        defaults,
      );
      expect(result.status).toBe("MATCHED");
      expect(result.reason).toContain(
        "midpoint equals the farmer package weight",
      );
    },
  );
  it.each([
    undefined,
    "450 - 550 gm",
    "500 - 1500 gm",
    "1050 - 950 gm",
    "about 1 kg",
    "950 - 1050 ml",
  ])("does not guess piece/weight equivalence for %s", (label) => {
    expect(
      match(
        row("Melon", { size: 1, unit: "kg" }),
        [row("Melon", { size: 1, unit: "Piece", packageLabel: label })],
        defaults,
      ).status,
    ).toBe("AMBIGUOUS");
  });
  it("does not infer the weight of a multiple-piece package", () => {
    expect(
      match(
        row("Melon", { size: 1, unit: "kg" }),
        [
          row("Melon", {
            size: 2,
            unit: "Piece",
            packageLabel: "950 - 1050 gm",
          }),
        ],
        defaults,
      ).status,
    ).toBe("AMBIGUOUS");
  });
  it("keeps duplicate culinary-use candidates ambiguous", () => {
    expect(
      match(
        row("Banana"),
        [row("Banana (For Curry)"), row("Banana (For Cooking)", {}, 3)],
        defaults,
      ).status,
    ).toBe("AMBIGUOUS");
  });
});
