export function normalize(text: string): string {
  return text
    .normalize("NFKC")
    .toLocaleLowerCase("en")
    .replace(/\b(kilograms?|kgs?)\b/g, "kg")
    .replace(/\b(grams?|gms?)\b/g, "g")
    .replace(/\b(litres?|liters?|ltr)\b/g, "l")
    .replace(/\b(millilitres?|milliliters?)\b/g, "ml")
    .replace(/\b(pieces?|pcs?|nos?)\b/g, "piece")
    .replace(
      /(\d+(?:\.\d+)?)\s*(kg|g|ml|l)\b/g,
      (_, v: string, u: string) =>
        `${Number(v) * (u === "kg" || u === "l" ? 1000 : 1)}${u === "kg" ? "g" : u === "l" ? "ml" : u}`,
    )
    .replace(/[^\p{L}\p{N}.]+/gu, " ")
    .replace(/\.(?!\d)/g, " ")
    .trim()
    .replace(/\s+/g, " ");
}
export const tokenKey = (s: string): string =>
  normalize(s).split(" ").sort().join(" ");
export function aliases(name: string): string[] {
  // Culinary use is descriptive; retain cultivar, colour and other variant qualifiers.
  const clean = name
    .replace(/\s*[-–]\s*natural\s*$/i, "")
    .replace(/\(\s*for\s+(?:curry|cooking|frying|baking|boiling)\s*\)/gi, " ");
  return [
    ...new Set(
      [normalize(clean), ...clean.split("/").map(normalize)].filter(Boolean),
    ),
  ];
}
export interface Pack {
  dimension: string;
  amount: number;
}
// A one-piece sale package may explicitly describe its approximate weight.
// Require the source weight to equal the range midpoint, with at most ±10% variation.
// This identifies a package; it does not convert or rescale delivered stock.
export function pieceWeightEvidence(
  source: Pack | undefined,
  target: Pack | undefined,
  label: unknown,
): string | undefined {
  if (
    source?.dimension !== "mass" ||
    target?.dimension !== "piece" ||
    target.amount !== 1 ||
    typeof label !== "string"
  )
    return;
  const range = label
    .normalize("NFKC")
    .trim()
    .match(
      /^(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*(g|gm|grams?|kg|kilograms?)$/i,
    );
  if (!range) return;
  const lower = pack(Number(range[1]), range[3]);
  const upper = pack(Number(range[2]), range[3]);
  if (!lower || !upper || lower.amount > upper.amount) return;
  const midpoint = (lower.amount + upper.amount) / 2;
  if (
    Math.abs(midpoint - source.amount) > 1e-8 ||
    (upper.amount - lower.amount) / 2 > source.amount * 0.1
  )
    return;
  return `One-piece catalogue package explicitly weighs ${label.trim()}; its midpoint equals the farmer package weight. Delivered Quantity is added without rescaling.`;
}
export function pack(size: unknown, unit: unknown): Pack | undefined {
  if (
    size === undefined ||
    size === null ||
    size === "" ||
    unit === undefined ||
    unit === null
  )
    return;
  const n =
    typeof size === "number"
      ? size
      : /^\d+(?:\.\d+)?$/.test(String(size).trim())
        ? Number(size)
        : NaN;
  const u = normalize(String(unit));
  const units: Record<string, [string, number]> = {
    kg: ["mass", 1000],
    g: ["mass", 1],
    l: ["volume", 1000],
    ml: ["volume", 1],
    piece: ["piece", 1],
    bundle: ["bundle", 1],
    punnet: ["punnet", 1],
  };
  const x = units[u];
  if (!x || !Number.isFinite(n) || n <= 0) return;
  return { dimension: x[0], amount: n * x[1] };
}
export function namedPacks(name: string): Pack[] {
  return [
    ...normalize(name).matchAll(/\b(\d+(?:\.\d+)?)(g|ml|\s+piece)\b/g),
  ].map((m) => ({
    dimension: m[2] === "g" ? "mass" : m[2] === "ml" ? "volume" : "piece",
    amount: Number(m[1]),
  }));
}
