import {
  aliases,
  namedPacks,
  normalize,
  pack,
  pieceWeightEvidence,
  tokenKey,
} from "./normalizer";
import type { Candidate, Options, RecordRow, Result, Strategy } from "./types";

// Normalized Levenshtein similarity; deterministic and symmetric, without substring inflation.
export function similarity(a: string, b: string): number {
  if (a === b) return 1;
  if (!a || !b) return 0;
  let previous = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    const next = [i];
    for (let j = 1; j <= b.length; j++)
      next[j] = Math.min(
        next[j - 1]! + 1,
        previous[j]! + 1,
        previous[j - 1]! + (a[i - 1] === b[j - 1] ? 0 : 1),
      );
    previous = next;
  }
  return 1 - previous[b.length]! / Math.max(a.length, b.length);
}
function nameScore(a: string, b: string): number {
  const x = normalize(a).split(" "),
    y = normalize(b).split(" ");
  const coverage = (from: string[], to: string[]) =>
    from.reduce(
      (sum, t) => sum + Math.max(...to.map((u) => similarity(t, u))),
      0,
    ) / from.length;
  const score =
    0.5 * similarity(tokenKey(a), tokenKey(b)) +
    0.5 * Math.min(coverage(x, y), coverage(y, x));
  const short = x.length <= y.length ? x : y,
    long = x.length <= y.length ? y : x;
  // Complete multiword containment is useful for review, never sufficient by itself to apply.
  return short.length >= 2 && short.every((t) => long.includes(t))
    ? Math.max(score, 0.8)
    : score;
}
function attributeIssue(a: RecordRow, b: RecordRow): string | undefined {
  const ap = pack(a.values.size, a.values.unit) ?? namedPacks(a.name)[0];
  const bp = pack(b.values.size, b.values.unit) ?? namedPacks(b.name)[0];
  if (!ap && bp)
    return "Farmer package size/unit is absent; cannot validate catalogue variant";
  if (ap && !bp) return "Catalogue package size/unit cannot be validated";
  if (
    ap &&
    bp &&
    (ap.dimension !== bp.dimension || Math.abs(ap.amount - bp.amount) > 1e-8) &&
    !pieceWeightEvidence(ap, bp, b.values.packageLabel)
  )
    return "Package size or unit differs";
  const protectedWords = [
    "red",
    "green",
    "yellow",
    "black",
    "white",
    "raw",
    "ripe",
    "sweet",
    "unsweetened",
    "salted",
    "unsalted",
    "organic",
    "dried",
    "powder",
    "whole",
    "split",
  ];
  const at = normalize(a.name).split(" "),
    bt = normalize(b.name).split(" ");
  if (protectedWords.some((w) => at.includes(w) !== bt.includes(w)))
    return "Distinguishing variant differs or is unspecified";
  if (
    a.values.brand &&
    b.values.brand &&
    normalize(String(a.values.brand)) !== normalize(String(b.values.brand))
  )
    return "Brand differs";
  // Categories in different exports are often different taxonomy levels; shared broad category is accepted.
  if (a.values.category && b.values.category) {
    const ac = normalize(String(a.values.category)),
      bc = normalize(String(b.values.category));
    if (
      ac !== bc &&
      !bc.includes(ac) &&
      !ac.includes(bc) &&
      !/veggies.*fruits/.test(bc)
    )
      return "Category differs; taxonomy needs review";
  }
  return;
}
export function match(
  source: RecordRow,
  catalogue: RecordRow[],
  options: Pick<Options, "threshold" | "margin" | "reviewThreshold">,
): Result {
  const base = {
    source,
    strategy: "none" as Strategy,
    alternatives: [] as Candidate[],
  };
  const identifiers = (["sku", "barcode", "id"] as const).filter(
    (k) => source.values[k] != null && String(source.values[k]).trim() !== "",
  );
  let pool = catalogue;
  let identifier = false;
  if (identifiers.length) {
    const sets = identifiers.map((k) =>
      catalogue.filter(
        (c) =>
          c.values[k] != null &&
          String(c.values[k]).trim() === String(source.values[k]).trim(),
      ),
    );
    const populated = sets.filter((s) => s.length);
    if (populated.length > 0 && populated.length < sets.length)
      return {
        ...base,
        status: "INVALID",
        reason:
          "Some supplied identifiers match but others do not; identifiers are inconsistent",
      };
    if (populated.length) {
      pool = catalogue.filter((c) => populated.every((s) => s.includes(c)));
      identifier = true;
      if (!pool.length)
        return {
          ...base,
          status: "INVALID",
          reason: "Shared identifiers point to different catalogue rows",
        };
    } else
      return {
        ...base,
        status: "UNMATCHED",
        reason:
          "Supplied identifiers do not exist in the catalogue; name fallback disabled",
      };
  }
  const ranked = pool
    .filter((c) => c.name.trim())
    .map((target) => {
      const aa = aliases(source.name),
        bb = aliases(target.name);
      const exact = aa.some((a) => bb.includes(a));
      const tokens = aa.some((a) =>
        bb.some((b) => tokenKey(a) === tokenKey(b)),
      );
      const score = identifier
        ? 1
        : exact || tokens
          ? 1
          : Math.max(...aa.flatMap((a) => bb.map((b) => nameScore(a, b))));
      return {
        target,
        score,
        strategy: (identifier
          ? "identifier"
          : exact
            ? "exact"
            : tokens
              ? "tokens"
              : "fuzzy") as Strategy,
        issue: attributeIssue(source, target),
      };
    })
    .sort((a, b) => b.score - a.score || a.target.row - b.target.row);
  const eligible = ranked.filter((c) => !c.issue);
  const best = eligible[0],
    second = eligible[1];
  const candidate = (c: (typeof ranked)[number]): Candidate => ({
    row: c.target.row,
    name: c.target.name,
    score: c.score,
    reason: c.issue ?? "Compatible recorded attributes",
  });
  if (identifier && ranked.some((c) => c.issue))
    return {
      ...base,
      strategy: "identifier",
      status: "AMBIGUOUS",
      reason: "Identifier matched but attributes conflict",
      alternatives: ranked.slice(0, 5).map(candidate),
    };
  if (
    best &&
    best.score >= options.threshold &&
    (!second || best.score - second.score >= options.margin)
  ) {
    // A contradictory high-scoring alternative is not a reason to accept a weaker name.
    const contradictory = ranked.find(
      (c) => c.issue && c.score > best.score + options.margin,
    );
    if (!contradictory)
      return {
        ...base,
        target: best.target,
        status: "MATCHED",
        strategy: best.strategy,
        score: best.score,
        reason:
          "Unique match with compatible recorded attributes and sufficient confidence margin. " +
          (pieceWeightEvidence(
            pack(source.values.size, source.values.unit),
            pack(best.target.values.size, best.target.values.unit),
            best.target.values.packageLabel,
          ) ?? ""),
      };
  }
  const plausible = ranked.filter((c) => c.score >= options.reviewThreshold);
  if (plausible.length)
    return {
      ...base,
      status: "AMBIGUOUS",
      strategy: plausible[0]!.strategy,
      score: plausible[0]!.score,
      reason: plausible.every((c) => c.issue)
        ? "Similar names exist but package/unit/brand/category conflicts prevent updating"
        : best && best.score >= options.threshold
          ? "Multiple plausible catalogue candidates; insufficient confidence margin"
          : "Name similarity is insufficient for an automatic update",
      alternatives: plausible.slice(0, 5).map(candidate),
    };
  return {
    ...base,
    status: "UNMATCHED",
    reason: "No catalogue candidate reaches the review threshold",
  };
}
