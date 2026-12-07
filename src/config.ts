import { z } from "zod";
export const optionsSchema = z
  .object({
    products: z.string().min(1),
    farmer: z.string().min(1),
    output: z.string().min(1),
    threshold: z.coerce.number().min(0.8).max(1).default(0.92),
    margin: z.coerce.number().min(0.01).max(1).default(0.08),
    reviewThreshold: z.coerce.number().min(0.3).max(1).default(0.65),
    dryRun: z.boolean().default(false),
    productsSheet: z.string().optional(),
    farmerSheet: z.string().optional(),
    config: z.string().optional(),
  })
  .refine(
    (o) => o.reviewThreshold <= o.threshold,
    "Review threshold must not exceed automatic threshold",
  );
const mapping = z
  .object(
    Object.fromEntries(
      [
        "name",
        "sale",
        "mrp",
        "stock",
        "delivered",
        "size",
        "packageLabel",
        "unit",
        "category",
        "brand",
        "sku",
        "id",
        "barcode",
        "deliveryId",
        "packs",
      ].map((k) => [k, z.string().min(1).optional()]),
    ),
  )
  .strict();
export const columnConfigSchema = z
  .object({ products: mapping.optional(), farmer: mapping.optional() })
  .strict();
