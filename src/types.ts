import type * as XLSX from "xlsx";
export type Field =
  | "name"
  | "sale"
  | "mrp"
  | "stock"
  | "delivered"
  | "size"
  | "packageLabel"
  | "unit"
  | "category"
  | "brand"
  | "sku"
  | "id"
  | "barcode"
  | "deliveryId"
  | "packs";
export type Status = "MATCHED" | "AMBIGUOUS" | "UNMATCHED" | "INVALID";
export type Strategy = "identifier" | "exact" | "tokens" | "fuzzy" | "none";
export interface RecordRow {
  row: number;
  sheet: string;
  name: string;
  values: Partial<Record<Field, unknown>>;
  raw: Record<string, unknown>;
}
export interface Candidate {
  row: number;
  name: string;
  score: number;
  reason: string;
}
export interface Result {
  source: RecordRow;
  target?: RecordRow;
  status: Status;
  strategy: Strategy;
  score?: number;
  reason: string;
  alternatives: Candidate[];
}
export interface Change {
  result: Result;
  oldSale: unknown;
  oldMrp: unknown;
  oldStock: number;
  sale: number;
  mrp: number;
  delivered: number;
  newStock: number;
}
export interface Table {
  workbook: XLSX.WorkBook;
  bytes: Buffer;
  format: "xlsx" | "xls";
  sheet: string;
  columns: Partial<Record<Field, number>>;
  rows: RecordRow[];
  emptyRows: number;
  headerRow: number;
}
export interface Options {
  products: string;
  farmer: string;
  output: string;
  threshold: number;
  margin: number;
  reviewThreshold: number;
  dryRun: boolean;
  productsSheet?: string;
  farmerSheet?: string;
  config?: string;
}
export interface ColumnConfig {
  products?: Partial<Record<Field, string>>;
  farmer?: Partial<Record<Field, string>>;
}
