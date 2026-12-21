// The messages the page (app.ts) and the worker (worker.ts) send each other, and what tidy.py sends back.
// Types only: nothing here ends up in the built site.

/** The column types tidy.py understands. */
export type ColumnType = "text" | "name" | "email" | "phone" | "postcode" | "date" | "money" | "yesno";

export interface Column {
  name: string;
  type: ColumnType;
}

/** tidy.preview(): a first look at the file. */
export interface Preview {
  sheets: string[];
  header_row: number;
  row_count: number;
  columns: Column[];
  rows: string[][];
}

export interface NeedsCheck {
  row: number;
  column: string;
  value: string;
  problem: string;
}

/** tidy.tidy_bytes(), minus the workbook itself (that comes back separately as an ArrayBuffer). */
export interface TidySummary {
  file_name: string;
  rows_in: number;
  rows_out: number;
  empty_rows: number;
  duplicates: number;
  changes: number;
  sorted_by: string[];
  needs_check: NeedsCheck[];
  column_types: Record<string, ColumnType>;
}

export type Failure = { ok: false; error: string };
export type PreviewResult = ({ ok: true } & Preview) | Failure;
export type TidyResult = ({ ok: true } & TidySummary) | Failure;

export interface PreviewOptions {
  sheet: string | null;
}

export interface TidyOptions {
  sheet: string | null;
  /** Each entry is "Column:asc" or "Column:desc". */
  sort: string[];
  /** Column to spot repeated customers by; "" means only remove exact copies. */
  dedupe_on: string;
  day_first: boolean;
  /** Only the columns whose type the person changed. */
  types: Record<string, ColumnType>;
}

// ---------------------------------------------------------------- page -> worker
export type ToWorker =
  | { type: "init" }
  | { type: "preview"; id: number; name: string; bytes: ArrayBuffer; options: PreviewOptions }
  | { type: "tidy"; id: number; name: string; bytes: ArrayBuffer; options: TidyOptions };

// ---------------------------------------------------------------- worker -> page
export type FromWorker =
  | { type: "progress"; text: string; step: number }
  | { type: "ready" }
  | { type: "result"; id: number; result: PreviewResult | TidyResult; xlsx?: ArrayBuffer; detail?: string };

export type ResultMessage = Extract<FromWorker, { type: "result" }>;
