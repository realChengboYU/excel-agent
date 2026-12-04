import type { Row } from "./table";

export interface CsvImportOptions {
  delimiter: string;
  encoding: string;
  has_header: boolean;
}

export interface CsvImportResult {
  columns: string[];
  rows: Row[];
}

/** Upload a CSV file to the backend, which parses it with the chosen style. */
export async function importCsv(
  file: File,
  opts: CsvImportOptions
): Promise<CsvImportResult> {
  const form = new FormData();
  form.append("file", file);
  form.append("delimiter", opts.delimiter);
  form.append("encoding", opts.encoding);
  form.append("has_header", String(opts.has_header));

  const res = await fetch("/api/csv/import", { method: "POST", body: form });
  if (!res.ok) throw new Error(`csv import failed: ${res.status}`);
  return res.json();
}
