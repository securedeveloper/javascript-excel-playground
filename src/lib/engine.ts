// Calls into javascript-excel, on the main thread or in a Web Worker, timed.
import { fromDataset, fromDatasets, isExcelError, toUint8Array, type CellInput, type Dataset, type DatasetBlock, type DatasetOptions, type ExcelWarning, type Progress, type Sheet, type Style, type Workbook } from "javascript-excel";
import { parseCsv, readCsv, toCsv, type CsvParseOptions, type CsvParseResult, type CsvReadOptions, type CsvWriteOptions } from "javascript-excel/csv";
import { read, type ReadOptions } from "javascript-excel/read";
import { createWorkerClient, type WorkerClient } from "javascript-excel/worker";
import type { CsvParseSettings, CsvWriteSettings, ReadSettings, WriteSettings } from "./state";

let client: WorkerClient | undefined;
function worker(): WorkerClient {
  client ??= createWorkerClient(new Worker(new URL("../excel.worker.ts", import.meta.url), { type: "module" }));
  return client;
}

export interface Timed<T> {
  result: T;
  ms: number;
  where: "main" | "worker";
}

async function timed<T>(useWorker: boolean, run: () => Promise<T>): Promise<Timed<T>> {
  const started = performance.now();
  const result = await run();
  return { result, ms: performance.now() - started, where: useWorker ? "worker" : "main" };
}

export const isCsvName = (name: string): boolean => /\.(csv|tsv|txt)$/i.test(name);

// The option builders below are the single source for both the playground's own calls and the
// generated code: each returns only what differs from the LIBRARY defaults (not the playground's),
// and the code generator prints the returned object as it is.

export function readOptions(s: ReadSettings): ReadOptions {
  const o: ReadOptions = {};
  const sheets = parseSheets(s.sheets);
  if (sheets.length > 0) o.sheets = sheets;
  if (!s.styles) o.styles = false;
  if (!s.formulas) o.formulas = false;
  if (s.dates !== "date") o.dates = s.dates;
  if (s.dateZone !== "local") o.dateZone = s.dateZone;
  if (s.richText !== "runs") o.richText = s.richText;
  if (s.rawText) o.rawText = true;
  if (s.maxRows > 0) o.maxRows = s.maxRows;
  const limits: NonNullable<ReadOptions["limits"]> = {};
  if (s.maxCells > 0) limits.maxCells = s.maxCells;
  if (s.maxColumns > 0) limits.maxColumns = s.maxColumns;
  if (s.maxTotalTextLength > 0) limits.maxTotalTextLength = s.maxTotalTextLength;
  if (s.maxSheets > 0) limits.maxSheets = s.maxSheets;
  if (Object.keys(limits).length > 0) o.limits = limits;
  return o;
}

/** The sheets field: names or 0-based indexes separated by commas; a whole number is an index. */
export function parseSheets(text: string): Array<string | number> {
  return text
    .split(",")
    .map((t) => t.trim())
    .filter((t) => t !== "")
    .map((t) => (/^\d+$/.test(t) ? Number(t) : t));
}

/** Options for parsing CSV text (parseCsv): no byte-level options, the text is already decoded. */
export function csvTextOptions(s: CsvParseSettings): CsvParseOptions {
  const o: CsvParseOptions = {};
  if (s.delimiter !== "auto") o.delimiter = s.delimiter;
  const candidates = parseCandidates(s.delimiterCandidates);
  if (candidates.list.length > 0 && !candidates.error) o.delimiterCandidates = candidates.list;
  if (s.inferTypes) o.inferTypes = true;
  if (s.skipEmptyLines) o.skipEmptyLines = true;
  if (s.mode !== "lenient") o.mode = s.mode;
  if (s.maxRows > 0) o.maxRows = s.maxRows;
  if (s.maxColumns > 0) o.maxColumns = s.maxColumns;
  if (s.maxCellTextLength > 0) o.maxCellTextLength = s.maxCellTextLength;
  if (s.maxWarnings > 0) o.maxWarnings = s.maxWarnings;
  if (!s.keepRows) o.keepRows = false;
  return o;
}

/** Options for reading a CSV file (readCsv): the text options plus the byte-level ones. */
export function csvParseOptions(s: CsvParseSettings): CsvReadOptions {
  const o: CsvReadOptions = csvTextOptions(s);
  if (s.encoding !== "utf-8") o.encoding = s.encoding;
  if (s.rejectBinary) o.rejectBinary = true;
  if (s.maxInputBytes > 0) o.maxInputBytes = s.maxInputBytes;
  return o;
}

/**
 * The delimiterCandidates field: single characters separated by spaces ("tab" is TAB). The library
 * wants one character each, not CR, LF or the quote, no duplicates; the error says which rule failed.
 */
export function parseCandidates(text: string): { list: string[]; error: string | null } {
  const list = text
    .split(/ +/)
    .filter((t) => t !== "")
    .map((t) => (t.toLowerCase() === "tab" ? "\t" : t));
  for (const c of list) {
    if (c.length !== 1) return { list, error: `"${c}" is not a single character (write tab for TAB)` };
    if (c === '"' || c === "\r" || c === "\n") return { list, error: "A candidate cannot be CR, LF or the quote" };
  }
  if (new Set(list).size !== list.length) return { list, error: "Candidates must be unique" };
  return { list, error: null };
}

/** Options for `toCsv` or `toCsvBlob`, which differ only in their `bom` default (false and true). */
export function csvWriteOptions(s: CsvWriteSettings, target: "toCsv" | "toCsvBlob"): CsvWriteOptions {
  const o: CsvWriteOptions = {};
  if (s.delimiter !== ",") o.delimiter = s.delimiter;
  if (s.newline !== "\r\n") o.newline = s.newline;
  if (s.quote !== "auto") o.quote = s.quote;
  if (s.bom !== (target === "toCsvBlob")) o.bom = s.bom;
  if (!s.escapeFormulas) o.escapeFormulas = false;
  return o;
}

export interface Loaded {
  kind: "xlsx" | "csv";
  name: string;
  size: number;
  workbook: Workbook<CellInput>;
  warnings: ExcelWarning[];
  csv?: Pick<CsvParseResult, "delimiter" | "newline" | "bom">;
}

/** Reads an .xlsx or .csv file into a workbook. */
export async function readFile(
  name: string,
  data: Uint8Array | Blob,
  settings: { read: ReadSettings; csvParse: CsvParseSettings; worker: boolean },
  extra: { signal?: AbortSignal; onProgress?: (p: Progress) => void } = {},
): Promise<Timed<Loaded>> {
  const size = data instanceof Blob ? data.size : data.byteLength;
  const useWorker = settings.worker;
  if (isCsvName(name)) {
    const opts = { ...csvParseOptions(settings.csvParse), ...(extra.signal ? { signal: extra.signal } : {}) };
    return timed(useWorker, async () => {
      const r = useWorker ? await worker().parseCsv(data, opts) : await readCsv(data, opts);
      const sheet: Sheet<CellInput> = { name: sheetNameFor(name), rows: r.rows };
      return { kind: "csv", name, size, workbook: { sheets: [sheet] }, warnings: r.warnings, csv: { delimiter: r.delimiter, newline: r.newline, bom: r.bom } };
    });
  }
  const opts: ReadOptions = { ...readOptions(settings.read), ...extra };
  return timed(useWorker, async () => {
    const r = useWorker ? await worker().read(data, opts) : await read(data, opts);
    return { kind: "xlsx", name, size, workbook: r.workbook, warnings: r.warnings };
  });
}

function sheetNameFor(file: string): string {
  return (
    file
      .replace(/\.[^.]+$/, "")
      .replace(/[\\/?*[\]:]/g, " ")
      .replace(/^'+|'+$/g, "")
      .trim()
      .slice(0, 31) || "CSV"
  );
}

/** Parses CSV text synchronously (main thread) or in the worker. */
export function parseCsvText(text: string, s: CsvParseSettings, useWorker: boolean): Promise<Timed<CsvParseResult>> {
  const opts = csvTextOptions(s);
  return timed(useWorker, async () => (useWorker ? worker().parseCsv(text, opts) : parseCsv(text, opts)));
}

export function csvTextOf(rows: CellInput[][], s: CsvWriteSettings, useWorker: boolean): Promise<Timed<string>> {
  const opts = csvWriteOptions(s, "toCsv");
  return timed(useWorker, async () => (useWorker ? worker().toCsv(rows, opts) : toCsv(rows, opts)));
}

export function datasetOptions(s: WriteSettings, onWarning?: (w: ExcelWarning) => void): DatasetOptions<unknown> {
  const headerStyle: Style = { font: { bold: true }, ...(s.headerFill ? { fill: s.headerFill } : {}) };
  const o: DatasetOptions<unknown> = { name: s.sheetName, freezeHeader: s.freezeHeader, autoFilter: s.autoFilter, autoWidth: s.autoWidth, headerStyle };
  if (s.totals) o.totals = { label: "Total", style: { font: { bold: true } } };
  if (s.banded) {
    const stripe: Style = { fill: "F2F2F2" };
    o.rowStyle = (_row, i) => (i % 2 ? stripe : undefined);
  }
  if (onWarning) o.onWarning = onWarning;
  return o;
}

export interface Built {
  sheet: Sheet;
  warnings: ExcelWarning[];
  /** 1 for a single dataset (fromDataset), n for an array of blocks (fromDatasets). */
  blocks: number;
}

/** The blocks of an array of datasets, with `placement` set on every block after the first. */
export function placeBlocks(datasets: Array<Dataset<unknown>>, placement: WriteSettings["placement"]): Array<DatasetBlock<unknown>> {
  return datasets.map((d, i) => (i === 0 || placement === "below" ? d : { ...d, placement }));
}

/** Parses the dataset JSON and builds a sheet. Throws a readable Error on bad JSON. */
export function buildSheet(json: string, s: WriteSettings): Timed<Built> {
  let dataset: Dataset<unknown> | Array<Dataset<unknown>>;
  try {
    dataset = JSON.parse(json) as Dataset<unknown> | Array<Dataset<unknown>>;
  } catch (e) {
    throw new Error(`The dataset is not valid JSON: ${(e as Error).message}`, { cause: e });
  }
  const started = performance.now();
  const warnings: ExcelWarning[] = [];
  const options = datasetOptions(s, (w) => warnings.push(w));
  if (Array.isArray(dataset)) {
    const sheet = fromDatasets(placeBlocks(dataset, s.placement), { ...options, gap: s.gap });
    return { result: { sheet, warnings, blocks: dataset.length }, ms: performance.now() - started, where: "main" };
  }
  const sheet = fromDataset(dataset, options);
  return { result: { sheet, warnings, blocks: 1 }, ms: performance.now() - started, where: "main" };
}

export function writeXlsx(workbook: Workbook, s: WriteSettings, useWorker: boolean): Promise<Timed<Uint8Array>> {
  const opts = { compression: s.compression };
  return timed(useWorker, async () => (useWorker ? worker().write(workbook, opts) : toUint8Array(workbook, opts)));
}

/** Human-readable error text, with the library's error code when there is one. */
export function describeError(e: unknown): string {
  if (isExcelError(e)) return `${e.code}: ${e.message}`;
  if (e instanceof Error) return e.name === "AbortError" ? "Cancelled." : e.message;
  return String(e);
}

export function formatMs(ms: number): string {
  return ms < 10 ? `${ms.toFixed(2)} ms` : ms < 1000 ? `${ms.toFixed(1)} ms` : `${(ms / 1000).toFixed(2)} s`;
}

export function formatBytes(n: number): string {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KiB`;
  return `${(n / 1024 / 1024).toFixed(1)} MiB`;
}
