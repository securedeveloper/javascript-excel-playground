// The playground's settings: what the URL, the history and the code generator
// all describe. File contents are never part of it (they stay in memory only).

export type Tab = "read" | "write" | "csv";
export const TABS: readonly Tab[] = ["read", "write", "csv"];

export type Delimiter = "auto" | "," | ";" | "\t" | "|";

export interface ReadSettings {
  styles: boolean;
  formulas: boolean;
  dates: "date" | "serial";
  richText: "runs" | "plain";
  /** Also return the stored `<v>` text of number and date cells as `cell.rawText`. */
  rawText: boolean;
  /** 0 = no limit. */
  maxRows: number;
  /** Locale for displayed (number-formatted) text in the grid. */
  locale: string;
  /** Time zone for dates without one. */
  dateZone: "local" | "utc";
  /** Sheets to parse, by name or 0-based index, separated by commas. Empty = all. */
  sheets: string;
  /** limits.maxCells; 0 = the library default. */
  maxCells: number;
  /** limits.maxColumns; 0 = the library default. */
  maxColumns: number;
  /** limits.maxTotalTextLength; 0 = the library default. */
  maxTotalTextLength: number;
  /** limits.maxSheets; 0 = the library default. */
  maxSheets: number;
}

export interface CsvParseSettings {
  delimiter: Delimiter;
  /** For delimiter "auto": the characters to choose from, in order, separated by spaces ("tab" is TAB). Empty = the built-in set. */
  delimiterCandidates: string;
  inferTypes: boolean;
  skipEmptyLines: boolean;
  mode: "lenient" | "strict";
  encoding: string;
  /** Warnings kept before the cap applies; 0 = the library default (1,000). */
  maxWarnings: number;
  /** 0 = no limit. */
  maxRows: number;
  /** Fields in one record; 0 = the library default. */
  maxColumns: number;
  /** Longest field in characters; 0 = the library default. */
  maxCellTextLength: number;
  /** false: parse and check every record but keep none. */
  keepRows: boolean;
  /** Files only: refuse text with control characters that text files do not contain. */
  rejectBinary: boolean;
  /** Files only: largest input in bytes; 0 = no limit. */
  maxInputBytes: number;
}

export interface CsvWriteSettings {
  delimiter: "," | ";" | "\t" | "|";
  newline: "\r\n" | "\n";
  quote: "auto" | "all";
  bom: boolean;
  escapeFormulas: boolean;
}

export interface WriteSettings {
  sheetName: string;
  freezeHeader: boolean;
  autoFilter: boolean;
  autoWidth: boolean;
  totals: boolean;
  /** RRGGBB, or "" for no header fill. */
  headerFill: string;
  banded: boolean;
  /** fromDatasets: where blocks after the first go, when the JSON is an array of datasets. */
  placement: "below" | "right";
  /** fromDatasets: empty rows or columns between blocks. */
  gap: number;
  compression: "deflate" | "store";
}

export interface Settings {
  tab: Tab;
  worker: boolean;
  read: ReadSettings;
  csvParse: CsvParseSettings;
  csvWrite: CsvWriteSettings;
  write: WriteSettings;
  /** The dataset JSON of the Write tab. */
  dataset: string;
  /** The CSV text of the CSV tab. */
  csvText: string;
}

export const LOCALES = ["en-US", "en-GB", "de-DE", "fr-FR", "ja-JP"] as const;

export const ENCODINGS = ["utf-8", "auto", "utf-16le", "windows-1252", "iso-8859-1"] as const;

export const DEFAULT_READ: ReadSettings = { styles: true, formulas: true, dates: "date", richText: "runs", rawText: false, maxRows: 0, locale: "en-US", dateZone: "local", sheets: "", maxCells: 0, maxColumns: 0, maxTotalTextLength: 0, maxSheets: 0 };
export const DEFAULT_CSV_PARSE: CsvParseSettings = {
  delimiter: "auto",
  delimiterCandidates: "",
  inferTypes: true,
  skipEmptyLines: false,
  mode: "lenient",
  encoding: "utf-8",
  maxWarnings: 0,
  maxRows: 0,
  maxColumns: 0,
  maxCellTextLength: 0,
  keepRows: true,
  rejectBinary: false,
  maxInputBytes: 0,
};
export const DEFAULT_CSV_WRITE: CsvWriteSettings = { delimiter: ",", newline: "\r\n", quote: "auto", bom: true, escapeFormulas: true };
export const DEFAULT_WRITE: WriteSettings = {
  sheetName: "Dataset",
  freezeHeader: true,
  autoFilter: true,
  autoWidth: true,
  totals: true,
  headerFill: "DDEBF7",
  banded: false,
  placement: "below",
  gap: 1,
  compression: "deflate",
};

export function defaultSettings(dataset: string, csvText: string): Settings {
  return {
    tab: "read",
    worker: false,
    read: { ...DEFAULT_READ },
    csvParse: { ...DEFAULT_CSV_PARSE },
    csvWrite: { ...DEFAULT_CSV_WRITE },
    write: { ...DEFAULT_WRITE },
    dataset,
    csvText,
  };
}

/** Largest value a limit field accepts (2^31 - 1). */
export const MAX_LIMIT = 2_147_483_647;

/** Longest dataset or CSV text kept in a shared URL, in characters. */
export const MAX_URL_TEXT = 4000;

type Plain = Record<string, unknown>;

/** The fields of `value` that differ from `base`, one level deep for nested objects. */
function diff(value: Plain, base: Plain): Plain {
  const out: Plain = {};
  for (const [k, v] of Object.entries(value)) {
    const b = base[k];
    if (v && typeof v === "object" && b && typeof b === "object") {
      const d = diff(v as Plain, b as Plain);
      if (Object.keys(d).length) out[k] = d;
    } else if (v !== b) out[k] = v;
  }
  return out;
}

function toBase64Url(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let bin = "";
  for (const b of bytes) bin += String.fromCharCode(b);
  return btoa(bin).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function fromBase64Url(s: string): string {
  const b64 = s.replace(/-/g, "+").replace(/_/g, "/");
  const bin = atob(b64 + "=".repeat((4 - (b64.length % 4)) % 4));
  return new TextDecoder().decode(Uint8Array.from(bin, (c) => c.charCodeAt(0)));
}

/** The query string for `settings`: only what differs from `defaults`. Long texts are left out. */
export function encodeSettings(settings: Settings, defaults: Settings): string {
  const d = diff(settings as unknown as Plain, defaults as unknown as Plain);
  for (const key of ["dataset", "csvText"] as const) {
    if (typeof d[key] === "string" && (d[key] as string).length > MAX_URL_TEXT) delete d[key];
  }
  const params = new URLSearchParams();
  if (d.tab) params.set("tab", String(d.tab));
  delete d.tab;
  if (Object.keys(d).length) params.set("s", toBase64Url(JSON.stringify(d)));
  return params.toString();
}

const pick = <T>(value: unknown, allowed: readonly T[], fallback: T): T => (allowed.includes(value as T) ? (value as T) : fallback);
const bool = (value: unknown, fallback: boolean): boolean => (typeof value === "boolean" ? value : fallback);
/** A whole number in 0..max, else the fallback. */
const int = (value: unknown, max: number, fallback: number): number => (typeof value === "number" && Number.isInteger(value) && value >= 0 && value <= max ? value : fallback);
const str = (value: unknown, fallback: string, max = 100_000): string => (typeof value === "string" && value.length <= max ? value : fallback);

/**
 * Settings from a query string, validated field by field against `defaults`:
 * a URL is user input, so anything unexpected falls back to the default.
 */
export function decodeSettings(query: string, defaults: Settings): Settings {
  const params = new URLSearchParams(query);
  let raw: Plain = {};
  const s = params.get("s");
  if (s) {
    try {
      const parsed: unknown = JSON.parse(fromBase64Url(s));
      if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) raw = parsed as Plain;
    } catch {
      raw = {};
    }
  }
  const obj = (v: unknown): Plain => (v && typeof v === "object" && !Array.isArray(v) ? (v as Plain) : {});
  const r = obj(raw.read);
  const cp = obj(raw.csvParse);
  const cw = obj(raw.csvWrite);
  const w = obj(raw.write);
  const D = defaults;
  const fill = typeof w.headerFill === "string" && /^([0-9a-fA-F]{6})?$/.test(w.headerFill) ? w.headerFill.toUpperCase() : D.write.headerFill;
  return {
    tab: pick(params.get("tab"), TABS, D.tab),
    worker: bool(raw.worker, D.worker),
    read: {
      styles: bool(r.styles, D.read.styles),
      formulas: bool(r.formulas, D.read.formulas),
      dates: pick(r.dates, ["date", "serial"] as const, D.read.dates),
      richText: pick(r.richText, ["runs", "plain"] as const, D.read.richText),
      rawText: bool(r.rawText, D.read.rawText),
      maxRows: int(r.maxRows, 1_048_576, D.read.maxRows),
      locale: pick(r.locale, LOCALES as readonly string[], D.read.locale),
      dateZone: pick(r.dateZone, ["local", "utc"] as const, D.read.dateZone),
      sheets: str(r.sheets, D.read.sheets, 200),
      maxCells: int(r.maxCells, MAX_LIMIT, D.read.maxCells),
      maxColumns: int(r.maxColumns, 16_384, D.read.maxColumns),
      maxTotalTextLength: int(r.maxTotalTextLength, MAX_LIMIT, D.read.maxTotalTextLength),
      maxSheets: int(r.maxSheets, 10_000, D.read.maxSheets),
    },
    csvParse: {
      delimiter: pick(cp.delimiter, ["auto", ",", ";", "\t", "|"] as const, D.csvParse.delimiter),
      delimiterCandidates: typeof cp.delimiterCandidates === "string" && cp.delimiterCandidates.length <= 100 ? cp.delimiterCandidates : D.csvParse.delimiterCandidates,
      inferTypes: bool(cp.inferTypes, D.csvParse.inferTypes),
      skipEmptyLines: bool(cp.skipEmptyLines, D.csvParse.skipEmptyLines),
      mode: pick(cp.mode, ["lenient", "strict"] as const, D.csvParse.mode),
      encoding: pick(cp.encoding, ENCODINGS as readonly string[], D.csvParse.encoding),
      maxWarnings: int(cp.maxWarnings, 1_000_000, D.csvParse.maxWarnings),
      maxRows: int(cp.maxRows, MAX_LIMIT, D.csvParse.maxRows),
      maxColumns: int(cp.maxColumns, 1_048_576, D.csvParse.maxColumns),
      maxCellTextLength: int(cp.maxCellTextLength, MAX_LIMIT, D.csvParse.maxCellTextLength),
      keepRows: bool(cp.keepRows, D.csvParse.keepRows),
      rejectBinary: bool(cp.rejectBinary, D.csvParse.rejectBinary),
      maxInputBytes: int(cp.maxInputBytes, MAX_LIMIT, D.csvParse.maxInputBytes),
    },
    csvWrite: {
      delimiter: pick(cw.delimiter, [",", ";", "\t", "|"] as const, D.csvWrite.delimiter),
      newline: pick(cw.newline, ["\r\n", "\n"] as const, D.csvWrite.newline),
      quote: pick(cw.quote, ["auto", "all"] as const, D.csvWrite.quote),
      bom: bool(cw.bom, D.csvWrite.bom),
      escapeFormulas: bool(cw.escapeFormulas, D.csvWrite.escapeFormulas),
    },
    write: {
      // Bounded in code points, as the library counts sheet names; the library validates the rest.
      sheetName: typeof w.sheetName === "string" && [...w.sheetName].length <= 31 ? w.sheetName : D.write.sheetName,
      freezeHeader: bool(w.freezeHeader, D.write.freezeHeader),
      autoFilter: bool(w.autoFilter, D.write.autoFilter),
      autoWidth: bool(w.autoWidth, D.write.autoWidth),
      totals: bool(w.totals, D.write.totals),
      headerFill: fill,
      banded: bool(w.banded, D.write.banded),
      placement: pick(w.placement, ["below", "right"] as const, D.write.placement),
      gap: typeof w.gap === "number" && Number.isInteger(w.gap) && w.gap >= 0 && w.gap <= 20 ? w.gap : D.write.gap,
      compression: pick(w.compression, ["deflate", "store"] as const, D.write.compression),
    },
    dataset: str(raw.dataset, D.dataset),
    csvText: str(raw.csvText, D.csvText),
  };
}
