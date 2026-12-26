// The generated code must do what the page does: the options a snippet spells out,
// run through the real library, give the same result as the playground's own run.
import { fromDataset, toUint8Array, type Workbook } from "javascript-excel";
import { parseCsv, readCsv } from "javascript-excel/csv";
import { read } from "javascript-excel/read";
import { describe, expect, it } from "vitest";
import { csvSnippet, readSnippet, writeSnippet } from "../src/lib/codegen";
import { parseCsvText, readFile } from "../src/lib/engine";
import { CSV_SAMPLES, SAMPLE_DATASET_JSON, sampleXlsx } from "../src/lib/samples";
import { defaultSettings, type CsvParseSettings, type ReadSettings, type Settings } from "../src/lib/state";

const BASE = defaultSettings(SAMPLE_DATASET_JSON, CSV_SAMPLES[0]!.text);

/** The options object passed as the second argument of `fn(arg, { ... })` in `code`, evaluated; `{}` when there is none. */
function optionsOf(code: string, call: string): Record<string, unknown> {
  const at = code.indexOf(call);
  expect(at, `${call} in the snippet`).toBeGreaterThanOrEqual(0);
  const rest = code.slice(at + call.length);
  if (rest.startsWith(")")) return {};
  expect(rest.startsWith(", {")).toBe(true);
  let depth = 0;
  let end = -1;
  for (let i = 2; i < rest.length; i++) {
    if (rest[i] === "{") depth++;
    else if (rest[i] === "}" && --depth === 0) {
      end = i + 1;
      break;
    }
  }
  return new Function(`return (${rest.slice(2, end)});`)() as Record<string, unknown>;
}

const main = (files: Array<{ code: string }>): string => files.at(-1)!.code;

/** Runs `f`; a thrown library error is compared by its code. */
async function outcome<T>(f: () => T | Promise<T>): Promise<{ ok: T } | { error: string }> {
  try {
    return { ok: await f() };
  } catch (e) {
    return { error: (e as { code?: string }).code ?? (e as Error).message };
  }
}

const withCsv = (c: Partial<CsvParseSettings>): Settings => ({ ...BASE, tab: "csv", csvParse: { ...BASE.csvParse, ...c } });
const withRead = (r: Partial<ReadSettings>): Settings => ({ ...BASE, read: { ...BASE.read, ...r } });

function product<T extends Record<string, readonly unknown[]>>(axes: T): Array<{ [K in keyof T]: T[K][number] }> {
  let out: Array<Record<string, unknown>> = [{}];
  for (const [k, values] of Object.entries(axes)) out = out.flatMap((o) => values.map((v) => ({ ...o, [k]: v })));
  return out as Array<{ [K in keyof T]: T[K][number] }>;
}

// Every combination of the CSV parse controls that change the rows, plus each limit on its own.
const CSV_COMBOS: Array<Partial<CsvParseSettings>> = [
  ...product({ inferTypes: [true, false], skipEmptyLines: [true, false], mode: ["lenient", "strict"], delimiter: ["auto", ",", ";"], keepRows: [true, false] } as const),
  { delimiterCandidates: "; tab" },
  { maxWarnings: 1 },
  { maxRows: 2 },
  { maxColumns: 2 },
  { maxCellTextLength: 3 },
];

describe("generated CSV code matches the page", () => {
  it("spells out inferTypes: true, which the page uses by default but the library does not", () => {
    expect(BASE.csvParse.inferTypes).toBe(true);
    expect(main(csvSnippet({ ...BASE, tab: "csv" }).files)).toContain("parseCsv(text, {\n    inferTypes: true,\n  })");
    expect(main(readSnippet(BASE, "csv").files)).toContain("readCsv(file, {\n    inferTypes: true,\n  })");
  });

  it.each(CSV_SAMPLES.map((s) => [s.id, s.text] as const))("parseCsv with the snippet's options gives the page's rows (%s)", async (_id, text) => {
    for (const combo of CSV_COMBOS) {
      const s = { ...withCsv(combo), csvText: text };
      for (const worker of [false, true]) {
        const opts = optionsOf(main(csvSnippet({ ...s, worker }).files), worker ? "excel.parseCsv(text" : "parseCsv(text");
        const code = await outcome(() => parseCsv(text, opts));
        const page = await outcome(async () => (await parseCsvText(text, s.csvParse, false)).result);
        expect(code, JSON.stringify(combo)).toEqual(page);
      }
    }
  });

  it("readCsv with the snippet's options gives the page's workbook rows", async () => {
    const combos: Array<Partial<CsvParseSettings>> = [...CSV_COMBOS, { encoding: "auto" }, { encoding: "windows-1252" }, { rejectBinary: true }, { maxInputBytes: 10 }];
    const files: Array<[string, Uint8Array]> = [
      ...CSV_SAMPLES.map((s) => [s.id, new TextEncoder().encode(s.text)] as [string, Uint8Array]),
      ["latin1", Uint8Array.from([0x6e, 0x61, 0x6d, 0x65, 0x0a, 0x4a, 0xfc, 0x72, 0x67, 0x65, 0x6e, 0x0a])],
      ["binary", Uint8Array.from([0x61, 0x2c, 0x62, 0x0a, 0x00, 0x01, 0x02, 0x0a])],
    ];
    for (const [id, bytes] of files) {
      for (const combo of combos) {
        const s = withCsv(combo);
        const opts = optionsOf(main(readSnippet(s, "csv").files), "readCsv(file");
        const code = await outcome(async () => (await readCsv(new Blob([bytes as BlobPart]), opts)).rows);
        const page = await outcome(async () => (await readFile(`${id}.csv`, new Blob([bytes as BlobPart]), { read: s.read, csvParse: s.csvParse, worker: false })).result.workbook.sheets[0]!.rows);
        expect(code, `${id} ${JSON.stringify(combo)}`).toEqual(page);
      }
    }
  });
});

describe("generated read code matches the page", () => {
  const READ_COMBOS: Array<Partial<ReadSettings>> = [
    ...product({ styles: [true, false], formulas: [true, false], dates: ["date", "serial"], richText: ["runs", "plain"], rawText: [true, false] } as const),
    { maxRows: 3 },
    { dateZone: "utc" },
    { sheets: "Sales" },
    { sheets: "1, Hidden" },
    { maxCells: 10 },
    { maxColumns: 2 },
    { maxTotalTextLength: 5 },
    { maxSheets: 1 },
  ];

  it("read with the snippet's options gives the page's workbook", async () => {
    const bytes = await sampleXlsx();
    for (const combo of READ_COMBOS) {
      const s = withRead(combo);
      const opts = optionsOf(main(readSnippet(s).files), "await read(file");
      const code = await outcome(async () => (await read(bytes, opts)).workbook);
      const page = await outcome(async () => (await readFile("sample.xlsx", bytes, { read: s.read, csvParse: s.csvParse, worker: false })).result.workbook);
      expect(code, JSON.stringify(combo)).toEqual(page);
    }
  });

  it("dateZone changes the dates, in the page and in the code alike", async () => {
    // Local noon is written as the wall-clock time 12:00; read with dateZone 'utc' it is 12:00 UTC.
    const bytes = await toUint8Array({ sheets: [fromDataset({ columns: [{ key: "d", title: "When", type: "date" }], data: [{ d: new Date(2024, 0, 15, 12) }] })] });
    const dates = (wb: Workbook) => { const c = wb.sheets[0]!.rows[1]![0]; return c && typeof c === "object" && "value" in c ? c.value : c; };
    const local = (await readFile("d.xlsx", bytes, { read: BASE.read, csvParse: BASE.csvParse, worker: false })).result.workbook;
    const utcSettings = withRead({ dateZone: "utc" });
    const utc = (await readFile("d.xlsx", bytes, { read: utcSettings.read, csvParse: BASE.csvParse, worker: false })).result.workbook;
    const fromCode = (await read(bytes, optionsOf(main(readSnippet(utcSettings).files), "await read(file"))).workbook;
    expect(dates(fromCode)).toEqual(dates(utc));
    expect((dates(utc) as Date).toISOString()).toBe("2024-01-15T12:00:00.000Z");
    expect((dates(local) as Date).getTime()).toBe(new Date(2024, 0, 15, 12).getTime());
  });
});

describe("each new control reaches the generated code", () => {
  const readCode = (r: Partial<ReadSettings>) => main(readSnippet(withRead(r)).files);
  const readCsvCode = (c: Partial<CsvParseSettings>) => main(readSnippet(withCsv(c), "csv").files);
  const csvCode = (c: Partial<CsvParseSettings>) => main(csvSnippet(withCsv(c)).files);

  it.each([
    ["maxCells", { maxCells: 5000 }, "limits: {\n      maxCells: 5000,\n    },"],
    ["maxColumns", { maxColumns: 64 }, "maxColumns: 64,"],
    ["maxTotalTextLength", { maxTotalTextLength: 100000 }, "maxTotalTextLength: 100000,"],
    ["maxSheets", { maxSheets: 3 }, "maxSheets: 3,"],
    ["dateZone", { dateZone: "utc" }, "dateZone: 'utc',"],
    ["sheets", { sheets: "Sales, 2" }, "sheets: ['Sales', 2],"],
  ] as Array<[string, Partial<ReadSettings>, string]>)("read: %s", (_name, r, expected) => {
    expect(readCode(r)).toContain(expected);
    expect(readCode({})).not.toContain(expected);
  });

  it.each([
    ["maxRows", { maxRows: 100 }, "maxRows: 100,", true],
    ["maxColumns", { maxColumns: 256 }, "maxColumns: 256,", true],
    ["maxCellTextLength", { maxCellTextLength: 4096 }, "maxCellTextLength: 4096,", true],
    ["keepRows", { keepRows: false }, "keepRows: false,", true],
    ["rejectBinary", { rejectBinary: true }, "rejectBinary: true,", false],
    ["maxInputBytes", { maxInputBytes: 1048576 }, "maxInputBytes: 1048576,", false],
    ["encoding auto", { encoding: "auto" }, "encoding: 'auto',", false],
  ] as Array<[string, Partial<CsvParseSettings>, string, boolean]>)("csv: %s", (_name, c, expected, forText) => {
    expect(readCsvCode(c)).toContain(expected);
    expect(readCsvCode({})).not.toContain(expected);
    // Byte-only options are left out of the text round trip, as the page leaves them out of parseCsv.
    expect(csvCode(c).includes(expected)).toBe(forText);
  });
});

describe("snippet layout", () => {
  it("indents option objects to the call", () => {
    const code = main(csvSnippet({ ...BASE, tab: "csv", csvWrite: { ...BASE.csvWrite, bom: true } }).files);
    expect(code).toContain("return toCsv(rows, {\n    bom: true,\n  });");
    const w = main(writeSnippet({ ...BASE, tab: "write", csvWrite: { ...BASE.csvWrite, delimiter: ";" } }).files);
    expect(w).toContain("download(toCsvBlob(sheet, {\n    delimiter: ';',\n  }), 'dataset.csv');");
  });
});
