import { cellText, type Cell } from "javascript-excel";
import { read } from "javascript-excel/read";
import { formatCell } from "javascript-excel/format";
import { createRenderSheet, mergeAt, renderCell, sheetSettings } from "javascript-excel/render";
import { describe, expect, it } from "vitest";
import { buildSheet, describeError, parseCsvText, readFile } from "../src/lib/engine";
import { CSV_SAMPLES, SAMPLE_DATASET_JSON, SAMPLE_XLSX_NAME, sampleXlsx } from "../src/lib/samples";
import { defaultSettings } from "../src/lib/state";

const S = defaultSettings(SAMPLE_DATASET_JSON, CSV_SAMPLES[0]!.text);

describe("read flow on the built-in sample", () => {
  it("reads sheets, cells, styles, merges and links without warnings", async () => {
    const t = await readFile(SAMPLE_XLSX_NAME, await sampleXlsx(), S);
    expect(t.where).toBe("main");
    expect(t.ms).toBeGreaterThanOrEqual(0);
    const { workbook, warnings, kind } = t.result;
    expect(kind).toBe("xlsx");
    expect(warnings).toEqual([]);
    expect(workbook.sheets.map((s) => [s.name, s.state ?? "visible"])).toEqual([
      ["Sales", "visible"],
      ["Notes", "visible"],
      ["Hidden", "hidden"],
    ]);
    const sales = workbook.sheets[0]!;
    expect(sales.merges).toEqual(["A1:G1", "A9:C9"]);
    expect(sales.view?.freeze).toMatchObject({ rows: 2 });
    expect(sales.autoFilter).toBe("A2:G8");
    const title = sales.rows[0]![0] as Cell;
    expect(title.value).toBe("Quarterly orders");
    expect(title.style?.font).toMatchObject({ bold: true, size: 16 });
    const revenue = sales.rows[2]![5] as Cell;
    expect(revenue).toMatchObject({ value: 777, formula: "D3*E3" });
    expect(sales.rows[2]![2] && (sales.rows[2]![2] as Cell).value).toBeInstanceOf(Date);
    const link = workbook.sheets[1]!.rows[3]![0] as Cell;
    expect(link.hyperlink).toMatchObject({ target: "https://www.npmjs.com/package/javascript-excel" });
  });

  it("gives the render model what the grid draws", async () => {
    const { workbook } = (await readFile(SAMPLE_XLSX_NAME, await sampleXlsx(), { ...S, read: { ...S.read, dates: "serial" } })).result;
    const view = createRenderSheet(workbook, 0, { format: formatCell });
    expect(sheetSettings(view).freeze).toEqual({ rows: 2, cols: 0 });
    expect(mergeAt(view, 0, 3)?.anchor).toEqual({ row: 0, col: 0 });
    expect(renderCell(view, 0, 0)?.merge).toEqual({ rows: 1, cols: 7 });
    expect(renderCell(view, 2, 5)?.text).toBe("$777.00");
    expect(renderCell(view, 2, 2)?.text).toBe("2026-01-12");
    expect(renderCell(view, 1, 0)?.style.background).toEqual({ kind: "solid", color: "#305496" });
    const notes = createRenderSheet(workbook, 1, { format: formatCell });
    expect(renderCell(notes, 6, 2)).toMatchObject({ text: "(42)", color: "#FF0000" });
    expect(renderCell(notes, 4, 0)?.hyperlink).toMatchObject({ kind: "internal", sheet: 0, ref: "F9" });
  });

  it("honours read options (maxRows, styles: false)", async () => {
    const t = await readFile(SAMPLE_XLSX_NAME, await sampleXlsx(), { ...S, read: { ...S.read, maxRows: 3, styles: false } });
    const sales = t.result.workbook.sheets[0]!;
    expect(sales.rows.length).toBe(3);
    expect((sales.rows[0]![0] as Cell).style).toBeUndefined();
    expect(t.result.warnings.map((w) => w.code)).toContain("ROWS_TRUNCATED");
  });

  it("adds cell.rawText for numbers and dates only with rawText: true", async () => {
    const find = (rows: unknown[][]) => rows.flat().find((c) => (c as Cell | undefined)?.type === "number") as Cell;
    const off = await readFile(SAMPLE_XLSX_NAME, await sampleXlsx(), S);
    expect(find(off.result.workbook.sheets[0]!.rows as unknown[][])).not.toHaveProperty("rawText");
    const on = await readFile(SAMPLE_XLSX_NAME, await sampleXlsx(), { ...S, read: { ...S.read, rawText: true } });
    expect(typeof find(on.result.workbook.sheets[0]!.rows as unknown[][]).rawText).toBe("string");
  });

  it("detects the delimiter from delimiterCandidates and caps warnings", async () => {
    const p = { ...S.csvParse, delimiterCandidates: "| tab" };
    const r = await parseCsvText("a|b;c\n1|2;3", p, false);
    expect(r.result.delimiter).toBe("|");
    const messy = CSV_SAMPLES.find((c) => c.id === "messy")!.text;
    const capped = await parseCsvText(messy, { ...S.csvParse, maxWarnings: 1 }, false);
    expect(capped.result.warnings.length).toBeLessThanOrEqual(3);
  });

  it("throws LimitError naming maxSheets and maxItems, which describeError shows", async () => {
    const bytes = await sampleXlsx();
    for (const limit of ["maxSheets", "maxItems"] as const) {
      const err = await read(bytes, { limits: { [limit]: 1 } }).then(() => null, (e: unknown) => e);
      expect(err).toMatchObject({ name: "LimitError", code: "LIMIT_EXCEEDED", details: { limit } });
      expect(describeError(err)).toContain("LIMIT_EXCEEDED");
    }
  });

  it("reads a CSV file with the CSV options", async () => {
    const blob = new Blob([CSV_SAMPLES[1]!.text]);
    const t = await readFile("prices.csv", blob, S);
    expect(t.result.kind).toBe("csv");
    expect(t.result.csv?.delimiter).toBe(";");
    expect(t.result.workbook.sheets[0]!.name).toBe("prices");
    expect(t.result.workbook.sheets[0]!.rows[1]).toEqual(["Äpfel", 12, "1,99", 'enthält "Bio"']);
  });

  it("reports malformed CSV leniently and throws in strict mode", async () => {
    const messy = CSV_SAMPLES.find((c) => c.id === "messy")!.text;
    const lenient = await parseCsvText(messy, S.csvParse, false);
    expect(lenient.result.warnings.map((w) => w.code)).toEqual(expect.arrayContaining(["CSV_STRAY_QUOTE", "CSV_FIELD_COUNT"]));
    await expect(parseCsvText(messy, { ...S.csvParse, mode: "strict" }, false)).rejects.toMatchObject({ code: "CSV_MALFORMED" });
  });

  it("builds the sample dataset with header groups and totals", () => {
    const { sheet } = buildSheet(SAMPLE_DATASET_JSON, S.write).result;
    expect(sheet.merges?.length).toBeGreaterThan(0);
    expect(sheet.rows.map((r) => cellText(r?.[0])).filter(Boolean)).toContain("Total");
    expect(() => buildSheet("{ nope", S.write)).toThrow(/not valid JSON/);
  });
});

describe("display format", () => {
  it("shows Dates without a number format as dates, without changing the model", async () => {
    const { displayFormat } = await import("../src/lib/grid");
    const t = await readFile("d.csv", new Blob(["when\n2026-01-02\n"]), S);
    const wb = t.result.workbook;
    const view = createRenderSheet(wb, 0, { format: displayFormat });
    expect(renderCell(view, 1, 0)?.text).toBe("2026-01-02");
    expect(wb.sheets[0]!.rows[1]![0]).toBeInstanceOf(Date);
  });
});

describe("fromDatasets blocks", () => {
  it("puts blocks after the first below or to the right", async () => {
    const { SAMPLE_BLOCKS_JSON } = await import("../src/lib/samples");
    const below = buildSheet(SAMPLE_BLOCKS_JSON, { ...S.write, placement: "below", gap: 1 }).result;
    const right = buildSheet(SAMPLE_BLOCKS_JSON, { ...S.write, placement: "right", gap: 1 }).result;
    expect(below.blocks).toBe(2);
    expect(right.blocks).toBe(2);
    // Side by side: the second block's header sits on the first block's top row, one gap column after its last column.
    const top = right.sheet.rows[0]!.map((c) => cellText(c));
    expect(top).toContain("Status");
    expect(top.indexOf("Status")).toBe(top.indexOf("Active") + 2);
    // Below: it starts under the first block, so it adds rows instead of columns.
    expect(below.sheet.rows.length).toBeGreaterThan(right.sheet.rows.length);
    expect(below.sheet.rows[0]!.map((c) => cellText(c))).not.toContain("Status");
  });
});
