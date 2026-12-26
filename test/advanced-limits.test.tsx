// @vitest-environment happy-dom
import { cleanup, fireEvent, render, screen } from "@testing-library/react";
import { useState } from "react";
import { afterEach, describe, expect, it } from "vitest";
import { CsvParseFields } from "../src/components/CsvPanel";
import { ReadAdvancedFields } from "../src/components/ReadPanel";
import { DEFAULT_CSV_PARSE, DEFAULT_READ, type CsvParseSettings, type ReadSettings } from "../src/lib/state";

afterEach(cleanup);

function ReadHarness({ onChange }: { onChange: (r: ReadSettings) => void }) {
  const [value, setValue] = useState<ReadSettings>({ ...DEFAULT_READ });
  return (
    <ReadAdvancedFields
      value={value}
      onChange={(p) => {
        const next = { ...value, ...p };
        setValue(next);
        onChange(next);
      }}
    />
  );
}

function CsvHarness({ withEncoding, onChange }: { withEncoding?: boolean; onChange: (c: CsvParseSettings) => void }) {
  const [value, setValue] = useState<CsvParseSettings>({ ...DEFAULT_CSV_PARSE });
  return (
    <CsvParseFields
      value={value}
      withEncoding={withEncoding}
      onChange={(p) => {
        const next = { ...value, ...p };
        setValue(next);
        onChange(next);
      }}
    />
  );
}

/** The disclosure is a native <details>: collapsed at first, its summary a keyboard-focusable control. */
function expectCollapsedDisclosure(): HTMLDetailsElement {
  const summary = screen.getByText("Advanced limits");
  expect(summary.tagName).toBe("SUMMARY");
  const details = summary.closest("details")!;
  expect(details.open).toBe(false);
  summary.focus();
  expect(document.activeElement).toBe(summary);
  return details;
}

describe("Advanced limits disclosure", () => {
  it("read: collapsed by default; every control has a label and updates the settings", () => {
    let last: ReadSettings = { ...DEFAULT_READ };
    render(<ReadHarness onChange={(r) => (last = r)} />);
    const details = expectCollapsedDisclosure();
    details.open = true;
    fireEvent.change(screen.getByLabelText(/Max cells/), { target: { value: "5000" } });
    fireEvent.change(screen.getByLabelText(/Max columns/), { target: { value: "64" } });
    fireEvent.change(screen.getByLabelText(/Max total text length/), { target: { value: "1000" } });
    fireEvent.change(screen.getByLabelText(/Max sheets/), { target: { value: "3" } });
    fireEvent.change(screen.getByLabelText(/Date zone/), { target: { value: "utc" } });
    fireEvent.change(screen.getByLabelText(/^Sheets/), { target: { value: "Sales, 2" } });
    expect(last).toMatchObject({ maxCells: 5000, maxColumns: 64, maxTotalTextLength: 1000, maxSheets: 3, dateZone: "utc", sheets: "Sales, 2" });
  });

  it("csv: collapsed by default; text-only fields without the byte options", () => {
    render(<CsvHarness onChange={() => {}} />);
    expectCollapsedDisclosure();
    expect(screen.getByLabelText(/Max rows/)).toBeTruthy();
    expect(screen.queryByLabelText(/Reject binary/)).toBeNull();
    expect(screen.queryByLabelText(/Max input bytes/)).toBeNull();
  });

  it("csv files: every control has a label and updates the settings, encoding offers auto", () => {
    let last: CsvParseSettings = { ...DEFAULT_CSV_PARSE };
    render(<CsvHarness withEncoding onChange={(c) => (last = c)} />);
    expectCollapsedDisclosure();
    fireEvent.change(screen.getByLabelText(/Max rows/), { target: { value: "100" } });
    fireEvent.change(screen.getByLabelText(/Max columns/), { target: { value: "256" } });
    fireEvent.change(screen.getByLabelText(/Max cell text length/), { target: { value: "4096" } });
    fireEvent.change(screen.getByLabelText(/Max input bytes/), { target: { value: "1048576" } });
    fireEvent.click(screen.getByLabelText(/Reject binary/));
    fireEvent.click(screen.getByLabelText(/Keep rows/));
    fireEvent.change(screen.getByLabelText(/Encoding/), { target: { value: "auto" } });
    expect(last).toMatchObject({ maxRows: 100, maxColumns: 256, maxCellTextLength: 4096, maxInputBytes: 1048576, rejectBinary: true, keepRows: false, encoding: "auto" });
  });
});
