import { describe, expect, it } from "vitest";
import { DATA_GRID_EXTRACTOR_CONTRACT_VERSION, DEFAULT_DATA_GRID_EXTRACTOR_OPTIONS, type DataGridExtractRequest, type DataGridExtractResult } from "@/lib/dataGrid/dataGridCopyExtractor";
import {
  applySpreadsheetCalculatedColumns,
  applySpreadsheetCopyPreset,
  prepareSpreadsheetCopyPreset,
  SPREADSHEET_COPY_PRESET_OPTIONS,
  spreadsheetCalculatedColumnTargets,
  validSpreadsheetCalculatedColumns,
  validSpreadsheetCopyPreset,
  type SpreadsheetCopyPreset,
} from "@/lib/dataGrid/spreadsheetCalculatedColumns";

const request: DataGridExtractRequest = {
  version: DATA_GRID_EXTRACTOR_CONTRACT_VERSION,
  extractor: "tsv",
  columns: ["a", "b", "c", "d", "e"].map((displayName, sourceIndex) => ({ displayName, sourceIndex })),
  selectedColumnIndexes: [0, 1, 2, 3, 4],
  rows: [
    ["one", null, "=D3", "", ""],
    ["two", "", "=D4", null, null],
  ],
  selectionKind: "rows",
  options: DEFAULT_DATA_GRID_EXTRACTOR_OPTIONS,
};

// Match the Rust TSV writer with minimal quoting and an empty NULL sentinel:
// ordinary formula-looking text is protected, NULL is bare, and empty strings
// are serialized as two quotes (including non-target columns).
const guardedText = 'one\t\t\'=D3\t""\t""\ntwo\t""\t\'=D4\t\t';
const result: DataGridExtractResult = { text: guardedText, mimeType: "text/tab-separated-values", fileExtension: "tsv", rowCount: 2, columnCount: 5 };
const config = { firstRow: "3", rules: '2: =D{row}\n4: =OR(E{row}="bug",E{row}="dev")' };

describe("spreadsheet calculated columns", () => {
  it("generates only explicitly authored formulas for empty placeholders and leaves guarded values unchanged", () => {
    expect(validSpreadsheetCalculatedColumns(config)).toBe(true);
    expect(applySpreadsheetCalculatedColumns(request, result, config)).toBe('one\t=D3\t\'=D3\t=OR(E3="bug",E3="dev")\t""\ntwo\t=D4\t\'=D4\t=OR(E4="bug",E4="dev")\t');
    expect(result.text).toBe(guardedText);
  });

  it.each(["", "2: =SUM(D{row})", "0: =D{row}", "2: =XFE{row}", "2: =D{row}\n2: =E{row}", '2: =OR(E{row}="x",E{row}="y",)', '2: =OR(E{row}="x",E{row}="y\t")'])("rejects an unsupported or invalid rule: %s", (rules) => {
    expect(validSpreadsheetCalculatedColumns({ firstRow: "3", rules })).toBe(false);
  });

  it("supports conjunctions and normalized local references while retaining literal comparison text", () => {
    const rules = { firstRow: "3", rules: '2: =AND(e{row}="缺陷",E{row}="已完成")' };
    expect(applySpreadsheetCalculatedColumns(request, result, rules)).toContain('=AND(E3="缺陷",E3="已完成")');
  });

  it("rejects a quoted empty representation not confirmed by the source value", () => {
    expect(applySpreadsheetCalculatedColumns(request, { ...result, text: result.text.replace("one", '""') }, config)).toBeUndefined();
    expect(applySpreadsheetCalculatedColumns(request, { ...result, text: result.text.replace("one\t\t", 'one\t""\t') }, config)).toBeUndefined();
    expect(applySpreadsheetCalculatedColumns(request, { ...result, text: result.text.replace('two\t""', "two\t") }, config)).toBeUndefined();
  });

  it("does not reinterpret even a user-selected nonempty source value as a formula", () => {
    expect(applySpreadsheetCalculatedColumns(request, result, { firstRow: "3", rules: "3: =D{row}" })).toBeUndefined();
  });

  it("rejects ambiguous output, other formats, nonstandard options, or an out-of-range target", () => {
    expect(applySpreadsheetCalculatedColumns(request, { ...result, text: "one\t\t'=D3\t\nextra\tcell\n" }, config)).toBeUndefined();
    expect(applySpreadsheetCalculatedColumns(request, { ...result, text: result.text.replace("one", '"one"') }, config)).toBeUndefined();
    expect(applySpreadsheetCalculatedColumns({ ...request, extractor: "csv" }, result, config)).toBeUndefined();
    expect(applySpreadsheetCalculatedColumns({ ...request, options: { ...request.options, dsv: { ...request.options.dsv, includeRowHeader: true } } }, result, config)).toBeUndefined();
    expect(applySpreadsheetCalculatedColumns(request, result, { firstRow: "1048576", rules: "2: =D{row}" })).toBeUndefined();
    expect(applySpreadsheetCalculatedColumns(request, result, { firstRow: "3", rules: "6: =D{row}" })).toBeUndefined();
  });
});

describe("dedicated Excel copy preset", () => {
  const source: DataGridExtractRequest = {
    ...request,
    extractor: "dsv",
    options: SPREADSHEET_COPY_PRESET_OPTIONS,
    columns: ["status", "comparison", "ordinary_text", "reference", "note"].map((displayName, sourceIndex) => ({ displayName, sourceIndex })),
    rows: [
      ["bug", "=D9", "=E2", "an existing value", 'first "quoted"\tpart\r\nnext line'],
      ["dev", "previous text", "=E3", "=D10", ""],
    ],
  };
  const preset: SpreadsheetCopyPreset = {
    firstRow: "2",
    rules: '2: =OR(A{row}="bug",A{row}="dev")\n4: =C{row}',
    columns: source.columns.map(({ displayName }, index) => ({ resultIndex: index + 2, displayName, sourceName: displayName })),
  };
  // The guarded DSV writer quotes all fields containing quotes, tabs, or line
  // breaks, emits bare NULL, and quotes the empty string.
  const canonical: DataGridExtractResult = {
    ...result,
    mimeType: "text/plain",
    fileExtension: "txt",
    text: 'bug\t\t\'=E2\t\t"first ""quoted""\tpart\r\nnext line"\ndev\t\t\'=E3\t\t""',
  };

  it("replaces only explicitly configured output values before guarded extraction, without mutating the source", () => {
    const initial = structuredClone(source.rows);
    const prepared = prepareSpreadsheetCopyPreset(source, preset, preset.columns)!;
    expect(prepared.rows).toEqual([
      ["bug", null, "=E2", null, source.rows[0]![4]],
      ["dev", null, "=E3", null, ""],
    ]);
    expect(source.rows).toEqual(initial);
    expect(prepared.options.dsv.escapeFormulas).toBe(true);
    expect(applySpreadsheetCopyPreset(prepared, canonical, preset)).toBe('bug\t=OR(A2="bug",A2="dev")\t\'=E2\t=C2\t"first ""quoted""\tpart\r\nnext line"\ndev\t=OR(A3="bug",A3="dev")\t\'=E3\t=C3\t""');
    expect(applySpreadsheetCopyPreset(source, canonical, preset)).toBeUndefined();
  });

  it("checks the full column identity and rule bounds before discarding any cell", () => {
    expect(validSpreadsheetCopyPreset(preset)).toBe(true);
    expect(spreadsheetCalculatedColumnTargets(preset, 5)).toEqual([1, 3]);
    expect(prepareSpreadsheetCopyPreset(source, preset, [...preset.columns].reverse())).toBeUndefined();
    expect(
      prepareSpreadsheetCopyPreset(
        source,
        preset,
        preset.columns.map((column) => ({ ...column, resultIndex: column.resultIndex + 1 })),
      ),
    ).toBeUndefined();
    expect(prepareSpreadsheetCopyPreset(source, { ...preset, rules: "6: =D{row}" }, preset.columns)).toBeUndefined();
    expect(prepareSpreadsheetCopyPreset(source, { ...preset, rules: "2: =SUM(D{row})" }, preset.columns)).toBeUndefined();
    expect(prepareSpreadsheetCopyPreset({ ...source, options: { ...source.options, dsv: { ...source.options.dsv, escapeFormulas: false } } }, preset, preset.columns)).toBeUndefined();
    expect(prepareSpreadsheetCopyPreset(source, { ...preset, columns: [preset.columns[0]!, preset.columns[0]!] }, preset.columns)).toBeUndefined();
  });

  it("maps a rule through selected columns to the underlying sourceIndex", () => {
    const reordered: DataGridExtractRequest = {
      ...source,
      columns: [
        { displayName: "other", sourceIndex: 1 },
        { displayName: "target", sourceIndex: 0 },
      ],
      rows: [["original", "preserved"]],
      selectedColumnIndexes: [1, 0],
    };
    const selected: SpreadsheetCopyPreset = {
      firstRow: "7",
      rules: "1: =B{row}",
      columns: [
        { resultIndex: 3, displayName: "target", sourceName: "target" },
        { resultIndex: 1, displayName: "other", sourceName: "other" },
      ],
    };
    const prepared = prepareSpreadsheetCopyPreset(reordered, selected, selected.columns)!;
    expect(prepared.rows).toEqual([[null, "preserved"]]);
    expect(applySpreadsheetCopyPreset(prepared, { ...canonical, text: "\tpreserved", rowCount: 1, columnCount: 2 }, selected)).toBe("=B7\tpreserved");
  });

  it.each([
    'bug\tunexpected\t\'=E2\t\t"note"\ndev\t\t\'=E3\t\t""',
    'bug\t""\t\'=E2\t\t"note"\ndev\t\t\'=E3\t\t""',
    'bug\t\t\'=E2\t\t"unclosed\ndev\t\t\'=E3\t\t""',
    'bug\t\t\'=E2\t\t"note"extra\ndev\t\t\'=E3\t\t""',
    "bug\t\t'=E2\t\textra\tcolumn\ndev\t\t'=E3\t\t\"\"",
    "bug\t\t'=E2\t\t\"note\"\ndev\t\t'=E3\t",
  ])("rejects unexpected placeholder or malformed canonical output (%s)", (text) => {
    const prepared = prepareSpreadsheetCopyPreset(source, preset, preset.columns)!;
    expect(applySpreadsheetCopyPreset(prepared, { ...canonical, text }, preset)).toBeUndefined();
  });

  it("handles a single nonempty column without requiring a nonempty backend result", () => {
    const single = { ...source, columns: [{ displayName: "target", sourceIndex: 0 }], rows: [["previous value"]], selectedColumnIndexes: [0] };
    const config = { firstRow: "2", rules: "1: =D{row}", columns: [{ resultIndex: 0, displayName: "target", sourceName: "target" }] };
    const prepared = prepareSpreadsheetCopyPreset(single, config, config.columns)!;
    expect(applySpreadsheetCopyPreset(prepared, { ...canonical, text: "", rowCount: 1, columnCount: 1 }, config)).toBe("=D2");
  });

  it("copies two saved calculations in output columns 6 and 13 of a 16-column report without changing its source rows", () => {
    const names = Array.from({ length: 16 }, (_, index) => `column_${index + 1}`);
    const first = ["1", "Item A", "report", "reference A", "程序bug", "old calculation", "", "note", "A", "", "x", "y", "=D2", "z", "end", "=C2"];
    const second = ["2", "Item B", "report", "reference B", "研发侧", "another calculation", "", "note", "B", "", "x", "y", "=D3", "z", "end", "=C3"];
    const report = {
      ...source,
      columns: names.map((displayName, sourceIndex) => ({ displayName, sourceIndex })),
      selectedColumnIndexes: names.map((_, index) => index),
      rows: [first, second],
    };
    const config: SpreadsheetCopyPreset = {
      firstRow: "2",
      rules: '6: =OR(E{row}="程序bug",E{row}="研发侧")\n13: =D{row}',
      columns: names.map((displayName, resultIndex) => ({ resultIndex, displayName, sourceName: displayName })),
    };
    const prepared = prepareSpreadsheetCopyPreset(report, config, config.columns)!;
    expect(prepared.rows.map((row) => [row[5], row[12]])).toEqual([
      [null, null],
      [null, null],
    ]);
    expect(report.rows[0]?.[5]).toBe("old calculation");
    expect(report.rows[1]?.[12]).toBe("=D3");
    const output = {
      ...canonical,
      columnCount: 16,
      text: '1\tItem A\treport\treference A\t程序bug\t\t""\tnote\tA\t""\tx\ty\t\tz\tend\t\'=C2\n2\tItem B\treport\treference B\t研发侧\t\t""\tnote\tB\t""\tx\ty\t\tz\tend\t\'=C3',
    };
    expect(applySpreadsheetCopyPreset(prepared, output, config)).toBe(
      '1\tItem A\treport\treference A\t程序bug\t=OR(E2="程序bug",E2="研发侧")\t""\tnote\tA\t""\tx\ty\t=D2\tz\tend\t\'=C2\n2\tItem B\treport\treference B\t研发侧\t=OR(E3="程序bug",E3="研发侧")\t""\tnote\tB\t""\tx\ty\t=D3\tz\tend\t\'=C3',
    );
  });
});
