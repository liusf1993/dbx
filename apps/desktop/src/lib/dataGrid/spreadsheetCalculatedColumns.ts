import { DEFAULT_DATA_GRID_EXTRACTOR_OPTIONS, type DataGridExtractorOptions, type DataGridExtractRequest, type DataGridExtractResult } from "@/lib/dataGrid/dataGridCopyExtractor";

/** Per-copy, user-authored report rules. Never interpret query-result text as a formula. */
export interface SpreadsheetCalculatedColumns {
  firstRow: string;
  rules: string;
}

/** A saved rule is bound to the exact ordered output columns, not just their names. */
export interface SpreadsheetCopyColumn {
  resultIndex: number;
  displayName: string;
  sourceName: string;
}

export interface SpreadsheetCopyPreset extends SpreadsheetCalculatedColumns {
  columns: SpreadsheetCopyColumn[];
}

/**
 * The dedicated Excel copy uses the backend's delimiter-aware writer. Unlike
 * ordinary TSV it quotes embedded quotes too, so cells with tabs or line breaks
 * have unambiguous boundaries. Both layers of spreadsheet protection remain on.
 */
export const SPREADSHEET_COPY_PRESET_OPTIONS: DataGridExtractorOptions = {
  ...DEFAULT_DATA_GRID_EXTRACTOR_OPTIONS,
  dsv: {
    ...DEFAULT_DATA_GRID_EXTRACTOR_OPTIONS.dsv,
    columnSeparator: "\t",
    headerPosition: "none",
    escapeFormulas: true,
  },
};

interface Comparison {
  column: string;
  literal: string;
}

type Calculation = { kind: "reference"; column: string } | { kind: "comparison"; operator: "AND" | "OR"; comparisons: Comparison[] };
interface Rule {
  target: number;
  calculation: Calculation;
}

const EXCEL_MAX_ROW = 1_048_576;
const EXCEL_MAX_COLUMN = 16_384;
const MAX_RULE_LENGTH = 4096;
const MAX_CALCULATED_COPY_CELLS = 1_000_000;
const MAX_CALCULATED_COPY_CHARS = 32 * 1024 * 1024;

function excelColumn(column: string): string | undefined {
  const uppercase = column.toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(uppercase)) return undefined;
  let index = 0;
  for (const letter of uppercase) index = index * 26 + letter.charCodeAt(0) - 64;
  return index <= EXCEL_MAX_COLUMN ? uppercase : undefined;
}

// Only generate same-sheet cell references and literal equality comparisons. This
// is not a general Excel formula parser: other operators, functions, references,
// and interpolation of database results are intentionally unsupported.
function parseCalculation(template: string): Calculation | undefined {
  const reference = /^=([A-Za-z]{1,3})\{row\}$/.exec(template);
  if (reference) {
    const column = excelColumn(reference[1]!);
    return column ? { kind: "reference", column } : undefined;
  }
  const group = /^=(AND|OR)\((.*)\)$/.exec(template);
  if (!group) return undefined;
  const comparisons: Comparison[] = [];
  let rest = group[2]!;
  while (rest.length > 0) {
    const match = /^([A-Za-z]{1,3})\{row\}="([^"\p{Quotation_Mark}\p{Cc}\p{Cf}\p{Cs}\p{Zl}\p{Zp}]{0,120})"/u.exec(rest);
    if (!match) return undefined;
    const column = excelColumn(match[1]!);
    if (!column || comparisons.length >= 16) return undefined;
    comparisons.push({ column, literal: match[2]! });
    rest = rest.slice(match[0].length);
    if (!rest) break;
    if (!rest.startsWith(",") || rest.length === 1) return undefined;
    rest = rest.slice(1);
  }
  if (comparisons.length < 2) return undefined;
  return { kind: "comparison", operator: group[1] === "AND" ? "AND" : "OR", comparisons };
}

function parseRules(config: SpreadsheetCalculatedColumns): { firstRow: number; rules: Rule[] } | undefined {
  if (typeof config.firstRow !== "string" || typeof config.rules !== "string" || !/^[1-9][0-9]{0,6}$/.test(config.firstRow) || config.rules.length > MAX_RULE_LENGTH) return undefined;
  const firstRow = Number(config.firstRow);
  if (firstRow > EXCEL_MAX_ROW) return undefined;
  const rules: Rule[] = [];
  const targets = new Set<number>();
  for (const line of config.rules.split(/\r?\n/)) {
    if (!line.trim()) continue;
    const match = /^([1-9][0-9]{0,4}):\s*(.+)$/.exec(line.trim());
    if (!match) return undefined;
    const target = Number(match[1]);
    const calculation = parseCalculation(match[2]!);
    if (target > EXCEL_MAX_COLUMN || targets.has(target) || !calculation) return undefined;
    targets.add(target);
    rules.push({ target: target - 1, calculation });
  }
  return rules.length > 0 ? { firstRow, rules } : undefined;
}

export function spreadsheetCalculatedColumnTargets(config: SpreadsheetCalculatedColumns, columnCount?: number): number[] | undefined {
  const parsed = parseRules(config);
  if (!parsed || (columnCount !== undefined && parsed.rules.some(({ target }) => target >= columnCount))) return undefined;
  return parsed.rules.map(({ target }) => target);
}

export function validSpreadsheetCalculatedColumns(config: SpreadsheetCalculatedColumns): boolean {
  return spreadsheetCalculatedColumnTargets(config) !== undefined;
}

export function spreadsheetCopyColumnsMatch(left: readonly SpreadsheetCopyColumn[], right: readonly SpreadsheetCopyColumn[]): boolean {
  return left.length === right.length && left.every((column, index) => column.resultIndex === right[index]?.resultIndex && column.displayName === right[index]?.displayName && column.sourceName === right[index]?.sourceName);
}

export function validSpreadsheetCopyPreset(preset: SpreadsheetCopyPreset): boolean {
  if (!Array.isArray(preset.columns) || preset.columns.length === 0 || preset.columns.length > EXCEL_MAX_COLUMN) return false;
  const indexes = new Set<number>();
  for (const column of preset.columns) {
    if (!column || !Number.isSafeInteger(column.resultIndex) || column.resultIndex < 0 || indexes.has(column.resultIndex) || typeof column.displayName !== "string" || typeof column.sourceName !== "string") return false;
    indexes.add(column.resultIndex);
  }
  return spreadsheetCalculatedColumnTargets(preset, preset.columns.length) !== undefined;
}

function renderCalculation(calculation: Calculation, row: number): string {
  if (calculation.kind === "reference") return `=${calculation.column}${row}`;
  const comparisons = calculation.comparisons.map(({ column, literal }) => `${column}${row}="${literal}"`);
  return `=${calculation.operator}(${comparisons.join(",")})`;
}

function requestSourceIndexes(request: DataGridExtractRequest): number[] | undefined {
  const indexes = request.selectedColumnIndexes.map((index) => request.columns[index]?.sourceIndex);
  if (indexes.some((index) => index === undefined || !Number.isSafeInteger(index) || index < 0)) return undefined;
  const sourceIndexes = indexes as number[];
  if (new Set(sourceIndexes).size !== sourceIndexes.length || request.rows.some((row) => sourceIndexes.some((index) => index >= row.length))) return undefined;
  return sourceIndexes;
}

function validCalculationDimensions(request: DataGridExtractRequest, parsed: NonNullable<ReturnType<typeof parseRules>>): boolean {
  const rowCount = request.rows.length;
  const columnCount = request.selectedColumnIndexes.length;
  return rowCount > 0 && columnCount > 0 && columnCount <= EXCEL_MAX_COLUMN && rowCount * columnCount <= MAX_CALCULATED_COPY_CELLS && parsed.firstRow + rowCount - 1 <= EXCEL_MAX_ROW && parsed.rules.every(({ target }) => target < columnCount);
}

function fitsCalculatedOutput(result: DataGridExtractResult, parsed: NonNullable<ReturnType<typeof parseRules>>): boolean {
  const generatedCharsPerRow = parsed.rules.reduce((sum, { calculation }) => sum + renderCalculation(calculation, parsed.firstRow + result.rowCount - 1).length, 0);
  return result.text.length + generatedCharsPerRow * result.rowCount <= MAX_CALCULATED_COPY_CHARS;
}

/**
 * Fill only explicitly selected, empty report placeholders with locally generated
 * calculations. Preserve all ordinary text exactly as the guarded backend rendered
 * it. Reject nonstandard or ambiguous TSV rather than reinterpreting any field.
 */
export function applySpreadsheetCalculatedColumns(request: DataGridExtractRequest, result: DataGridExtractResult, config: SpreadsheetCalculatedColumns): string | undefined {
  const parsed = parseRules(config);
  if (!parsed || request.extractor !== "tsv" || result.mimeType !== "text/tab-separated-values") return undefined;
  const { dsv } = request.options;
  if (dsv.rowSeparator !== "\n" || dsv.quote !== '"' || dsv.quotePolicy !== "minimal" || dsv.includeRowHeader || dsv.nullText !== "") return undefined;
  const columnCount = request.selectedColumnIndexes.length;
  if (result.rowCount !== request.rows.length || result.columnCount !== columnCount || !validCalculationDimensions(request, parsed) || !fitsCalculatedOutput(result, parsed) || /[\r\u2028\u2029]/.test(result.text)) return undefined;
  const sourceIndexes = requestSourceIndexes(request);
  if (!sourceIndexes) return undefined;
  const rows = result.text.split("\n", result.rowCount + 1).map((line) => line.split("\t", columnCount + 1));
  if (rows.length !== result.rowCount || rows.some((row) => row.length !== columnCount)) return undefined;

  for (let index = 0; index < rows.length; index++) {
    const row = rows[index]!;
    const sourceRow = request.rows[index]!;
    for (let column = 0; column < row.length; column++) {
      // Minimal quoting distinguishes an empty string (two quotes) from NULL
      // (a bare empty field). Only accept this exact, source-confirmed exception
      // to the ambiguous-leading-quote rejection; do not unquote other fields.
      const cell = row[column]!;
      if (/^\s*"/.test(cell) && (cell !== '""' || sourceRow[sourceIndexes[column]!] !== "")) return undefined;
    }
    for (const { target, calculation } of parsed.rules) {
      const source = sourceRow[sourceIndexes[target]!];
      const cell = row[target];
      if (!((source === null && cell === "") || (source === "" && cell === '""'))) return undefined;
      row[target] = renderCalculation(calculation, parsed.firstRow + index);
    }
  }
  return rows.map((row) => row.join("\t")).join("\n");
}

function isPresetExtractor(request: DataGridExtractRequest): boolean {
  const { dsv } = request.options;
  return (
    request.extractor === "dsv" &&
    dsv.columnSeparator === "\t" &&
    dsv.rowSeparator === "\n" &&
    dsv.quote === '"' &&
    dsv.quotePolicy === "minimal" &&
    dsv.nullText === "" &&
    dsv.headerPosition === "none" &&
    !dsv.includeColumnHeader &&
    !dsv.includeRowHeader &&
    dsv.escapeFormulas &&
    dsv.lineFeedEscapeString === ""
  );
}

/**
 * Opt-in replacement is performed on a copy-only request. The source contents
 * of those columns are discarded before extraction, even if they are already
 * formula-looking strings. The existing backend still protects every remaining
 * cell; no source value becomes part of a generated formula.
 */
export function prepareSpreadsheetCopyPreset(request: DataGridExtractRequest, preset: SpreadsheetCopyPreset, actualColumns: readonly SpreadsheetCopyColumn[]): DataGridExtractRequest | undefined {
  const parsed = parseRules(preset);
  if (!parsed || !validSpreadsheetCopyPreset(preset) || !spreadsheetCopyColumnsMatch(preset.columns, actualColumns) || actualColumns.length !== request.selectedColumnIndexes.length || !isPresetExtractor(request) || !validCalculationDimensions(request, parsed)) return undefined;
  const sourceIndexes = requestSourceIndexes(request);
  if (!sourceIndexes) return undefined;
  const targets = parsed.rules.map(({ target }) => sourceIndexes[target]!);
  return {
    ...request,
    rows: request.rows.map((row) => {
      const copy = [...row];
      for (const target of targets) copy[target] = null;
      return copy;
    }),
  };
}

/**
 * Read the boundaries of the canonical DSV output without decoding its fields.
 * Copy guarded ordinary fields verbatim, including their quotes and line breaks.
 * A target must be the actual NULL placeholder serialized by the backend.
 */
export function applySpreadsheetCopyPreset(request: DataGridExtractRequest, result: DataGridExtractResult, preset: SpreadsheetCopyPreset): string | undefined {
  const parsed = parseRules(preset);
  if (
    !parsed ||
    !validSpreadsheetCopyPreset(preset) ||
    preset.columns.length !== request.selectedColumnIndexes.length ||
    !isPresetExtractor(request) ||
    result.mimeType !== "text/plain" ||
    !validCalculationDimensions(request, parsed) ||
    result.rowCount !== request.rows.length ||
    result.columnCount !== request.selectedColumnIndexes.length ||
    !fitsCalculatedOutput(result, parsed) ||
    /[\u2028\u2029]/.test(result.text)
  )
    return undefined;
  const sourceIndexes = requestSourceIndexes(request);
  if (!sourceIndexes) return undefined;
  const targets = new Map(parsed.rules.map(({ target, calculation }) => [target, calculation]));
  const text = result.text;
  const output: string[] = [];
  let offset = 0;
  for (let rowIndex = 0; rowIndex < result.rowCount; rowIndex++) {
    const fields: string[] = [];
    for (let column = 0; column < sourceIndexes.length; column++) {
      const start = offset;
      if (text[offset] === '"') {
        offset++;
        let closed = false;
        while (offset < text.length) {
          if (text[offset++] !== '"') continue;
          if (text[offset] === '"') {
            offset++;
            continue;
          }
          closed = true;
          break;
        }
        if (!closed) return undefined;
      } else {
        while (offset < text.length && text[offset] !== "\t" && text[offset] !== "\n") {
          if (text[offset] === '"' || text[offset] === "\r") return undefined;
          offset++;
        }
      }
      const field = text.slice(start, offset);
      const calculation = targets.get(column);
      if (calculation) {
        if (field !== "" || request.rows[rowIndex]![sourceIndexes[column]!] !== null) return undefined;
        fields.push(renderCalculation(calculation, parsed.firstRow + rowIndex));
      } else {
        fields.push(field);
      }
      const separator = column + 1 < sourceIndexes.length ? "\t" : rowIndex + 1 < result.rowCount ? "\n" : undefined;
      if (separator === undefined) {
        if (offset !== text.length) return undefined;
      } else if (text[offset++] !== separator) {
        return undefined;
      }
    }
    output.push(fields.join("\t"));
  }
  return output.join("\n");
}
