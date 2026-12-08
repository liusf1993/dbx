import { safeLocalStorageGet, safeLocalStorageRemove, safeLocalStorageSet } from "@/lib/backend/safeStorage";
import { sqlTextFingerprint } from "@/lib/sql/sqlTextFingerprint";
import { validSpreadsheetCopyPreset, type SpreadsheetCopyPreset } from "@/lib/dataGrid/spreadsheetCalculatedColumns";

const STORAGE_PREFIX = "dbx-spreadsheet-copy-preset:";
const MAX_STORED_PRESET_CHARS = 256 * 1024;

interface SpreadsheetCopyQueryScope {
  connectionId?: string;
  database?: string;
  schema?: string;
  catalog?: string;
  sql?: string;
  resultIndex?: number;
}

/** Use the executed, unpaginated statement, never the live editor contents or result rows. */
export function spreadsheetCopyQueryScopeKey(scope: SpreadsheetCopyQueryScope): string | undefined {
  if (!scope.connectionId || !scope.sql?.trim()) return undefined;
  // Do not store SQL text (which may contain sensitive literals) in localStorage.
  return sqlTextFingerprint(JSON.stringify([scope.connectionId, scope.catalog ?? "", scope.database ?? "", scope.schema ?? "", scope.resultIndex ?? 0, scope.sql.trim()]));
}

export function loadSpreadsheetCopyPreset(scopeKey: string): SpreadsheetCopyPreset | undefined {
  const raw = safeLocalStorageGet(`${STORAGE_PREFIX}${scopeKey}`);
  if (!raw || raw.length > MAX_STORED_PRESET_CHARS) return undefined;
  try {
    const stored = JSON.parse(raw) as Partial<SpreadsheetCopyPreset> & { version?: number };
    if (!stored || stored.version !== 1 || typeof stored.firstRow !== "string" || typeof stored.rules !== "string" || !Array.isArray(stored.columns)) return undefined;
    const preset = { firstRow: stored.firstRow, rules: stored.rules, columns: stored.columns };
    if (!validSpreadsheetCopyPreset(preset)) return undefined;
    return {
      firstRow: preset.firstRow,
      rules: preset.rules,
      columns: preset.columns.map(({ resultIndex, displayName, sourceName }) => ({ resultIndex, displayName, sourceName })),
    };
  } catch {
    return undefined;
  }
}

export function saveSpreadsheetCopyPreset(scopeKey: string, preset: SpreadsheetCopyPreset): boolean {
  if (!scopeKey || !validSpreadsheetCopyPreset(preset)) return false;
  const stored = JSON.stringify({
    version: 1,
    firstRow: preset.firstRow,
    rules: preset.rules,
    columns: preset.columns.map(({ resultIndex, displayName, sourceName }) => ({ resultIndex, displayName, sourceName })),
  });
  return stored.length <= MAX_STORED_PRESET_CHARS && safeLocalStorageSet(`${STORAGE_PREFIX}${scopeKey}`, stored);
}

export function removeSpreadsheetCopyPreset(scopeKey: string): boolean {
  const key = `${STORAGE_PREFIX}${scopeKey}`;
  safeLocalStorageRemove(key);
  return safeLocalStorageGet(key) === null;
}
