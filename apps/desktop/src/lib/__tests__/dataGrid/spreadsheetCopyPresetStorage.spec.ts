// @vitest-environment happy-dom

import { afterEach, describe, expect, it } from "vitest";
import { loadSpreadsheetCopyPreset, removeSpreadsheetCopyPreset, saveSpreadsheetCopyPreset, spreadsheetCopyQueryScopeKey } from "@/lib/dataGrid/spreadsheetCopyPresetStorage";
import type { SpreadsheetCopyPreset } from "@/lib/dataGrid/spreadsheetCalculatedColumns";

const identity = { connectionId: "connection-1", catalog: "catalog-1", database: "reports", schema: "public", sql: "SELECT label, expression FROM report", resultIndex: 0 };
const key = spreadsheetCopyQueryScopeKey(identity)!;
const preset: SpreadsheetCopyPreset = {
  firstRow: "3",
  rules: "2: =A{row}",
  columns: [
    { resultIndex: 0, displayName: "label", sourceName: "label" },
    { resultIndex: 1, displayName: "expression", sourceName: "expression" },
  ],
};

afterEach(() => localStorage.clear());

describe("local Excel copy preset storage", () => {
  it("scopes a preset to the executed query target and result slot without persisting SQL text", () => {
    expect(spreadsheetCopyQueryScopeKey({ ...identity })).toBe(key);
    expect(key).not.toContain(identity.sql);
    for (const changed of [{ connectionId: "other" }, { database: "other" }, { schema: "other" }, { catalog: "other" }, { resultIndex: 1 }, { sql: "SELECT label, expression FROM another_report" }]) {
      expect(spreadsheetCopyQueryScopeKey({ ...identity, ...changed })).not.toBe(key);
    }
    expect(spreadsheetCopyQueryScopeKey({ ...identity, sql: "" })).toBeUndefined();
    expect(spreadsheetCopyQueryScopeKey({ ...identity, connectionId: undefined })).toBeUndefined();
  });

  it("reloads a valid preset, isolates other queries, and removes it explicitly", () => {
    expect(saveSpreadsheetCopyPreset(key, preset)).toBe(true);
    const loaded = loadSpreadsheetCopyPreset(key);
    expect(loaded).toEqual(preset);
    expect(loaded).not.toBe(preset);
    loaded!.firstRow = "8";
    expect(loadSpreadsheetCopyPreset(key)?.firstRow).toBe("3");
    expect(loadSpreadsheetCopyPreset(spreadsheetCopyQueryScopeKey({ ...identity, database: "other" })!)).toBeUndefined();
    expect(removeSpreadsheetCopyPreset(key)).toBe(true);
    expect(loadSpreadsheetCopyPreset(key)).toBeUndefined();
  });

  it("does not save wrong target positions, unsupported formulas, duplicate columns or excessive payloads", () => {
    expect(saveSpreadsheetCopyPreset(key, { ...preset, rules: "3: =A{row}" })).toBe(false);
    expect(saveSpreadsheetCopyPreset(key, { ...preset, rules: "2: =SUM(A{row})" })).toBe(false);
    expect(saveSpreadsheetCopyPreset(key, { ...preset, columns: [preset.columns[0]!, preset.columns[0]!] })).toBe(false);
    expect(saveSpreadsheetCopyPreset(key, { ...preset, columns: [{ ...preset.columns[0]!, displayName: "a".repeat(300_000) }, preset.columns[1]!] })).toBe(false);
    expect(loadSpreadsheetCopyPreset(key)).toBeUndefined();
  });

  it("rejects malformed or unsupported stored preferences instead of treating them as calculation templates", () => {
    expect(saveSpreadsheetCopyPreset(key, preset)).toBe(true);
    const storageKey = localStorage.key(0)!;
    const stored = JSON.parse(localStorage.getItem(storageKey)!);
    for (const invalid of ["not JSON", "null", JSON.stringify({ ...stored, version: 2 }), JSON.stringify({ ...stored, firstRow: 3 }), JSON.stringify({ ...stored, columns: [null] }), JSON.stringify({ ...stored, rules: "2: =SUM(A{row})" })]) {
      localStorage.setItem(storageKey, invalid);
      expect(loadSpreadsheetCopyPreset(key)).toBeUndefined();
    }
  });
});
