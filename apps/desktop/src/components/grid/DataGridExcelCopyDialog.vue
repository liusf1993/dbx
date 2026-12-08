<script setup lang="ts">
import { computed, onBeforeUnmount, ref, shallowRef, useId, watch } from "vue";
import { useI18n } from "vue-i18n";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import type { DataGridExtractPreview } from "@/lib/dataGrid/dataGridCopyExtractor";
import { spreadsheetCalculatedColumnTargets, validSpreadsheetCopyPreset, type SpreadsheetCopyColumn, type SpreadsheetCopyPreset } from "@/lib/dataGrid/spreadsheetCalculatedColumns";

const props = defineProps<{
  open: boolean;
  columns: SpreadsheetCopyColumn[];
  preset?: SpreadsheetCopyPreset;
  hasSavedPreset: boolean;
  selectionValid: boolean;
  preview: (preset: SpreadsheetCopyPreset) => Promise<DataGridExtractPreview>;
  saveAndCopy: (preset: SpreadsheetCopyPreset) => Promise<boolean>;
  removePreset: () => void;
}>();

const emit = defineEmits<{ "update:open": [value: boolean] }>();
const { t } = useI18n();
const firstRowId = `excel-copy-first-row-${useId()}`;
const rulesId = `excel-copy-rules-${useId()}`;
const ruleExamples = '2: =D{row}\n5: =OR(E{row}="bug",E{row}="dev")';
const firstRow = ref("2");
const rules = ref("");
const previewResult = shallowRef<DataGridExtractPreview>();
const previewing = ref(false);
const copying = ref(false);
const error = ref("");
let session = 0;

const draft = computed<SpreadsheetCopyPreset>(() => ({
  firstRow: firstRow.value,
  rules: rules.value,
  columns: props.columns.map((column) => ({ ...column })),
}));
const targets = computed(() => new Set(spreadsheetCalculatedColumnTargets(draft.value, props.columns.length) ?? []));
const valid = computed(() => props.open && props.selectionValid && validSpreadsheetCopyPreset(draft.value));
const busy = computed(() => previewing.value || copying.value);
const ruleError = computed(() => (rules.value.trim() && !validSpreadsheetCopyPreset(draft.value) ? t("grid.copyExcelFormulaInvalidRules") : ""));

watch(
  () => props.open,
  (open) => {
    session++;
    previewing.value = false;
    copying.value = false;
    previewResult.value = undefined;
    error.value = "";
    if (open) {
      firstRow.value = props.preset?.firstRow ?? "2";
      rules.value = props.preset?.rules ?? "";
    }
  },
  { immediate: true },
);

watch([firstRow, rules], () => {
  previewResult.value = undefined;
  error.value = "";
});

watch(
  () => props.selectionValid,
  (selectionValid) => {
    if (!selectionValid) {
      session++;
      previewResult.value = undefined;
      previewing.value = false;
      copying.value = false;
      error.value = "";
    }
  },
);

onBeforeUnmount(() => {
  session++;
});

async function previewSelection() {
  if (!valid.value || busy.value) return;
  const current = session;
  previewing.value = true;
  previewResult.value = undefined;
  error.value = "";
  try {
    const result = await props.preview(draft.value);
    if (current === session && props.open && props.selectionValid) previewResult.value = result;
  } catch (cause: unknown) {
    if (current === session) error.value = cause instanceof Error ? cause.message : String(cause);
  } finally {
    if (current === session) previewing.value = false;
  }
}

async function performSaveAndCopy() {
  if (!valid.value || busy.value) return;
  const current = session;
  copying.value = true;
  error.value = "";
  try {
    const copied = await props.saveAndCopy(draft.value);
    if (current !== session || !props.open) return;
    if (copied) emit("update:open", false);
    else error.value = t("grid.copyExtractorCopyFailed");
  } catch (cause: unknown) {
    if (current === session) error.value = cause instanceof Error ? cause.message : String(cause);
  } finally {
    if (current === session) copying.value = false;
  }
}

function performRemovePreset() {
  if (busy.value || !props.selectionValid) return;
  try {
    props.removePreset();
  } catch (cause: unknown) {
    error.value = cause instanceof Error ? cause.message : String(cause);
  }
}
</script>

<template>
  <Dialog :open="open" @update:open="emit('update:open', $event)">
    <DialogContent class="flex max-h-[90dvh] flex-col gap-4 sm:max-w-[720px]">
      <DialogHeader>
        <DialogTitle>{{ t("grid.copyExcelPresetConfigure") }}</DialogTitle>
        <DialogDescription>{{ t("grid.copyExcelPresetDescription") }}</DialogDescription>
      </DialogHeader>

      <div class="min-h-0 space-y-4 overflow-y-auto pr-1">
        <p class="rounded-md border bg-muted/40 p-3 text-sm">{{ t("grid.copyExcelPresetReplacementHint") }}</p>
        <p v-if="hasSavedPreset && !preset" class="rounded-md border p-3 text-sm text-muted-foreground">{{ t("grid.copyExcelPresetSelectionMismatch") }}</p>

        <div class="space-y-1.5">
          <Label :for="firstRowId">{{ t("grid.copyExcelFormulaFirstRow") }}</Label>
          <Input :id="firstRowId" :model-value="firstRow" inputmode="numeric" class="w-32" :disabled="busy || !selectionValid" @update:model-value="firstRow = String($event)" />
        </div>

        <div class="space-y-1.5">
          <Label :for="rulesId">{{ t("grid.copyExcelPresetRulesLabel") }}</Label>
          <textarea :id="rulesId" v-model="rules" :placeholder="ruleExamples" :disabled="busy || !selectionValid" rows="4" maxlength="4096" class="w-full resize-y rounded-md border bg-background p-2 font-mono text-sm" />
          <p class="text-xs text-muted-foreground">{{ t("grid.copyExcelPresetRulesHint") }}</p>
        </div>

        <div class="space-y-1.5">
          <p class="text-sm font-medium">{{ t("grid.copyExcelPresetOutputColumns") }}</p>
          <div class="max-h-36 space-y-0.5 overflow-y-auto rounded-md border p-2 text-sm">
            <div v-for="(column, index) in columns" :key="column.resultIndex" class="flex items-center gap-2 rounded px-1 py-0.5" :class="{ 'bg-primary/10': targets.has(index) }">
              <span class="w-8 shrink-0 text-right font-mono text-muted-foreground">{{ index + 1 }}.</span>
              <span class="min-w-0 flex-1 truncate" :title="column.displayName">{{ column.displayName }}</span>
              <span v-if="targets.has(index)" class="shrink-0 text-xs text-primary">{{ t("grid.copyExcelPresetCalculatedColumn") }}</span>
            </div>
          </div>
        </div>

        <p v-if="!selectionValid || error || ruleError" role="alert" class="text-sm text-destructive">{{ !selectionValid ? t("grid.copyExtractorSelectionChanged") : error || ruleError }}</p>
        <div v-if="previewResult" class="space-y-1.5">
          <p class="text-sm font-medium">{{ t("grid.copyExtractorPreview") }}</p>
          <p v-if="previewResult.truncated" class="text-xs text-muted-foreground">{{ t("grid.copyExcelPresetPreviewTruncated", { shown: previewResult.rowCount, total: previewResult.sourceRowCount }) }}</p>
          <pre class="max-h-48 overflow-auto whitespace-pre rounded-md border bg-muted/30 p-2 font-mono text-xs">{{ previewResult.text }}</pre>
        </div>
      </div>

      <DialogFooter class="flex flex-wrap items-center gap-2 sm:justify-between">
        <Button v-if="hasSavedPreset" variant="outline" :disabled="busy || !selectionValid" @click="performRemovePreset">{{ t("grid.copyExcelPresetRemove") }}</Button>
        <div class="ml-auto flex flex-wrap items-center gap-2">
          <Button variant="outline" @click="emit('update:open', false)">{{ t("common.cancel") }}</Button>
          <Button variant="outline" :disabled="!valid || busy" @click="previewSelection">{{ t(previewing ? "grid.copyExcelPresetPreviewing" : "grid.copyExtractorPreview") }}</Button>
          <Button :disabled="!valid || busy" @click="performSaveAndCopy">{{ t(copying ? "grid.copyExcelPresetCopying" : "grid.copyExcelPresetSaveAndCopy") }}</Button>
        </div>
      </DialogFooter>
    </DialogContent>
  </Dialog>
</template>
