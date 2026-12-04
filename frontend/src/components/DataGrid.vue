<script setup lang="ts">
import { computed, ref } from "vue";
import { DataTable, type ColumnDef } from "@adapttable/vue-unstyled";
import { editing } from "@adapttable/vue-unstyled/editing";

import { importCsv } from "../lib/csv";
import type { Column, Row } from "../lib/table";
import { columns, editCellByHost, replaceData, visRows } from "../store";

const gridColumns = computed<ColumnDef<Row>[]>(() =>
  columns.value.map((c) => ({
    key: c.key,
    header: c.title,
    editable: true,
    sortable: true,
    editor: c.type === "number" ? "number" : undefined,
  }))
);

const rowKey = (row: Row) => row.id;

const features = [
  editing<Row>((row, key, value) => {
    editCellByHost(row.id, key, value);
  }),
];

// --- CSV import control ---
const delimiter = ref(",");
const encoding = ref("utf-8");
const hasHeader = ref(true);
const importError = ref("");

function inferType(key: string, rows: Row[]): Column["type"] {
  const values = rows
    .map((r) => r[key])
    .filter((v) => v !== "" && v != null);
  if (values.length > 0 && values.every((v) => !Number.isNaN(Number(v)))) {
    return "number";
  }
  return "text";
}

async function onFileChange(event: Event) {
  const input = event.target as HTMLInputElement;
  const file = input.files?.[0];
  if (!file) return;
  try {
    const result = await importCsv(file, {
      delimiter: delimiter.value,
      encoding: encoding.value,
      has_header: hasHeader.value,
    });
    const newCols: Column[] = result.columns.map((k) => ({
      key: k,
      title: k,
      type: inferType(k, result.rows),
    }));
    replaceData(newCols, result.rows);
    importError.value = "";
  } catch (err) {
    importError.value = String(err);
  } finally {
    input.value = "";
  }
}
</script>

<template>
  <div class="data-grid">
    <div class="grid-toolbar">
      <div class="grid-toolbar-group">
        <span>导入 CSV：</span>
        <label class="file-label">
          选择文件
          <input type="file" accept=".csv,.txt" @change="onFileChange" />
        </label>
        <label>
          分隔符
          <select v-model="delimiter">
            <option value=",">逗号 ,</option>
            <option value=";">分号 ;</option>
            <option value="&#9;">制表符 Tab</option>
            <option value="|">竖线 |</option>
          </select>
        </label>
        <label>
          编码
          <select v-model="encoding">
            <option value="utf-8">UTF-8</option>
            <option value="gbk">GBK</option>
            <option value="big5">Big5</option>
            <option value="latin-1">Latin-1</option>
          </select>
        </label>
        <label class="checkbox-label">
          <input type="checkbox" v-model="hasHeader" />
          首行为表头
        </label>
      </div>
      <span v-if="importError" class="grid-error">{{ importError }}</span>
    </div>
    <div class="grid-body">
      <DataTable
        :data="visRows"
        :columns="gridColumns"
        :row-key="rowKey"
        :features="features"
        :url-sync="false"
      />
    </div>
  </div>
</template>

<style scoped>
.data-grid {
  display: flex;
  flex-direction: column;
  height: 100%;
}
.grid-toolbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 8px 12px;
  border-bottom: 1px solid rgba(127, 127, 127, 0.25);
  font-size: 13px;
}
.grid-toolbar-group {
  display: flex;
  align-items: center;
  gap: 12px;
  flex-wrap: wrap;
}
.grid-toolbar label {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}
.file-label {
  padding: 4px 10px;
  border: 1px solid rgba(127, 127, 127, 0.35);
  border-radius: 6px;
  cursor: pointer;
  background: rgba(127, 127, 127, 0.1);
}
.file-label input {
  display: none;
}
.grid-error {
  color: #d9534f;
}
.grid-body {
  flex: 1;
  min-height: 0;
  overflow: auto;
}
</style>
