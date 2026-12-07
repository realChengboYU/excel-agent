import { useMemo, useRef } from "react";
import { DataTable, type ColumnDef } from "@adapttable/unstyled";
import { editing } from "@adapttable/unstyled/editing";

import { importCsv } from "../lib/csv";
import type { Column, Row } from "../lib/table";
import { useTable } from "../store";

function inferType(key: string, rows: Row[]): Column["type"] {
  const values = rows.map((r) => r[key]).filter((v) => v !== "" && v != null);
  if (values.length > 0 && values.every((v) => !Number.isNaN(Number(v)))) {
    return "number";
  }
  return "text";
}

export default function DataGrid() {
  const { state, visRows, columnKeys, replaceData, editCellByHost } = useTable();
  const fileRef = useRef<HTMLInputElement>(null);

  const gridColumns = useMemo<ColumnDef<Row>[]>(
    () =>
      state.columns.map((c) => ({
        key: c.key,
        header: c.title,
        editable: true,
        sortable: true,
        editor: c.type === "number" ? "number" : undefined,
      })),
    [state.columns]
  );

  const features = useMemo(
    () => [
      editing<Row>((row, key, nextValue) => {
        editCellByHost(row.id, key, nextValue);
      }),
    ],
    [editCellByHost]
  );

  const rowKey = (row: Row) => row.id;

  async function onFileChange(e: React.ChangeEvent<HTMLInputElement>) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const result = await importCsv(file, {
        delimiter: (document.getElementById("csv-delimiter") as HTMLSelectElement)?.value ?? ",",
        encoding: (document.getElementById("csv-encoding") as HTMLSelectElement)?.value ?? "utf-8",
        has_header: (document.getElementById("csv-header") as HTMLInputElement)?.checked ?? true,
      });
      const newCols: Column[] = result.columns.map((k) => ({
        key: k,
        title: k,
        type: inferType(k, result.rows),
      }));
      replaceData(newCols, result.rows);
    } catch (err) {
      // eslint-disable-next-line no-alert
      alert(`导入失败：${String(err)}`);
    } finally {
      if (fileRef.current) fileRef.current.value = "";
    }
  }

  return (
    <div className="data-grid">
      <div className="grid-toolbar">
        <div className="grid-toolbar-group">
          <span>导入 CSV：</span>
          <label className="file-label">
            选择文件
            <input
              ref={fileRef}
              type="file"
              accept=".csv,.txt"
              onChange={onFileChange}
            />
          </label>
          <label>
            分隔符
            <select id="csv-delimiter" defaultValue=",">
              <option value=",">逗号 ,</option>
              <option value=";">分号 ;</option>
              <option value="&#9;">制表符 Tab</option>
              <option value="|">竖线 |</option>
            </select>
          </label>
          <label>
            编码
            <select id="csv-encoding" defaultValue="utf-8">
              <option value="utf-8">UTF-8</option>
              <option value="gbk">GBK</option>
              <option value="big5">Big5</option>
              <option value="latin-1">Latin-1</option>
            </select>
          </label>
          <label className="checkbox-label">
            <input id="csv-header" type="checkbox" defaultChecked />
            首行为表头
          </label>
        </div>
        <span className="grid-hint">
          {visRows.length} 行 · {state.columns.length} 列
        </span>
      </div>
      <div className="grid-card">
        <div className="grid-titlebar">
          <span className="traffic">
            <span className="r" />
            <span className="y" />
            <span className="g" />
          </span>
          <span>Excel Agent · 示例表格</span>
        </div>
        <div className="grid-body">
          <DataTable
            data={visRows}
            columns={gridColumns}
            rowKey={rowKey}
            features={features}
            urlSync={false}
            paginationMode="infinite"
          />
        </div>
      </div>
    </div>
  );
}
