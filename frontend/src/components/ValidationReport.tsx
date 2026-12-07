/**
 * Validation report modal.
 *
 * Self-contained overlay that renders the result of an import comparison
 * (`buildValidationReport` from `./fileIo`): whether the sheet names match,
 * the per-sheet row counts, and the cell-level `mismatches` table
 * (cell / expected / actual). Closed via a backdrop click, the × button, or
 * the `onClose` callback.
 */

import type { ValidationReport } from "../lib/fileIo";

interface ValidationReportProps {
  report: ValidationReport;
  onClose: () => void;
}

export default function ValidationReportModal({ report, onClose }: ValidationReportProps) {
  const totalMismatches = report.perSheet.reduce((sum, s) => sum + s.mismatches.length, 0);

  return (
    <div className="validation-overlay" onClick={onClose}>
      <div
        className="validation-modal"
        role="dialog"
        aria-modal="true"
        aria-label="导入验证报告"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="validation-header">
          <h2 className="validation-title">导入验证报告</h2>
          <button
            type="button"
            className="validation-close"
            onClick={onClose}
            aria-label="关闭"
          >
            ×
          </button>
        </div>

        <div className="validation-body">
          <div
            className={`validation-badge ${report.sheetNamesMatch ? "ok" : "warn"}`}
            role="status"
          >
            {report.sheetNamesMatch ? "工作表名称一致" : "工作表名称不一致"}
          </div>

          {report.perSheet.map((sheet) => (
            <section key={sheet.name} className="validation-sheet">
              <div className="validation-sheet-title">
                <strong className="validation-sheet-name">{sheet.name}</strong>
                <span className="validation-rows">共 {sheet.rows} 行</span>
              </div>

              {sheet.mismatches.length > 0 ? (
                <div className="validation-table-wrap">
                  <table className="validation-table">
                    <thead>
                      <tr>
                        <th>单元格</th>
                        <th>期望值</th>
                        <th>实际值</th>
                      </tr>
                    </thead>
                    <tbody>
                      {sheet.mismatches.map((m, i) => (
                        <tr key={`${sheet.name}-${m.cell}-${i}`}>
                          <td className="validation-cell-ref">{m.cell}</td>
                          <td>{m.expected}</td>
                          <td>{m.actual}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              ) : (
                <p className="validation-empty">无差异</p>
              )}
            </section>
          ))}

          {report.sheetNamesMatch && totalMismatches === 0 ? (
            <p className="validation-ok-note">导入结果与现有数据一致。</p>
          ) : null}
        </div>
      </div>
    </div>
  );
}
