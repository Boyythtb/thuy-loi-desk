import { useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Download,
  FilePlus2,
  Plus,
  Trash2,
  Upload,
} from 'lucide-react';
import type { SpreadsheetData } from '../../types/app';
import { createId, formatNumberVN } from '../../lib/utils';
import { ConfirmDialog } from '../ui/ConfirmDialog';

interface SpreadsheetViewProps {
  sheets: SpreadsheetData[];
  onChange: (sheets: SpreadsheetData[]) => void;
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}

function parseNumericCell(val: string): number | null {
  const cleaned = val.trim().replace(/\s+/g, '').replace(/,/g, '');
  if (!cleaned) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

export function SpreadsheetView({ sheets, onChange, notify }: SpreadsheetViewProps) {
  const [activeId, setActiveId] = useState<string>(sheets[0]?.id ?? '');
  const [deleteSheetId, setDeleteSheetId] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const active = sheets.find((s) => s.id === activeId) ?? sheets[0];

  const updateActive = (updater: (sheet: SpreadsheetData) => SpreadsheetData) => {
    onChange(
      sheets.map((s) =>
        s.id === active.id ? { ...updater(s), updatedAt: new Date().toISOString() } : s
      )
    );
  };

  const addNewSheet = () => {
    const newSheet: SpreadsheetData = {
      id: createId('sheet'),
      name: `Bảng mới ${sheets.length + 1}`,
      headers: ['STT', 'Hạng mục / Nội dung', 'Đơn vị', 'Số lượng', 'Ghi chú'],
      rows: [
        ['1', '', '', '', ''],
        ['2', '', '', '', ''],
      ],
      updatedAt: new Date().toISOString(),
    };
    onChange([newSheet, ...sheets]);
    setActiveId(newSheet.id);
    notify('Đã tạo bảng tính mới.', 'success');
  };

  const addRow = () => {
    updateActive((s) => ({
      ...s,
      rows: [...s.rows, s.headers.map((_, i) => (i === 0 ? String(s.rows.length + 1) : ''))],
    }));
  };

  const removeRow = (rowIndex: number) => {
    updateActive((s) => ({
      ...s,
      rows: s.rows.filter((_, idx) => idx !== rowIndex),
    }));
  };

  const addColumn = () => {
    updateActive((s) => ({
      ...s,
      headers: [...s.headers, `Cột ${s.headers.length + 1}`],
      rows: s.rows.map((r) => [...r, '']),
    }));
  };

  const handleImportExcel = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const firstSheetName = wb.SheetNames[0];
      if (!firstSheetName) {
        notify('File Excel không có trang tính nào.', 'warning');
        return;
      }
      const ws = wb.Sheets[firstSheetName];
      const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
      if (matrix.length === 0) {
        notify('Trang tính Excel đang trống.', 'warning');
        return;
      }
      const maxCols = Math.max(...matrix.map((r) => (Array.isArray(r) ? r.length : 0)), 1);
      const headerRow = (matrix[0] as unknown[]).map((v, i) => String(v ?? '').trim() || `Cột ${i + 1}`);
      while (headerRow.length < maxCols) headerRow.push(`Cột ${headerRow.length + 1}`);

      const bodyRows = matrix.slice(1).map((row) => {
        const arr = (row as unknown[]).map((v) => String(v ?? ''));
        while (arr.length < maxCols) arr.push('');
        return arr;
      });

      const imported: SpreadsheetData = {
        id: createId('sheet'),
        name: file.name.replace(/\.(xlsx|xls|csv)$/i, ''),
        headers: headerRow,
        rows: bodyRows.length > 0 ? bodyRows : [headerRow.map(() => '')],
        updatedAt: new Date().toISOString(),
      };
      onChange([imported, ...sheets]);
      setActiveId(imported.id);
      notify(`Đã nhập "${file.name}" (${bodyRows.length} dòng).`, 'success');
    } catch {
      notify('Không đọc được file. Hãy chọn file .xlsx, .xls hoặc .csv hợp lệ.', 'warning');
    } finally {
      e.target.value = '';
    }
  };

  const handleExportExcel = () => {
    if (!active) return;
    const aoa = [active.headers, ...active.rows];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'DuLieu');
    const safeName = active.name.replace(/[^\p{L}\p{N}\-_ ]/gu, '').trim() || 'bang-tinh';
    XLSX.writeFile(wb, `${safeName}.xlsx`);
    notify(`Đã xuất file Excel "${safeName}.xlsx".`, 'success');
  };

  const handleDeleteSheet = () => {
    if (!deleteSheetId || sheets.length <= 1) {
      setDeleteSheetId(null);
      notify('Cần giữ lại ít nhất 1 bảng tính.', 'warning');
      return;
    }
    const remaining = sheets.filter((s) => s.id !== deleteSheetId);
    onChange(remaining);
    setActiveId(remaining[0].id);
    setDeleteSheetId(null);
    notify('Đã xóa bảng tính.', 'info');
  };

  if (!active) return null;

  // Thống kê nhanh cho từng cột số
  const columnStats = active.headers.map((_, colIdx) => {
    const nums = active.rows
      .map((r) => parseNumericCell(r[colIdx] ?? ''))
      .filter((v): v is number => v !== null);
    if (nums.length === 0) return null;
    const sum = nums.reduce((a, b) => a + b, 0);
    return {
      count: nums.length,
      sum,
      avg: sum / nums.length,
    };
  });

  return (
    <div className="space-y-4">
      {/* Thanh chọn bảng + Nhập/Xuất Excel */}
      <div className="draft-card rounded-3xl p-4 sm:p-5 flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          {sheets.map((sh) => (
            <button
              key={sh.id}
              onClick={() => setActiveId(sh.id)}
              className={`rounded-xl px-3.5 py-2 text-xs sm:text-sm font-bold cursor-pointer transition-all ${
                sh.id === active.id
                  ? 'bg-hydro text-white shadow-[0_2px_0_#0a4250]'
                  : 'btn-paper text-ink-muted'
              }`}
            >
              {sh.name}
            </button>
          ))}
          <button
            onClick={addNewSheet}
            className="btn-paper inline-flex items-center gap-1 rounded-xl px-3 py-2 text-xs font-bold text-hydro cursor-pointer"
          >
            <FilePlus2 className="w-4 h-4" />
            <span>Bảng mới</span>
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            className="hidden"
            onChange={handleImportExcel}
          />
          <button
            onClick={() => fileInputRef.current?.click()}
            className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold cursor-pointer"
          >
            <Upload className="w-4 h-4 text-hydro" />
            <span>Mở Excel</span>
          </button>
          <button
            onClick={handleExportExcel}
            className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold cursor-pointer"
          >
            <Download className="w-4 h-4" />
            <span>Xuất Excel (.xlsx)</span>
          </button>
          {sheets.length > 1 && (
            <button
              onClick={() => setDeleteSheetId(active.id)}
              className="rounded-xl p-2 text-ink-muted hover:bg-brick-light hover:text-brick transition-colors cursor-pointer"
              aria-label="Xóa bảng này"
            >
              <Trash2 className="w-4 h-4" />
            </button>
          )}
        </div>
      </div>

      {/* Tên bảng & thao tác dòng cột */}
      <div className="draft-card rounded-3xl p-4 sm:p-5 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex-1 max-w-md">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Tên bảng tính</label>
            <input
              type="text"
              value={active.name}
              onChange={(e) => updateActive((s) => ({ ...s, name: e.target.value }))}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm font-bold text-ink"
            />
          </div>
          <div className="flex flex-wrap gap-2">
            <button
              onClick={addRow}
              className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3 py-2 text-xs font-bold cursor-pointer"
            >
              <Plus className="w-4 h-4 text-moss" />
              <span>Thêm dòng</span>
            </button>
            <button
              onClick={addColumn}
              className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3 py-2 text-xs font-bold cursor-pointer"
            >
              <Plus className="w-4 h-4 text-amber-brass" />
              <span>Thêm cột</span>
            </button>
          </div>
        </div>

        {/* Bảng nhập liệu */}
        <div className="overflow-x-auto rounded-2xl border border-border-line">
          <table className="w-full border-collapse text-sm min-w-[640px]">
            <thead>
              <tr className="bg-hydro text-white">
                {active.headers.map((header, colIdx) => (
                  <th key={colIdx} className="border-r border-white/15 p-1.5 text-left font-bold">
                    <input
                      type="text"
                      value={header}
                      onChange={(e) =>
                        updateActive((s) => {
                          const next = [...s.headers];
                          next[colIdx] = e.target.value;
                          return { ...s, headers: next };
                        })
                      }
                      className="w-full rounded-lg bg-white/10 px-2.5 py-1.5 text-xs sm:text-sm font-bold text-white placeholder:text-white/60 focus:bg-white/20"
                    />
                  </th>
                ))}
                <th className="w-11 px-2 text-center text-xs">Xóa</th>
              </tr>
            </thead>
            <tbody>
              {active.rows.map((row, rowIdx) => (
                <tr key={rowIdx} className={rowIdx % 2 === 0 ? 'bg-white' : 'bg-surface-soft'}>
                  {active.headers.map((_, colIdx) => (
                    <td key={colIdx} className="border-t border-r border-border-line/70 p-1">
                      <input
                        type="text"
                        value={row[colIdx] ?? ''}
                        onChange={(e) =>
                          updateActive((s) => {
                            const nextRows = s.rows.map((r, rIdx) => {
                              if (rIdx !== rowIdx) return r;
                              const copy = [...r];
                              copy[colIdx] = e.target.value;
                              return copy;
                            });
                            return { ...s, rows: nextRows };
                          })
                        }
                        className="w-full rounded-lg px-2.5 py-1.5 text-sm text-ink bg-transparent focus:bg-amber-light/40"
                      />
                    </td>
                  ))}
                  <td className="border-t border-border-line/70 text-center">
                    <button
                      onClick={() => removeRow(rowIdx)}
                      className="rounded-lg p-1.5 text-ink-muted hover:bg-brick-light hover:text-brick transition-colors cursor-pointer"
                      aria-label="Xóa dòng"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
            <tfoot>
              <tr className="bg-amber-light/70 border-t-2 border-amber-brass/35 font-mono text-xs">
                {columnStats.map((stat, colIdx) => (
                  <td key={colIdx} className="border-r border-border-line/70 px-3 py-2.5 text-ink">
                    {stat && colIdx > 0 ? (
                      <div>
                        <div className="font-bold">Tổng: {formatNumberVN(stat.sum, 2)}</div>
                        <div className="text-[11px] text-ink-muted">TB: {formatNumberVN(stat.avg, 2)}</div>
                      </div>
                    ) : colIdx === 0 ? (
                      <span className="font-sans font-bold text-amber-dark">Tự tính</span>
                    ) : (
                      <span className="text-ink-muted/60">—</span>
                    )}
                  </td>
                ))}
                <td />
              </tr>
            </tfoot>
          </table>
        </div>
        <p className="text-xs text-ink-muted">
          Mẹo: Cột có chứa số sẽ tự động hiện dòng <strong>Tổng</strong> và <strong>Trung bình</strong> ở cuối bảng. Có thể mở file Excel từ máy tính lên sửa rồi xuất lại file `.xlsx`.
        </p>
      </div>

      <ConfirmDialog
        open={Boolean(deleteSheetId)}
        title="Xóa bảng tính này?"
        message="Toàn bộ dữ liệu dòng cột trong bảng tính này sẽ bị xóa."
        confirmText="Xóa"
        onConfirm={handleDeleteSheet}
        onCancel={() => setDeleteSheetId(null)}
      />
    </div>
  );
}
