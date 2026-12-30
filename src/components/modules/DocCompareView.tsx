import { useState } from 'react';
import {
  AlertCircle,
  ArrowRight,
  Download,
  FileText,
  FolderOpen,
  GitCompareArrows,
  Loader2,
  Upload,
} from 'lucide-react';
import type { DiffRow, NativeConvertResult, NativeFileEntry } from '../../types/desktop';

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

/** Tô màu theo từng từ chính xác bằng LCS khi 1 dòng bị sửa (replace) */
function renderWordDiff(oldText: string, newText: string, side: 'old' | 'new') {
  const oWords = oldText.split(/(\s+)/);
  const nWords = newText.split(/(\s+)/);
  const m = oWords.length;
  const n = nWords.length;

  // Nếu dòng quá dài (>180 token), dùng fallback nhanh theo tần suất để tránh lag UI
  if (m * n > 32400) {
    const base = side === 'old' ? oWords : nWords;
    const other = new Set((side === 'old' ? nWords : oWords).filter((w) => w.trim().length > 0));
    return base.map((tok, i) => {
      if (!tok.trim() || other.has(tok)) return <span key={i}>{tok}</span>;
      return (
        <mark
          key={i}
          className={
            side === 'old'
              ? 'rounded bg-brick/20 text-brick font-bold px-0.5 line-through'
              : 'rounded bg-moss/20 text-moss font-bold px-0.5'
          }
        >
          {tok}
        </mark>
      );
    });
  }

  const dp: number[][] = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
  for (let i = m - 1; i >= 0; i--) {
    for (let j = n - 1; j >= 0; j--) {
      if (oWords[i] === nWords[j]) {
        dp[i][j] = dp[i + 1][j + 1] + 1;
      } else {
        dp[i][j] = dp[i + 1][j] >= dp[i][j + 1] ? dp[i + 1][j] : dp[i][j + 1];
      }
    }
  }

  const sameOld = new Array(m).fill(false);
  const sameNew = new Array(n).fill(false);
  let i = 0;
  let j = 0;
  while (i < m && j < n) {
    if (oWords[i] === nWords[j]) {
      sameOld[i] = true;
      sameNew[j] = true;
      i++;
      j++;
    } else if (dp[i + 1][j] >= dp[i][j + 1]) {
      i++;
    } else {
      j++;
    }
  }

  const base = side === 'old' ? oWords : nWords;
  const sameFlags = side === 'old' ? sameOld : sameNew;

  return base.map((tok, idx) => {
    if (!tok.trim() || sameFlags[idx]) return <span key={idx}>{tok}</span>;
    return (
      <mark
        key={idx}
        className={
          side === 'old'
            ? 'rounded bg-brick/20 text-brick font-bold px-0.5 line-through'
            : 'rounded bg-moss/20 text-moss font-bold px-0.5'
        }
      >
        {tok}
      </mark>
    );
  });
}

export function DocCompareView({
  notify,
}: {
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}) {
  const desktop = window.thuyLoiDesktop;
  const isDesktop = Boolean(desktop?.isDesktop && desktop?.convert);

  const [oldFile, setOldFile] = useState<NativeFileEntry | null>(null);
  const [newFile, setNewFile] = useState<NativeFileEntry | null>(null);
  const [onlyDiff, setOnlyDiff] = useState(true);
  const [busy, setBusy] = useState(false);
  const [result, setResult] = useState<NativeConvertResult | null>(null);

  const pickFile = async (slot: 'old' | 'new') => {
    if (!desktop?.pickFiles) {
      notify('Tính năng này chạy trên bản app Windows (.exe).', 'warning');
      return;
    }
    const picked = await desktop.pickFiles([
      { name: 'Văn bản (Word, PDF, TXT)', extensions: ['docx', 'pdf', 'txt'] },
    ]);
    const f = picked?.[0];
    if (!f) return;
    if (slot === 'old') setOldFile(f);
    else setNewFile(f);
    setResult(null);
  };

  const runCompare = async (saveHtml = false) => {
    if (!oldFile || !newFile || !desktop?.convert) {
      notify('Hãy chọn đủ 2 tệp (Bản cũ và Bản mới).', 'warning');
      return;
    }
    setBusy(true);
    try {
      const res = await desktop.convert({
        action: 'doc_compare',
        files: [oldFile.path, newFile.path],
        options: { saveHtml },
      });
      setResult(res);
      if (res.ok) {
        if (saveHtml && res.output) {
          notify('Đã xuất báo cáo so sánh HTML đầy đủ!', 'success');
        } else {
          const diffTotal = (res.addedCount ?? 0) + (res.removedCount ?? 0) + (res.changedCount ?? 0);
          notify(
            diffTotal === 0
              ? 'Hai tệp giống nhau 100%!'
              : `Phát hiện ${diffTotal} dòng khác biệt (độ giống ${res.similarityPct ?? 0}%).`,
            diffTotal === 0 ? 'success' : 'info'
          );
        }
      } else {
        notify(res.error || 'Không so sánh được hai tệp.', 'warning');
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi không xác định.';
      setResult({ ok: false, error: msg });
      notify(msg, 'warning');
    } finally {
      setBusy(false);
    }
  };

  const rows: DiffRow[] = (result?.diffRows ?? []).filter((r) => (onlyDiff ? r.type !== 'equal' : true));

  return (
    <div className="space-y-5">
      {/* Khung chọn 2 tệp */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-5">
        <div className="flex items-start gap-3">
          <span className="rounded-2xl bg-hydro-light p-2.5 text-hydro shrink-0">
            <GitCompareArrows className="w-6 h-6" />
          </span>
          <div>
            <h2 className="text-lg sm:text-xl font-extrabold text-ink">
              So sánh 2 file Word / PDF tìm điểm khác nhau
            </h2>
            <p className="text-xs sm:text-sm text-ink-muted mt-0.5">
              Chạy <strong>100% offline</strong> bằng <code>python-docx + PyMuPDF + difflib</code> — tự động tô đỏ chỗ bị xóa, xanh chỗ mới thêm và gạch đúng từng từ/số bị sửa.
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-11 gap-4 items-stretch">
          {/* Bản cũ */}
          <button
            type="button"
            onClick={() => pickFile('old')}
            className="lg:col-span-5 rounded-2xl border-2 border-dashed border-brick/35 bg-brick-light/25 hover:bg-brick-light/45 p-5 flex flex-col items-center justify-center text-center transition-colors cursor-pointer"
          >
            {oldFile ? (
              <>
                <FileText className="w-7 h-7 text-brick mb-2" />
                <span className="text-[11px] font-bold uppercase text-brick">Bản cũ (Gốc)</span>
                <p className="text-sm font-extrabold text-ink mt-1 break-all">{oldFile.name}</p>
                <p className="text-xs text-ink-muted mt-0.5">{formatBytes(oldFile.size)}</p>
              </>
            ) : (
              <>
                <Upload className="w-7 h-7 text-brick mb-2" />
                <span className="text-sm font-extrabold text-ink">1. Chọn Bản cũ (Gốc)</span>
                <span className="text-xs text-ink-muted mt-1">Hỗ trợ .docx, .pdf, .txt</span>
              </>
            )}
          </button>

          <div className="lg:col-span-1 flex items-center justify-center">
            <span className="rounded-full bg-paper-deep p-2.5 text-hydro rotate-90 lg:rotate-0">
              <ArrowRight className="w-5 h-5 stroke-[2.5]" />
            </span>
          </div>

          {/* Bản mới */}
          <button
            type="button"
            onClick={() => pickFile('new')}
            className="lg:col-span-5 rounded-2xl border-2 border-dashed border-moss/40 bg-moss-light/30 hover:bg-moss-light/55 p-5 flex flex-col items-center justify-center text-center transition-colors cursor-pointer"
          >
            {newFile ? (
              <>
                <FileText className="w-7 h-7 text-moss mb-2" />
                <span className="text-[11px] font-bold uppercase text-moss">Bản mới (Đối chiếu)</span>
                <p className="text-sm font-extrabold text-ink mt-1 break-all">{newFile.name}</p>
                <p className="text-xs text-ink-muted mt-0.5">{formatBytes(newFile.size)}</p>
              </>
            ) : (
              <>
                <Upload className="w-7 h-7 text-moss mb-2" />
                <span className="text-sm font-extrabold text-ink">2. Chọn Bản mới (Cần so)</span>
                <span className="text-xs text-ink-muted mt-1">Hỗ trợ .docx, .pdf, .txt</span>
              </>
            )}
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          <button
            onClick={() => runCompare(false)}
            disabled={busy || !oldFile || !newFile || !isDesktop}
            className="btn-brass inline-flex items-center gap-2 rounded-2xl px-6 py-3 text-sm font-extrabold cursor-pointer disabled:opacity-45"
          >
            {busy ? <Loader2 className="w-4 h-4 animate-spin" /> : <GitCompareArrows className="w-4 h-4" />}
            <span>{busy ? 'Đang so sánh...' : 'So sánh ngay'}</span>
          </button>

          {result?.ok && (
            <button
              onClick={() => runCompare(true)}
              disabled={busy}
              className="btn-hydro inline-flex items-center gap-2 rounded-2xl px-5 py-3 text-xs font-extrabold cursor-pointer disabled:opacity-45"
            >
              <Download className="w-4 h-4" />
              <span>Xuất báo cáo HTML để in/gửi</span>
            </button>
          )}

          {result?.ok && result.output && (
            <button
              onClick={() => desktop?.showInFolder(result.output!)}
              className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-4 py-2.5 text-xs font-bold text-hydro cursor-pointer"
            >
              <FolderOpen className="w-4 h-4" />
              <span>Mở file báo cáo</span>
            </button>
          )}
        </div>

        {result && !result.ok && (
          <div className="rounded-2xl border border-brick/30 bg-brick-light p-3.5 text-xs text-brick flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span className="font-bold">{result.error}</span>
          </div>
        )}
      </section>

      {/* Kết quả so sánh */}
      {result?.ok && (
        <section className="draft-card rounded-3xl p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap gap-2 text-xs font-bold">
              <span className="rounded-full bg-hydro-light text-hydro px-3 py-1 font-mono">
                Giống nhau: {result.similarityPct ?? 0}%
              </span>
              <span className="rounded-full bg-moss-light text-moss px-3 py-1 font-mono">
                + Thêm mới: {result.addedCount ?? 0} dòng
              </span>
              <span className="rounded-full bg-brick-light text-brick px-3 py-1 font-mono">
                − Đã xóa: {result.removedCount ?? 0} dòng
              </span>
              <span className="rounded-full bg-amber-light text-amber-dark px-3 py-1 font-mono">
                ~ Bị sửa: {result.changedCount ?? 0} dòng
              </span>
            </div>

            <label className="inline-flex items-center gap-2 text-xs font-bold text-ink cursor-pointer">
              <input
                type="checkbox"
                checked={onlyDiff}
                onChange={(e) => setOnlyDiff(e.target.checked)}
                className="accent-hydro w-4 h-4"
              />
              <span>Chỉ hiện dòng khác nhau</span>
            </label>
          </div>

          {rows.length === 0 ? (
            <div className="rounded-2xl border border-moss/30 bg-moss-light/50 p-6 text-center text-sm font-bold text-moss">
              Không tìm thấy điểm khác biệt nào giữa 2 tệp!
            </div>
          ) : (
            <div className="overflow-x-auto rounded-2xl border border-border-line bg-white">
              <table className="w-full text-xs sm:text-sm border-collapse table-fixed min-w-[680px]">
                <thead>
                  <tr className="bg-hydro text-white text-left">
                    <th className="w-24 px-3 py-2.5 font-bold">Loại</th>
                    <th className="w-1/2 px-3 py-2.5 font-bold border-l border-white/15 truncate">
                      Bản cũ: {result.oldName}
                    </th>
                    <th className="w-1/2 px-3 py-2.5 font-bold border-l border-white/15 truncate">
                      Bản mới: {result.newName}
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {rows.map((r, idx) => (
                    <tr
                      key={idx}
                      className={
                        r.type === 'delete'
                          ? 'bg-brick-light/55 border-t border-border-line/70'
                          : r.type === 'insert'
                          ? 'bg-moss-light/55 border-t border-border-line/70'
                          : r.type === 'replace'
                          ? 'bg-amber-light/45 border-t border-border-line/70'
                          : 'bg-white border-t border-border-line/50 text-ink-muted'
                      }
                    >
                      <td className="px-3 py-2 align-top font-bold text-[11px] whitespace-nowrap">
                        {r.type === 'delete' && <span className="text-brick">− Đã xóa</span>}
                        {r.type === 'insert' && <span className="text-moss">+ Thêm mới</span>}
                        {r.type === 'replace' && <span className="text-amber-dark">~ Đã sửa</span>}
                        {r.type === 'equal' && <span>Giống</span>}
                      </td>
                      <td className="px-3 py-2 align-top border-l border-border-line/60 break-words leading-relaxed">
                        {r.type === 'replace' ? renderWordDiff(r.old, r.new, 'old') : r.old}
                      </td>
                      <td className="px-3 py-2 align-top border-l border-border-line/60 break-words leading-relaxed">
                        {r.type === 'replace' ? renderWordDiff(r.old, r.new, 'new') : r.new}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {(result.totalRows ?? 0) > 500 && (
            <p className="text-xs text-ink-muted">
              Đang hiển thị 500 / {result.totalRows} dòng. Bấm <strong>&ldquo;Xuất báo cáo HTML&rdquo;</strong> để xem toàn bộ.
            </p>
          )}
        </section>
      )}
    </div>
  );
}
