import { useRef, useState } from 'react';
import {
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileText,
  Languages,
  Loader2,
  Sparkles,
  Upload,
} from 'lucide-react';
import type { AiSettings } from '../../types/app';
import {
  TARGET_LANGUAGES,
  translateDocumentFile,
  type TargetLanguage,
  type TranslateFileResult,
  type TranslateMode,
  type TranslateProgress,
} from '../../lib/fileTranslator';

interface DocTranslatorViewProps {
  aiSettings: AiSettings;
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

export function DocTranslatorView({ aiSettings, notify }: DocTranslatorViewProps) {
  const fileRef = useRef<HTMLInputElement>(null);

  const [file, setFile] = useState<File | null>(null);
  const [targetLang, setTargetLang] = useState<TargetLanguage>('en');
  const [mode, setMode] = useState<TranslateMode>('replace');
  const [glossaryHint, setGlossaryHint] = useState('');
  const [isDragging, setIsDragging] = useState(false);

  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState<TranslateProgress | null>(null);
  const [result, setResult] = useState<TranslateFileResult | null>(null);

  const pickFile = (files: FileList | null) => {
    const f = files?.[0];
    if (!f) return;
    setFile(f);
    setResult(null);
    setProgress(null);
  };

  const handleTranslate = async () => {
    if (!file || busy) return;
    setBusy(true);
    setResult(null);
    setProgress({ stage: 'Đang khởi tạo...', percent: 2 });

    try {
      const res = await translateDocumentFile(
        file,
        targetLang,
        mode,
        aiSettings,
        glossaryHint,
        (p) => setProgress(p)
      );
      setResult(res);
      notify(`Đã dịch xong ${res.totalSegments} đoạn/ô trong "${file.name}"!`, 'success');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Không dịch được tệp.';
      notify(msg, 'warning');
      setProgress(null);
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="space-y-4">
      {/* Header giới thiệu */}
      <section className="draft-card rounded-3xl p-5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3">
          <span className="rounded-2xl bg-gradient-to-br from-hydro to-[#0a4250] text-white p-3 shadow-[0_3px_0_#083642]">
            <Languages className="w-6 h-6" />
          </span>
          <div>
            <h2 className="text-lg font-extrabold text-ink flex flex-wrap items-center gap-2">
              <span>Dịch tài liệu AI giữ nguyên định dạng</span>
              <span className="rounded-full bg-moss-light border border-moss/25 px-2.5 py-0.5 text-[11px] font-bold text-moss">
                Word · Excel · PDF · TXT
              </span>
            </h2>
            <p className="text-xs text-ink-muted mt-0.5">
              Dịch theo ngữ cảnh bằng AI sẵn có (Groq / Gemini / DeepSeek) — giữ nguyên bảng biểu, công thức Excel, header/footer và chọn được chế độ song ngữ.
            </p>
          </div>
        </div>
      </section>

      {/* Khu vực chọn file + cấu hình dịch */}
      <section className="draft-card rounded-3xl p-5 space-y-4">
        <input
          ref={fileRef}
          type="file"
          accept=".docx,.xlsx,.xls,.pdf,.txt,.md,.csv"
          className="hidden"
          onChange={(e) => {
            pickFile(e.target.files);
            e.target.value = '';
          }}
        />

        <div
          onClick={() => !busy && fileRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            if (!busy) pickFile(e.dataTransfer.files);
          }}
          className={`rounded-2xl border-2 border-dashed p-6 text-center transition-all cursor-pointer ${
            isDragging
              ? 'border-hydro bg-hydro-light/40'
              : file
                ? 'border-moss/50 bg-moss-light/25'
                : 'border-border-line bg-surface-soft hover:border-hydro/60'
          }`}
        >
          {file ? (
            <div className="space-y-1">
              <div className="inline-flex items-center gap-2 rounded-xl bg-white border border-moss/30 px-4 py-2 text-sm font-extrabold text-ink shadow-sm">
                <FileText className="w-4 h-4 text-hydro" />
                <span>{file.name}</span>
                <span className="text-xs font-semibold text-ink-muted">
                  ({Math.max(1, Math.round(file.size / 1024))} KB)
                </span>
              </div>
              <p className="text-xs text-ink-muted">Bấm vào đây để đổi sang tệp khác</p>
            </div>
          ) : (
            <div className="space-y-1.5">
              <Upload className="w-8 h-8 text-hydro mx-auto" />
              <p className="text-sm font-extrabold text-ink">
                Bấm để chọn file hoặc kéo-thả vào đây
              </p>
              <p className="text-xs text-ink-muted">
                Hỗ trợ: <strong>Word (.docx)</strong>, <strong>Excel (.xlsx, .xls)</strong>, <strong>PDF</strong>, <strong>TXT / MD / CSV</strong>
              </p>
            </div>
          )}
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
          <div className="space-y-1.5">
            <label className="block text-xs font-extrabold text-ink">Dịch sang ngôn ngữ</label>
            <select
              value={targetLang}
              onChange={(e) => setTargetLang(e.target.value as TargetLanguage)}
              disabled={busy}
              className="w-full rounded-2xl border border-border-line bg-surface-soft px-3.5 py-2.5 text-sm font-semibold text-ink focus:border-hydro"
            >
              {TARGET_LANGUAGES.map((l) => (
                <option key={l.code} value={l.code}>
                  {l.label}
                </option>
              ))}
            </select>
          </div>

          <div className="space-y-1.5">
            <label className="block text-xs font-extrabold text-ink">Kiểu hiển thị bản dịch</label>
            <div className="grid grid-cols-2 gap-2">
              <button
                type="button"
                disabled={busy}
                onClick={() => setMode('replace')}
                className={`rounded-2xl px-3 py-2.5 text-xs font-extrabold border transition-all cursor-pointer ${
                  mode === 'replace'
                    ? 'bg-hydro text-white border-hydro shadow-[0_2px_0_#093844]'
                    : 'bg-surface-soft text-ink border-border-line hover:border-hydro/50'
                }`}
              >
                Thay thế trực tiếp
              </button>
              <button
                type="button"
                disabled={busy}
                onClick={() => setMode('bilingual')}
                className={`rounded-2xl px-3 py-2.5 text-xs font-extrabold border transition-all cursor-pointer ${
                  mode === 'bilingual'
                    ? 'bg-hydro text-white border-hydro shadow-[0_2px_0_#093844]'
                    : 'bg-surface-soft text-ink border-border-line hover:border-hydro/50'
                }`}
              >
                Song ngữ (Gốc + Dịch)
              </button>
            </div>
          </div>
        </div>

        <div className="space-y-1.5">
          <label className="block text-xs font-extrabold text-ink">
            Ghi chú thuật ngữ / văn phong (tùy chọn)
          </label>
          <input
            type="text"
            value={glossaryHint}
            onChange={(e) => setGlossaryHint(e.target.value)}
            disabled={busy}
            placeholder="Ví dụ: chuyên ngành xây dựng thủy lợi, cáp quang, hoặc giữ nguyên tên công ty..."
            className="w-full rounded-2xl border border-border-line bg-surface-soft px-3.5 py-2.5 text-sm text-ink focus:border-hydro"
          />
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
          <button
            type="button"
            disabled={!file || busy}
            onClick={handleTranslate}
            className="btn-brass inline-flex items-center gap-2 rounded-2xl px-6 py-3 text-sm font-extrabold cursor-pointer disabled:opacity-45"
          >
            {busy ? <Loader2 className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4" />}
            <span>{busy ? 'Đang dịch tài liệu...' : 'Bắt đầu dịch ngay'}</span>
          </button>

          {progress && (
            <div className="flex-1 min-w-[240px] space-y-1">
              <div className="flex items-center justify-between text-xs font-bold text-ink-muted">
                <span>{progress.stage}</span>
                <span>{progress.percent}%</span>
              </div>
              <div className="h-2.5 w-full overflow-hidden rounded-full bg-surface-soft border border-border-line">
                <div
                  className="h-full bg-gradient-to-r from-hydro to-moss transition-all duration-300"
                  style={{ width: `${progress.percent}%` }}
                />
              </div>
            </div>
          )}
        </div>
      </section>

      {/* Kết quả + đối chiếu mẫu */}
      {result && (
        <section className="draft-card rounded-3xl p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2.5">
              <CheckCircle2 className="w-6 h-6 text-moss shrink-0" />
              <div>
                <h3 className="text-base font-extrabold text-ink">
                  Đã dịch xong ({result.totalSegments} đoạn/ô)
                </h3>
                <p className="text-xs text-ink-muted">
                  Tệp kết quả: <strong>{result.outputName}</strong> · AI sử dụng: {result.provider}
                </p>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => downloadBlob(result.blob, result.outputName)}
                className="btn-hydro inline-flex items-center gap-1.5 rounded-2xl px-4 py-2.5 text-xs font-extrabold cursor-pointer"
              >
                <Download className="w-4 h-4" />
                <span>Tải {result.outputName}</span>
              </button>

              {result.altDocxBlob && result.altDocxName && (
                <button
                  type="button"
                  onClick={() => downloadBlob(result.altDocxBlob!, result.altDocxName!)}
                  className="btn-paper inline-flex items-center gap-1.5 rounded-2xl px-4 py-2.5 text-xs font-extrabold text-hydro cursor-pointer"
                >
                  <FileSpreadsheet className="w-4 h-4" />
                  <span>Tải bản Word (.docx) để sửa</span>
                </button>
              )}
            </div>
          </div>

          {result.previewPairs.length > 0 && (
            <div className="space-y-2">
              <p className="text-xs font-extrabold text-ink-muted">
                Xem trước {result.previewPairs.length} đoạn đầu (Gốc ↔ Bản dịch):
              </p>
              <div className="overflow-x-auto rounded-2xl border border-border-line bg-white">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-hydro-light/70 text-hydro">
                      <th className="border-b border-r border-border-line px-3 py-2 text-left font-bold w-1/2">
                        Nội dung gốc
                      </th>
                      <th className="border-b border-border-line px-3 py-2 text-left font-bold w-1/2">
                        Bản dịch
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {result.previewPairs.map((pair, idx) => (
                      <tr key={idx} className="border-t border-border-line/70 odd:bg-white even:bg-surface-soft/45">
                        <td className="border-r border-border-line/70 px-3 py-2 align-top text-ink-muted">
                          {pair.original}
                        </td>
                        <td className="px-3 py-2 align-top font-medium text-ink">
                          {pair.translated}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </section>
      )}
    </div>
  );
}
