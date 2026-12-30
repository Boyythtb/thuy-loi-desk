import { useRef, useState } from 'react';
import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import { createWorker } from 'tesseract.js';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  Copy,
  Download,
  FileText,
  Loader2,
  ScanText,
  Upload,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;

interface OcrToWordPanelProps {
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

export function OcrToWordPanel({ notify }: OcrToWordPanelProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [files, setFiles] = useState<File[]>([]);
  const [language, setLanguage] = useState<'vie+eng' | 'vie' | 'eng'>('vie+eng');
  const [forceOcr, setForceOcr] = useState(false);
  const [processing, setProcessing] = useState(false);
  const [statusText, setStatusText] = useState('');
  const [progressPct, setProgressPct] = useState(0);
  const [extractedText, setExtractedText] = useState('');
  const [outputName, setOutputName] = useState('VanBan-OCR');

  const handlePickFiles = (list: FileList | null) => {
    if (!list) return;
    const valid = Array.from(list).filter(
      (f) => f.type.startsWith('image/') || f.name.toLowerCase().endsWith('.pdf')
    );
    if (valid.length === 0) {
      notify('Vui lòng chọn file ảnh (JPG, PNG, WEBP) hoặc file PDF.', 'warning');
      return;
    }
    setFiles(valid);
    setOutputName(valid[0].name.replace(/\.[^.]+$/, '') || 'VanBan-OCR');
    notify(`Đã chọn ${valid.length} file. Bấm "Bắt đầu tách chữ" để chuyển sang Word.`, 'info');
  };

  const runExtraction = async () => {
    if (files.length === 0) {
      notify('Hãy chọn ít nhất 1 ảnh hoặc 1 file PDF.', 'warning');
      return;
    }
    setProcessing(true);
    setProgressPct(2);
    setStatusText('Đang chuẩn bị...');
    const sections: string[] = [];

    let worker: Awaited<ReturnType<typeof createWorker>> | null = null;
    const ensureWorker = async () => {
      if (worker) return worker;
      setStatusText('Đang nạp bộ nhận diện tiếng Việt (lần đầu cần mạng để tải dữ liệu)...');
      worker = await createWorker(language, 1, {
        logger: (m) => {
          if (m.status === 'recognizing text' && typeof m.progress === 'number') {
            setProgressPct(Math.round(15 + m.progress * 80));
          }
        },
      });
      return worker;
    };

    try {
      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const isPdf = file.name.toLowerCase().endsWith('.pdf');

        if (!isPdf) {
          setStatusText(`Đang đọc chữ từ ảnh ${i + 1}/${files.length}: ${file.name}`);
          const w = await ensureWorker();
          const res = await w.recognize(file);
          sections.push(`--- [${file.name}] ---\n${res.data.text.trim()}`);
        } else {
          setStatusText(`Đang mở PDF: ${file.name}`);
          const buf = await file.arrayBuffer();
          const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
          const total = Math.min(pdf.numPages, 20);

          for (let p = 1; p <= total; p++) {
            const page = await pdf.getPage(p);
            let pageText = '';

            // Ưu tiên trích chữ trực tiếp nếu PDF có text layer (nhanh & chính xác tuyệt đối)
            if (!forceOcr) {
              const tc = await page.getTextContent();
              pageText = tc.items
                .map((item) => ('str' in item ? item.str : ''))
                .join(' ')
                .replace(/\s+/g, ' ')
                .trim();
            }

            if (pageText.length >= 25 && !forceOcr) {
              setStatusText(`Trích chữ trực tiếp trang ${p}/${total} (${file.name})`);
              setProgressPct(Math.round((p / total) * 100));
              sections.push(`--- [Trang ${p}] ---\n${pageText}`);
            } else {
              // PDF scan hoặc ít chữ -> render thành ảnh rồi chạy OCR
              setStatusText(`Đang nhận diện chữ (OCR) trang ${p}/${total} (${file.name})`);
              const viewport = page.getViewport({ scale: 2.0 });
              const canvas = document.createElement('canvas');
              canvas.width = viewport.width;
              canvas.height = viewport.height;
              const ctx = canvas.getContext('2d')!;
              ctx.fillStyle = '#FFFFFF';
              ctx.fillRect(0, 0, canvas.width, canvas.height);
              await page.render({ canvasContext: ctx, viewport, canvas }).promise;

              const w = await ensureWorker();
              const res = await w.recognize(canvas);
              sections.push(`--- [Trang ${p}] ---\n${res.data.text.trim()}`);
            }
          }
          if (pdf.numPages > 20) {
            notify(`PDF có ${pdf.numPages} trang, tạm đọc 20 trang đầu để tránh treo máy.`, 'info');
          }
        }
      }

      const finalText = sections.join('\n\n').trim();
      setExtractedText(finalText);
      setProgressPct(100);
      setStatusText('Hoàn tất! Kiểm tra chữ bên dưới rồi bấm "Tải Word (.docx)".');
      notify('Đã chuyển chữ xong! Bạn có thể sửa nhanh rồi tải file Word.', 'success');
    } catch (err) {
      console.error(err);
      setStatusText('Có lỗi xảy ra khi đọc chữ.');
      notify('Không tách được chữ (nếu chạy OCR lần đầu, hãy kiểm tra kết nối mạng).', 'warning');
    } finally {
      if (worker) {
        await (worker as Awaited<ReturnType<typeof createWorker>>).terminate();
      }
      setProcessing(false);
    }
  };

  const exportDocx = async () => {
    if (!extractedText.trim()) {
      notify('Chưa có nội dung chữ để xuất file Word.', 'warning');
      return;
    }
    try {
      const lines = extractedText.split(/\r?\n/);
      const paragraphs: Paragraph[] = lines.map((line) => {
        if (line.startsWith('--- [') && line.endsWith('] ---')) {
          return new Paragraph({
            heading: HeadingLevel.HEADING_3,
            spacing: { before: 220, after: 100 },
            children: [
              new TextRun({
                text: line.replace(/^---\s*\[|\]\s*---$/g, ''),
                bold: true,
                font: 'Times New Roman',
                size: 24,
              }),
            ],
          });
        }
        return new Paragraph({
          spacing: { after: 90, line: 300 },
          children: [
            new TextRun({
              text: line,
              font: 'Times New Roman',
              size: 26, // 13pt chuẩn văn bản hành chính Việt Nam
            }),
          ],
        });
      });

      const doc = new Document({
        sections: [{ properties: {}, children: paragraphs }],
      });
      const blob = await Packer.toBlob(doc);
      const safeName = outputName.replace(/[^\p{L}\p{N}\-_ ]/gu, '').trim() || 'VanBan-OCR';
      downloadBlob(blob, `${safeName}.docx`);
      notify(`Đã xuất file Word "${safeName}.docx"!`, 'success');
    } catch (err) {
      console.error(err);
      notify('Không tạo được file Word (.docx).', 'warning');
    }
  };

  const copyText = async () => {
    if (!extractedText.trim()) return;
    try {
      await navigator.clipboard.writeText(extractedText);
      notify('Đã sao chép toàn bộ nội dung.', 'success');
    } catch {
      notify('Không sao chép được tự động.', 'warning');
    }
  };

  return (
    <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-5">
      <div className="flex items-start gap-3">
        <span className="rounded-xl bg-amber-light p-2.5 text-amber-dark shrink-0">
          <ScanText className="w-5 h-5" />
        </span>
        <div>
          <h3 className="text-base font-bold text-ink">Ảnh / PDF → Word (.docx) (Có đọc chữ tiếng Việt OCR)</h3>
          <p className="text-xs text-ink-muted leading-relaxed">
            Hỗ trợ cả <strong>PDF chữ</strong> (trích nhanh, chính xác 100%) lẫn <strong>ảnh chụp biên bản / PDF scan</strong> (nhận diện chữ tiếng Việt rồi xuất thẳng ra file Microsoft Word <code>.docx</code>).
          </p>
        </div>
      </div>

      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 items-end">
        <div>
          <label className="block text-xs font-semibold text-ink-muted mb-1">Ngôn ngữ nhận diện (OCR)</label>
          <select
            value={language}
            onChange={(e) => setLanguage(e.target.value as typeof language)}
            className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-sm font-bold text-ink"
          >
            <option value="vie+eng">Tiếng Việt + Tiếng Anh</option>
            <option value="vie">Chỉ Tiếng Việt</option>
            <option value="eng">Chỉ Tiếng Anh</option>
          </select>
        </div>

        <div>
          <label className="block text-xs font-semibold text-ink-muted mb-1">Tên file Word đầu ra</label>
          <input
            type="text"
            value={outputName}
            onChange={(e) => setOutputName(e.target.value)}
            className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm font-bold text-ink"
          />
        </div>

        <label className="flex items-center gap-2 rounded-xl border border-border-line bg-surface-soft px-3 py-2.5 text-xs font-semibold text-ink cursor-pointer">
          <input
            type="checkbox"
            checked={forceOcr}
            onChange={(e) => setForceOcr(e.target.checked)}
            className="accent-hydro w-4 h-4"
          />
          <span>Ép đọc chữ OCR (cho PDF scan mờ)</span>
        </label>
      </div>

      <div className="flex flex-wrap items-center gap-2.5">
        <input
          ref={inputRef}
          type="file"
          accept="image/*,.pdf,application/pdf"
          multiple
          className="hidden"
          onChange={(e) => {
            handlePickFiles(e.target.files);
            e.target.value = '';
          }}
        />
        <button
          onClick={() => inputRef.current?.click()}
          disabled={processing}
          className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-4 py-2.5 text-xs font-bold cursor-pointer disabled:opacity-50"
        >
          <Upload className="w-4 h-4 text-hydro" />
          <span>Chọn Ảnh hoặc PDF</span>
        </button>

        <button
          onClick={runExtraction}
          disabled={processing || files.length === 0}
          className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-5 py-2.5 text-xs font-bold cursor-pointer disabled:opacity-50"
        >
          {processing ? <Loader2 className="w-4 h-4 animate-spin" /> : <ScanText className="w-4 h-4" />}
          <span>{processing ? 'Đang tách chữ...' : `Bắt đầu tách chữ (${files.length})`}</span>
        </button>

        {extractedText && (
          <>
            <button
              onClick={exportDocx}
              className="btn-brass inline-flex items-center gap-1.5 rounded-xl px-5 py-2.5 text-xs font-bold cursor-pointer"
            >
              <Download className="w-4 h-4" />
              <span>Tải Word (.docx)</span>
            </button>
            <button
              onClick={copyText}
              className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2.5 text-xs font-bold cursor-pointer"
            >
              <Copy className="w-4 h-4 text-hydro" />
              <span>Sao chép</span>
            </button>
          </>
        )}
      </div>

      {files.length > 0 && (
        <div className="flex flex-wrap gap-2">
          {files.map((f, i) => (
            <span key={`${f.name}_${i}`} className="inline-flex items-center gap-1.5 rounded-lg bg-hydro-light px-2.5 py-1 text-xs font-semibold text-hydro">
              <FileText className="w-3.5 h-3.5" />
              {f.name}
            </span>
          ))}
        </div>
      )}

      {(processing || statusText) && (
        <div className="space-y-1.5">
          <div className="flex items-center justify-between text-xs font-semibold text-ink-muted">
            <span>{statusText}</span>
            <span className="font-mono">{progressPct}%</span>
          </div>
          <div className="h-2.5 w-full overflow-hidden rounded-full bg-paper-deep">
            <div
              className="h-full bg-gradient-to-r from-hydro to-amber-brass transition-all duration-300"
              style={{ width: `${progressPct}%` }}
            />
          </div>
        </div>
      )}

      <div>
        <label className="block text-xs font-semibold text-ink-muted mb-1">
          Kết quả chữ nhận diện (có thể sửa lỗi chính tả ngay tại đây trước khi tải file Word)
        </label>
        <textarea
          rows={11}
          value={extractedText}
          onChange={(e) => setExtractedText(e.target.value)}
          placeholder="Sau khi bấm 'Bắt đầu tách chữ', nội dung văn bản sẽ hiện ở đây..."
          className="w-full rounded-2xl border border-border-line bg-white p-4 text-sm leading-relaxed text-ink focus:border-hydro"
        />
        <p className="mt-1.5 text-xs text-ink-muted">
          Mẹo: File Word xuất ra dùng sẵn font <strong>Times New Roman cỡ 13pt</strong> chuẩn văn bản hành chính Việt Nam. Lần chạy OCR ảnh/scan đầu tiên máy cần có mạng một chút để tải gói ngôn ngữ tiếng Việt.
        </p>
      </div>
    </section>
  );
}
