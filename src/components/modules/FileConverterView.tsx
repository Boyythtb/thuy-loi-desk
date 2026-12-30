import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDown,
  ArrowRight,
  ArrowUp,
  CheckCircle2,
  FileImage,
  FileSpreadsheet,
  FileText,
  Files,
  FolderOpen,
  Loader2,
  RefreshCw,
  Trash2,
  Upload,
  AlertCircle,
} from 'lucide-react';
import type { NativeConvertResult, NativeProbeResult } from '../../types/desktop';

type SourceKind = 'image' | 'pdf' | 'excel' | 'word' | 'unknown';

interface TargetOption {
  id: string;
  label: string;
  ext: string;
  engineLabel: string;
  hint: string;
}

interface PickedItem {
  id: string;
  name: string;
  size: number;
  path?: string;
  kind: SourceKind;
}

function detectKindByName(name: string): SourceKind {
  const lower = name.toLowerCase();
  if (/\.(jpg|jpeg|png|webp|bmp)$/.test(lower)) return 'image';
  if (lower.endsWith('.pdf')) return 'pdf';
  if (/\.(xlsx|xls|csv)$/.test(lower)) return 'excel';
  if (/\.(docx|doc|txt|rtf)$/.test(lower)) return 'word';
  return 'unknown';
}

function getTargetOptions(kind: SourceKind, fileName: string, fileCount: number): TargetOption[] {
  const lower = fileName.toLowerCase();
  if (kind === 'pdf') {
    const opts: TargetOption[] = [
      {
        id: 'pdf_to_docx',
        label: 'Word (.docx) — Giữ bố cục & bảng',
        ext: 'DOCX',
        engineLabel: 'ArtifexSoftware/pdf2docx + Word fallback',
        hint: 'Chuyển PDF sang Word giữ nguyên bảng biểu, cột, ảnh, cỡ chữ chuẩn xác.',
      },
      {
        id: 'pdf_to_png',
        label: 'Ảnh PNG (.png) — 200 DPI sắc nét',
        ext: 'PNG',
        engineLabel: 'PyMuPDF (fitz)',
        hint: 'Xuất từng trang PDF thành ảnh PNG lưu vào thư mục riêng.',
      },
      {
        id: 'pdf_to_jpg',
        label: 'Ảnh JPG (.jpg) — 200 DPI nhẹ hơn',
        ext: 'JPG',
        engineLabel: 'PyMuPDF (fitz)',
        hint: 'Dễ gửi từng trang qua Zalo hoặc email.',
      },
      {
        id: 'pdf_to_txt',
        label: 'Văn bản thuần (.txt)',
        ext: 'TXT',
        engineLabel: 'PyMuPDF (fitz)',
        hint: 'Trích toàn bộ chữ UTF-8 từ PDF.',
      },
    ];
    if (fileCount >= 2) {
      opts.unshift({
        id: 'pdf_merge',
        label: `Ghép ${fileCount} file thành 1 PDF (.pdf)`,
        ext: 'PDF',
        engineLabel: 'py-pdf/pypdf',
        hint: 'Gộp các file PDF theo đúng thứ tự bên trái.',
      });
    } else {
      opts.push(
        {
          id: 'pdf_split',
          label: 'Tách trang PDF (.pdf)',
          ext: 'PDF',
          engineLabel: 'py-pdf/pypdf',
          hint: 'Trích riêng các trang cần gửi (ví dụ: 1-3, 5).',
        },
        {
          id: 'pdf_compress',
          label: 'Nén nhẹ dung lượng PDF (.pdf)',
          ext: 'PDF',
          engineLabel: 'PyMuPDF (offline)',
          hint: 'Giảm dung lượng ảnh nhúng trong PDF để gửi Zalo / nộp hồ sơ.',
        },
        {
          id: 'pdf_rotate',
          label: 'Xoay trang PDF (.pdf)',
          ext: 'PDF',
          engineLabel: 'py-pdf/pypdf',
          hint: 'Sửa các trang scan bị ngược (xoay toàn bộ hoặc theo khoảng trang).',
        },
        {
          id: 'pdf_watermark',
          label: 'Đóng dấu chữ mờ Watermark (.pdf)',
          ext: 'PDF',
          engineLabel: 'PyMuPDF (offline)',
          hint: 'Chèn chữ mờ chéo trang (VD: BẢN NHÁP, NỘI BỘ).',
        },
        {
          id: 'pdf_pagenumber',
          label: 'Đánh số trang PDF (Trang 1 / N)',
          ext: 'PDF',
          engineLabel: 'PyMuPDF (offline)',
          hint: 'Tự đánh số trang gọn đẹp ở giữa cạnh dưới mọi trang.',
        },
        {
          id: 'pdf_encrypt',
          label: 'Khóa mật khẩu PDF (AES-256)',
          ext: 'PDF',
          engineLabel: 'PyMuPDF AES-256',
          hint: 'Đặt mật khẩu bảo vệ hồ sơ quan trọng trước khi gửi đi.',
        },
        {
          id: 'pdf_unlock',
          label: 'Gỡ mật khẩu PDF (.pdf)',
          ext: 'PDF',
          engineLabel: 'PyMuPDF Decrypt',
          hint: 'Bỏ mật khẩu vĩnh viễn khi bạn đã biết mật khẩu hiện tại.',
        }
      );
    }
    return opts;
  }

  if (kind === 'word') {
    const opts: TargetOption[] = [
      {
        id: 'word_to_pdf',
        label: 'PDF (.pdf) — Giữ 100% bố cục',
        ext: 'PDF',
        engineLabel: 'Microsoft Word Native COM',
        hint: 'Xuất trực tiếp qua Microsoft Word, giữ nguyên font, bảng, chữ ký.',
      },
    ];
    if (lower.endsWith('.doc')) {
      opts.push({
        id: 'doc_to_docx',
        label: 'Word mới (.docx)',
        ext: 'DOCX',
        engineLabel: 'Microsoft Word Native COM',
        hint: 'Nâng cấp file .doc cũ sang chuẩn .docx.',
      });
    }
    opts.push({
      id: 'word_to_txt',
      label: 'Văn bản thuần (.txt)',
      ext: 'TXT',
      engineLabel: 'python-docx',
      hint: 'Trích sạch chữ UTF-8 không định dạng.',
    });
    return opts;
  }

  if (kind === 'excel') {
    return [
      {
        id: 'excel_to_pdf',
        label: 'PDF (.pdf) — Giữ khung in Excel',
        ext: 'PDF',
        engineLabel: 'Microsoft Excel Native COM',
        hint: 'Xuất trực tiếp bằng Microsoft Excel đúng vùng in và bảng biểu.',
      },
      {
        id: 'excel_to_csv',
        label: 'CSV (.csv — UTF-8 tiếng Việt)',
        ext: 'CSV',
        engineLabel: 'pandas + openpyxl',
        hint: 'Mở lại bằng Excel không bị lỗi dấu tiếng Việt.',
      },
      {
        id: 'excel_to_xlsx',
        label: 'Excel chuẩn (.xlsx)',
        ext: 'XLSX',
        engineLabel: 'pandas + openpyxl',
        hint: 'Đổi từ .xls/.csv sang .xlsx hiện đại.',
      },
      {
        id: 'excel_to_json',
        label: 'JSON (.json)',
        ext: 'JSON',
        engineLabel: 'pandas',
        hint: 'Xuất dữ liệu bảng có cấu trúc.',
      },
    ];
  }

  if (kind === 'image') {
    return [
      {
        id: 'img_scan_pdf',
        label: 'Quét phẳng CamScanner → PDF (.pdf)',
        ext: 'PDF',
        engineLabel: 'OpenCV DocScanner + img2pdf',
        hint: 'Tự bắt 4 góc giấy, kéo thẳng, khử bóng đèn, làm trắng nền & xuất PDF sạch như máy scan.',
      },
      {
        id: 'img_scan_jpg',
        label: 'Quét phẳng CamScanner → Ảnh JPG (.jpg)',
        ext: 'JPG',
        engineLabel: 'OpenCV DocScanner (offline)',
        hint: 'Làm phẳng & làm trắng ảnh chụp giấy tờ / biên bản rồi lưu thành JPG.',
      },
      {
        id: 'img_to_pdf',
        label: 'PDF (.pdf) — Không giảm độ nét',
        ext: 'PDF',
        engineLabel: 'img2pdf + Pillow',
        hint: 'Gộp 1 hoặc nhiều ảnh thành file PDF chuẩn A4 hoặc vừa ảnh.',
      },
      {
        id: 'img_to_jpg',
        label: 'Ảnh JPG (.jpg)',
        ext: 'JPG',
        engineLabel: 'Pillow (PIL)',
        hint: 'Nén gọn nhẹ, dễ gửi Zalo.',
      },
      {
        id: 'img_to_png',
        label: 'Ảnh PNG (.png)',
        ext: 'PNG',
        engineLabel: 'Pillow (PIL)',
        hint: 'Rõ nét, không nén mất chi tiết.',
      },
      {
        id: 'img_to_webp',
        label: 'Ảnh WEBP (.webp)',
        ext: 'WEBP',
        engineLabel: 'Pillow (PIL)',
        hint: 'Dung lượng nhỏ nhất.',
      },
    ];
  }

  return [];
}

function kindLabel(k: SourceKind): string {
  switch (k) {
    case 'pdf':
      return 'Tài liệu PDF';
    case 'word':
      return 'Tài liệu Word / TXT';
    case 'excel':
      return 'Bảng tính Excel / CSV';
    case 'image':
      return 'Hình ảnh';
    default:
      return 'Tệp';
  }
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function FileConverterView({
  notify,
}: {
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}) {
  const desktop = window.thuyLoiDesktop;
  const isDesktop = Boolean(desktop?.isDesktop && desktop?.convert);

  const webInputRef = useRef<HTMLInputElement>(null);
  const [items, setItems] = useState<PickedItem[]>([]);
  const [targetId, setTargetId] = useState('');
  const [outDir, setOutDir] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [probe, setProbe] = useState<NativeProbeResult | null>(null);
  const [lastResult, setLastResult] = useState<NativeConvertResult | null>(null);

  // Tùy chọn phụ
  const [pageSize, setPageSize] = useState<'a4_p' | 'a4_l' | 'fit'>('a4_p');
  const [dpi, setDpi] = useState(200);
  const [quality, setQuality] = useState(90);
  const [maxWidth, setMaxWidth] = useState(0);
  const [pageRange, setPageRange] = useState('1-3');
  const [compressLevel, setCompressLevel] = useState<'low' | 'medium' | 'high'>('medium');
  const [rotateAngle, setRotateAngle] = useState(90);
  const [pdfPassword, setPdfPassword] = useState('');
  const [watermarkText, setWatermarkText] = useState('BẢN NHÁP');
  const [scanMode, setScanMode] = useState<'color' | 'gray' | 'bw'>('color');
  const [autoCrop, setAutoCrop] = useState(true);

  useEffect(() => {
    if (!isDesktop || !desktop?.probeEngines) return;
    desktop.probeEngines().then(setProbe).catch(() => null);
  }, [isDesktop, desktop]);

  const primaryKind: SourceKind = items[0]?.kind ?? 'unknown';
  const targetOptions = useMemo(
    () => (items.length > 0 ? getTargetOptions(primaryKind, items[0].name, items.length) : []),
    [primaryKind, items]
  );

  const activeTarget = useMemo(() => {
    if (targetOptions.length === 0) return null;
    return targetOptions.find((o) => o.id === targetId) ?? targetOptions[0];
  }, [targetOptions, targetId]);

  const handlePickNative = async () => {
    if (!desktop?.pickFiles) {
      webInputRef.current?.click();
      return;
    }
    const picked = await desktop.pickFiles();
    if (!picked || picked.length === 0) return;

    const firstKind = detectKindByName(picked[0].name);
    if (firstKind === 'unknown') {
      notify('Chưa hỗ trợ loại tệp này.', 'warning');
      return;
    }

    const baseKind = items.length > 0 ? items[0].kind : firstKind;
    const replaceAll = items.length > 0 && firstKind !== baseKind;
    const chosenKind = replaceAll ? firstKind : baseKind;

    const valid = picked
      .filter((f) => detectKindByName(f.name) === chosenKind)
      .map((f) => ({
        id: `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        name: f.name,
        size: f.size,
        path: f.path,
        kind: chosenKind,
      }));

    if (valid.length === 0) {
      notify(`Hãy chọn cùng loại tệp (${kindLabel(chosenKind)}) hoặc bấm "Xóa hết".`, 'warning');
      return;
    }

    const next =
      replaceAll || chosenKind === 'excel' || chosenKind === 'word'
        ? chosenKind === 'excel' || chosenKind === 'word'
          ? [valid[0]]
          : valid
        : [...items, ...valid];

    setItems(next);
    setLastResult(null);
    const nextOpts = getTargetOptions(chosenKind, next[0].name, next.length);
    if (nextOpts.length > 0 && !nextOpts.some((o) => o.id === targetId)) {
      setTargetId(nextOpts[0].id);
    }
  };

  const handlePickFolder = async () => {
    if (!desktop?.pickFolder) return;
    const folder = await desktop.pickFolder();
    if (folder) {
      setOutDir(folder);
      notify(`Sẽ lưu kết quả tại: ${folder}`, 'info');
    }
  };

  const moveItem = (idx: number, dir: -1 | 1) => {
    setItems((prev) => {
      const next = [...prev];
      const t = idx + dir;
      if (t < 0 || t >= next.length) return prev;
      [next[idx], next[t]] = [next[t], next[idx]];
      return next;
    });
  };

  const handleConvert = async () => {
    if (items.length === 0 || !activeTarget) return;

    if (!isDesktop || !desktop?.convert) {
      notify('Chế độ chuyển đổi giữ nguyên bố cục (MS Word/Excel, pdf2docx, PyMuPDF) chỉ hoạt động trên bản app Windows (.exe).', 'warning');
      return;
    }

    const filePaths = items.map((i) => i.path).filter((p): p is string => Boolean(p));
    if (filePaths.length === 0) {
      notify('Không lấy được đường dẫn tệp. Hãy bấm "Chọn tệp" để chọn lại.', 'warning');
      return;
    }

    setBusy(true);
    setLastResult(null);
    try {
      const res = await desktop.convert({
        action: activeTarget.id,
        files: filePaths,
        outDir,
        options: {
          pageSize,
          dpi,
          quality,
          maxWidth,
          pageRange,
          compressLevel,
          angle: rotateAngle,
          password: pdfPassword,
          watermarkText,
          scanMode,
          autoCrop,
        },
      });
      setLastResult(res);
      if (res.ok) {
        notify(`Chuyển đổi thành công bằng ${res.engine}!`, 'success');
      } else {
        notify(res.error || 'Chuyển đổi thất bại.', 'warning');
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi không xác định.';
      setLastResult({ ok: false, error: msg });
      notify(msg, 'warning');
    } finally {
      setBusy(false);
    }
  };

  const kindIcon = (k: SourceKind) => {
    if (k === 'image') return <FileImage className="w-5 h-5 text-hydro" />;
    if (k === 'pdf') return <Files className="w-5 h-5 text-brick" />;
    if (k === 'excel') return <FileSpreadsheet className="w-5 h-5 text-moss" />;
    return <FileText className="w-5 h-5 text-amber-dark" />;
  };

  const engineBadges = [
    { key: 'pdf2docx', label: 'pdf2docx (PDF→Word)' },
    { key: 'win32com', label: 'MS Word/Excel COM' },
    { key: 'fitz', label: 'PyMuPDF' },
    { key: 'img2pdf', label: 'img2pdf' },
    { key: 'pypdf', label: 'pypdf' },
    { key: 'PIL', label: 'Pillow' },
    { key: 'pandas', label: 'pandas/openpyxl' },
  ];

  return (
    <div className="space-y-5">
      {/* Trạng thái các repo/engine chuyên nghiệp đang gắn trong app */}
      <section className="draft-card rounded-3xl p-4 sm:p-5 flex flex-col gap-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-lg font-extrabold text-ink">Chuyển đổi tệp bằng Engine chuyên nghiệp</h2>
            <p className="text-xs text-ink-muted">
              Chạy trực tiếp bằng thư viện mã nguồn mở uy tín trên GitHub &amp; Microsoft Office cài trên máy — giữ nguyên bố cục, bảng biểu, font tiếng Việt.
            </p>
          </div>
          {!isDesktop && (
            <span className="rounded-full bg-amber-light border border-amber-brass/30 px-3 py-1 text-xs font-bold text-amber-dark">
              Cần mở bằng file .exe
            </span>
          )}
        </div>

        {isDesktop && probe?.engines && (
          <div className="flex flex-wrap gap-1.5">
            {engineBadges.map((b) => {
              const ready = Boolean(probe.engines?.[b.key]);
              return (
                <span
                  key={b.key}
                  className={`inline-flex items-center gap-1 rounded-full px-2.5 py-0.5 text-[11px] font-bold border ${
                    ready
                      ? 'bg-moss-light text-moss border-moss/25'
                      : 'bg-brick-light text-brick border-brick/25'
                  }`}
                >
                  <span>{ready ? '●' : '○'}</span>
                  <span>{b.label}</span>
                </span>
              );
            })}
          </div>
        )}
      </section>

      {/* Bố cục 2 bên: Chọn tệp ---> Dropdown định dạng */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-5">
        <input ref={webInputRef} type="file" className="hidden" />

        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4 items-stretch">
          {/* Bên trái: Chọn tệp gốc */}
          <div className="lg:col-span-6 flex flex-col">
            <div className="flex items-center justify-between mb-2">
              <label className="text-xs font-bold uppercase tracking-wide text-ink-muted">
                1. Chọn tệp cần đổi
              </label>
              {items.length > 0 && (
                <button
                  onClick={() => {
                    setItems([]);
                    setTargetId('');
                    setLastResult(null);
                  }}
                  className="text-xs font-bold text-brick hover:underline cursor-pointer"
                >
                  Xóa hết
                </button>
              )}
            </div>

            {items.length === 0 ? (
              <button
                type="button"
                onClick={handlePickNative}
                className="flex-1 min-h-[195px] rounded-2xl border-2 border-dashed border-hydro/35 bg-hydro-light/30 hover:bg-hydro-light/55 p-6 flex flex-col items-center justify-center text-center transition-colors cursor-pointer"
              >
                <span className="rounded-2xl bg-white p-3.5 shadow-sm border border-hydro/15 mb-3">
                  <Upload className="w-7 h-7 text-hydro" />
                </span>
                <p className="text-base font-extrabold text-ink">Bấm để chọn tệp từ máy tính</p>
                <p className="mt-1.5 text-xs text-ink-muted">
                  Hỗ trợ: <strong>PDF</strong> · <strong>Word (.doc / .docx / .txt)</strong> · <strong>Excel (.xls / .xlsx / .csv)</strong> · <strong>Ảnh (JPG, PNG, WEBP)</strong>
                </p>
              </button>
            ) : (
              <div className="flex-1 rounded-2xl border border-border-line bg-surface-soft p-3.5 space-y-2.5">
                <div className="flex items-center justify-between gap-2 pb-2 border-b border-border-line/70">
                  <div className="flex items-center gap-2 text-xs font-bold text-ink">
                    {kindIcon(primaryKind)}
                    <span>
                      {kindLabel(primaryKind)} ({items.length})
                    </span>
                  </div>
                  {(primaryKind === 'image' || primaryKind === 'pdf') && (
                    <button
                      onClick={handlePickNative}
                      className="text-xs font-bold text-hydro hover:underline cursor-pointer"
                    >
                      + Thêm tệp
                    </button>
                  )}
                </div>

                <ul className="space-y-2 max-h-[240px] overflow-y-auto pr-1">
                  {items.map((it, idx) => (
                    <li
                      key={it.id}
                      className="flex items-center justify-between gap-2.5 rounded-xl bg-white border border-border-line/80 p-2.5"
                    >
                      <div className="flex items-center gap-2.5 min-w-0">
                        <span className="rounded-lg bg-surface-soft p-2 shrink-0">
                          {kindIcon(it.kind)}
                        </span>
                        <div className="min-w-0">
                          <p className="text-xs font-bold text-ink truncate">{it.name}</p>
                          <p className="text-[11px] text-ink-muted truncate">
                            {formatBytes(it.size)}
                            {it.path ? ` · ${it.path}` : ''}
                          </p>
                        </div>
                      </div>

                      <div className="flex items-center gap-1 shrink-0">
                        {items.length > 1 && (
                          <>
                            <button
                              onClick={() => moveItem(idx, -1)}
                              disabled={idx === 0}
                              className="p-1 text-ink-muted hover:text-hydro disabled:opacity-30 cursor-pointer"
                            >
                              <ArrowUp className="w-3.5 h-3.5" />
                            </button>
                            <button
                              onClick={() => moveItem(idx, 1)}
                              disabled={idx === items.length - 1}
                              className="p-1 text-ink-muted hover:text-hydro disabled:opacity-30 cursor-pointer"
                            >
                              <ArrowDown className="w-3.5 h-3.5" />
                            </button>
                          </>
                        )}
                        <button
                          onClick={() => {
                            const next = items.filter((x) => x.id !== it.id);
                            setItems(next);
                            if (next.length === 0) setTargetId('');
                          }}
                          className="p-1 text-ink-muted hover:text-brick cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </div>
                    </li>
                  ))}
                </ul>
              </div>
            )}
          </div>

          {/* Mũi tên */}
          <div className="lg:col-span-1 flex items-center justify-center">
            <span className="rounded-full bg-paper-deep p-2.5 text-hydro rotate-90 lg:rotate-0">
              <ArrowRight className="w-5 h-5 stroke-[2.5]" />
            </span>
          </div>

          {/* Bên phải: Dropdown định dạng đầu ra */}
          <div className="lg:col-span-5 flex flex-col justify-between gap-4">
            <div className="space-y-3">
              <label className="block text-xs font-bold uppercase tracking-wide text-ink-muted">
                2. Đổi sang định dạng
              </label>

              {items.length === 0 ? (
                <div className="rounded-2xl border border-dashed border-border-line bg-surface-soft p-5 text-sm text-ink-muted">
                  Chọn tệp ở bên trái xong, ô chọn định dạng tương thích sẽ tự hiện ở đây.
                </div>
              ) : (
                <>
                  <select
                    value={activeTarget?.id ?? ''}
                    onChange={(e) => {
                      setTargetId(e.target.value);
                      setLastResult(null);
                    }}
                    className="w-full rounded-2xl border-2 border-hydro/45 bg-white px-4 py-3 text-sm sm:text-base font-extrabold text-ink shadow-sm cursor-pointer focus:border-hydro"
                  >
                    {targetOptions.map((opt) => (
                      <option key={opt.id} value={opt.id}>
                        {opt.label}
                      </option>
                    ))}
                  </select>

                  {activeTarget && (
                    <div className="rounded-xl bg-hydro-light/55 border border-hydro/15 px-3.5 py-2.5 text-xs">
                      <div className="font-bold text-hydro">Engine: {activeTarget.engineLabel}</div>
                      <div className="text-ink-muted mt-0.5">{activeTarget.hint}</div>
                    </div>
                  )}

                  {/* Tùy chọn phụ */}
                  {(activeTarget?.id === 'img_scan_pdf' || activeTarget?.id === 'img_scan_jpg') && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3 space-y-2.5">
                      <div>
                        <label className="block text-xs font-semibold text-ink-muted mb-1">
                          Chế độ lọc ảnh scan
                        </label>
                        <select
                          value={scanMode}
                          onChange={(e) => setScanMode(e.target.value as typeof scanMode)}
                          className="w-full rounded-xl border border-border-line bg-white px-3 py-2 text-xs font-bold text-ink"
                        >
                          <option value="color">Màu (trắng nền, giữ chữ ký &amp; dấu đỏ)</option>
                          <option value="gray">Xám rõ nét (văn bản photo đẹp)</option>
                          <option value="bw">Đen trắng sắc (dung lượng siêu nhẹ)</option>
                        </select>
                      </div>
                      <label className="flex items-center gap-2 text-xs font-bold text-ink cursor-pointer">
                        <input
                          type="checkbox"
                          checked={autoCrop}
                          onChange={(e) => setAutoCrop(e.target.checked)}
                          className="accent-hydro w-4 h-4"
                        />
                        <span>Tự động phát hiện 4 góc &amp; kéo phẳng giấy</span>
                      </label>
                    </div>
                  )}

                  {activeTarget?.id === 'img_to_pdf' && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3">
                      <label className="block text-xs font-semibold text-ink-muted mb-1">Khổ giấy</label>
                      <select
                        value={pageSize}
                        onChange={(e) => setPageSize(e.target.value as typeof pageSize)}
                        className="w-full rounded-xl border border-border-line bg-white px-3 py-2 text-xs font-bold text-ink"
                      >
                        <option value="a4_p">A4 dọc</option>
                        <option value="a4_l">A4 ngang</option>
                        <option value="fit">Vừa khít kích thước ảnh gốc</option>
                      </select>
                    </div>
                  )}

                  {(activeTarget?.id === 'pdf_to_png' || activeTarget?.id === 'pdf_to_jpg') && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3">
                      <label className="block text-xs font-semibold text-ink-muted mb-1">Độ nét xuất ảnh</label>
                      <select
                        value={dpi}
                        onChange={(e) => setDpi(Number(e.target.value))}
                        className="w-full rounded-xl border border-border-line bg-white px-3 py-2 text-xs font-bold text-ink"
                      >
                        <option value={150}>150 DPI (Nhanh, gọn nhẹ)</option>
                        <option value={200}>200 DPI (Sắc nét chuẩn)</option>
                        <option value={300}>300 DPI (Rất nét để in ấn)</option>
                      </select>
                    </div>
                  )}

                  {(activeTarget?.id === 'img_to_jpg' ||
                    activeTarget?.id === 'img_to_png' ||
                    activeTarget?.id === 'img_to_webp') && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3 space-y-2.5">
                      {activeTarget.id !== 'img_to_png' && (
                        <div>
                          <label className="block text-xs font-semibold text-ink-muted mb-1">
                            Chất lượng: <strong className="font-mono">{quality}%</strong>
                          </label>
                          <input
                            type="range"
                            min={40}
                            max={98}
                            value={quality}
                            onChange={(e) => setQuality(Number(e.target.value))}
                            className="w-full accent-hydro"
                          />
                        </div>
                      )}
                      <div>
                        <label className="block text-xs font-semibold text-ink-muted mb-1">Chiều rộng tối đa</label>
                        <select
                          value={maxWidth}
                          onChange={(e) => setMaxWidth(Number(e.target.value))}
                          className="w-full rounded-xl border border-border-line bg-white px-3 py-2 text-xs font-bold text-ink"
                        >
                          <option value={0}>Giữ nguyên gốc</option>
                          <option value={1920}>1920px (Full HD)</option>
                          <option value={1280}>1280px (Gửi Zalo)</option>
                          <option value={800}>800px (Siêu nhẹ)</option>
                        </select>
                      </div>
                    </div>
                  )}

                  {activeTarget?.id === 'pdf_split' && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3">
                      <label className="block text-xs font-semibold text-ink-muted mb-1">
                        Trang muốn tách (VD: <code>1-3, 5</code>)
                      </label>
                      <input
                        type="text"
                        value={pageRange}
                        onChange={(e) => setPageRange(e.target.value)}
                        className="w-full rounded-xl border border-border-line bg-white px-3 py-2 font-mono text-sm font-bold text-ink"
                      />
                    </div>
                  )}

                  {activeTarget?.id === 'pdf_compress' && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3">
                      <label className="block text-xs font-semibold text-ink-muted mb-1">Mức nén PDF</label>
                      <select
                        value={compressLevel}
                        onChange={(e) => setCompressLevel(e.target.value as typeof compressLevel)}
                        className="w-full rounded-xl border border-border-line bg-white px-3 py-2 text-xs font-bold text-ink"
                      >
                        <option value="low">Nén nhẹ (giữ rất nét)</option>
                        <option value="medium">Nén vừa (cân bằng đẹp &amp; nhẹ)</option>
                        <option value="high">Nén mạnh (siêu nhẹ để gửi Zalo)</option>
                      </select>
                    </div>
                  )}

                  {activeTarget?.id === 'pdf_rotate' && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3 space-y-2.5">
                      <div>
                        <label className="block text-xs font-semibold text-ink-muted mb-1">Góc xoay</label>
                        <select
                          value={rotateAngle}
                          onChange={(e) => setRotateAngle(Number(e.target.value))}
                          className="w-full rounded-xl border border-border-line bg-white px-3 py-2 text-xs font-bold text-ink"
                        >
                          <option value={90}>Xoay phải 90°</option>
                          <option value={180}>Xoay ngược 180°</option>
                          <option value={270}>Xoay trái 90° (270°)</option>
                        </select>
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-ink-muted mb-1">
                          Trang cần xoay (để trống = tất cả, VD: <code>1, 3-5</code>)
                        </label>
                        <input
                          type="text"
                          value={pageRange}
                          onChange={(e) => setPageRange(e.target.value)}
                          placeholder="Để trống để xoay toàn bộ"
                          className="w-full rounded-xl border border-border-line bg-white px-3 py-2 font-mono text-xs text-ink"
                        />
                      </div>
                    </div>
                  )}

                  {(activeTarget?.id === 'pdf_encrypt' || activeTarget?.id === 'pdf_unlock') && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3">
                      <label className="block text-xs font-semibold text-ink-muted mb-1">
                        {activeTarget.id === 'pdf_encrypt'
                          ? 'Nhập mật khẩu mới cho file PDF'
                          : 'Nhập mật khẩu hiện tại để mở khóa'}
                      </label>
                      <input
                        type="password"
                        value={pdfPassword}
                        onChange={(e) => setPdfPassword(e.target.value)}
                        placeholder="Mật khẩu..."
                        className="w-full rounded-xl border border-border-line bg-white px-3 py-2 text-sm text-ink"
                      />
                    </div>
                  )}

                  {activeTarget?.id === 'pdf_watermark' && (
                    <div className="rounded-2xl border border-border-line bg-surface-soft p-3">
                      <label className="block text-xs font-semibold text-ink-muted mb-1">
                        Chữ đóng dấu mờ (Watermark)
                      </label>
                      <input
                        type="text"
                        value={watermarkText}
                        onChange={(e) => setWatermarkText(e.target.value)}
                        placeholder="VD: BẢN NHÁP, NỘI BỘ..."
                        className="w-full rounded-xl border border-border-line bg-white px-3 py-2 text-sm font-bold text-ink"
                      />
                    </div>
                  )}

                  {/* Nơi lưu kết quả */}
                  {isDesktop && (
                    <div className="flex items-center justify-between gap-2 rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-xs">
                      <span className="text-ink-muted truncate">
                        Lưu tại: <strong className="text-ink">{outDir || 'Cùng thư mục tệp gốc'}</strong>
                      </span>
                      <button
                        onClick={handlePickFolder}
                        className="font-bold text-hydro hover:underline shrink-0 cursor-pointer"
                      >
                        Đổi nơi lưu
                      </button>
                    </div>
                  )}
                </>
              )}
            </div>

            <button
              onClick={handleConvert}
              disabled={busy || items.length === 0 || !activeTarget}
              className="btn-brass w-full inline-flex items-center justify-center gap-2 rounded-2xl px-6 py-3.5 text-sm sm:text-base font-extrabold cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
            >
              {busy ? (
                <Loader2 className="w-5 h-5 animate-spin" />
              ) : (
                <RefreshCw className="w-5 h-5" />
              )}
              <span>
                {busy
                  ? 'Đang chuyển đổi...'
                  : activeTarget
                  ? `Chuyển đổi sang ${activeTarget.ext}`
                  : 'Chuyển đổi ngay'}
              </span>
            </button>
          </div>
        </div>

        {/* Kết quả chuyển đổi */}
        {lastResult && (
          <div
            className={`rounded-2xl border p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 ${
              lastResult.ok
                ? 'bg-moss-light border-moss/30 text-moss'
                : 'bg-brick-light border-brick/30 text-brick'
            }`}
          >
            <div className="flex items-start gap-2.5 min-w-0">
              {lastResult.ok ? (
                <CheckCircle2 className="w-5 h-5 shrink-0 mt-0.5" />
              ) : (
                <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
              )}
              <div className="min-w-0 text-xs sm:text-sm">
                {lastResult.ok ? (
                  <>
                    <div className="font-bold">
                      Hoàn tất! Đã xử lý bằng {lastResult.engine}
                    </div>
                    <div className="mt-0.5 font-mono text-xs text-ink break-all">
                      {lastResult.output}
                    </div>
                  </>
                ) : (
                  <>
                    <div className="font-bold">Lỗi: {lastResult.error}</div>
                    {lastResult.detail && (
                      <pre className="mt-1 text-[11px] whitespace-pre-wrap text-ink-muted max-h-32 overflow-y-auto">
                        {lastResult.detail}
                      </pre>
                    )}
                  </>
                )}
              </div>
            </div>

            {lastResult.ok && lastResult.output && (
              <button
                onClick={() => desktop?.showInFolder(lastResult.output!)}
                className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-bold cursor-pointer shrink-0"
              >
                <FolderOpen className="w-4 h-4" />
                <span>Mở thư mục kết quả</span>
              </button>
            )}
          </div>
        )}
      </section>
    </div>
  );
}
