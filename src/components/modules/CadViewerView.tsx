import { useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  Crop,
  Download,
  DraftingCompass,
  Eye,
  FolderOpen,
  Layers,
  Loader2,
  Maximize2,
  Move,
  RotateCcw,
  Upload,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import type { NativeConvertResult, NativeFileEntry } from '../../types/desktop';

type InteractionMode = 'pan' | 'crop';

interface CropRect {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export function CadViewerView({
  notify,
}: {
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}) {
  const desktop = window.thuyLoiDesktop;
  const isDesktop = Boolean(desktop?.isDesktop && desktop?.convert);

  const [file, setFile] = useState<NativeFileEntry | null>(null);
  const [format, setFormat] = useState<'pdf' | 'png' | 'svg'>('pdf');
  const [darkBg, setDarkBg] = useState(true);
  const [smartZoom, setSmartZoom] = useState(true);
  const [dpi, setDpi] = useState(250);
  const [busy, setBusy] = useState(false);

  const [previewUrl, setPreviewUrl] = useState('');
  const [layers, setLayers] = useState<string[]>([]);
  const [hiddenLayers, setHiddenLayers] = useState<Set<string>>(new Set());
  const [entityCount, setEntityCount] = useState<number | null>(null);
  const [result, setResult] = useState<NativeConvertResult | null>(null);

  // Zoom / Pan / Crop tương tác giống AutoCAD
  const [mode, setMode] = useState<InteractionMode>('pan');
  const [zoom, setZoom] = useState(1);
  const [offset, setOffset] = useState({ x: 0, y: 0 });
  const [isDragging, setIsDragging] = useState(false);
  const dragStart = useRef({ x: 0, y: 0, ox: 0, oy: 0 });

  const imgRef = useRef<HTMLImageElement>(null);
  const [cropRect, setCropRect] = useState<CropRect | null>(null);
  const [isCropping, setIsCropping] = useState(false);
  const cropStart = useRef({ x: 0, y: 0 });

  const resetView = () => {
    setZoom(1);
    setOffset({ x: 0, y: 0 });
  };

  const runCad = async (
    targetFile: NativeFileEntry,
    runMode: 'preview' | 'export',
    customHidden?: Set<string>,
    customCrop?: CropRect | null
  ) => {
    if (!desktop?.convert) return;
    setBusy(true);
    if (runMode === 'export') setResult(null);

    const hiddenList = Array.from(customHidden ?? hiddenLayers);
    const activeCrop = customCrop !== undefined ? customCrop : cropRect;
    const cropBox =
      activeCrop && Math.abs(activeCrop.x1 - activeCrop.x0) > 0.02 && Math.abs(activeCrop.y1 - activeCrop.y0) > 0.02
        ? [
            Math.min(activeCrop.x0, activeCrop.x1),
            Math.min(activeCrop.y0, activeCrop.y1),
            Math.max(activeCrop.x0, activeCrop.x1),
            Math.max(activeCrop.y0, activeCrop.y1),
          ]
        : undefined;

    try {
      const res = await desktop.convert({
        action: 'cad_convert',
        files: [targetFile.path],
        options: {
          format: runMode === 'preview' ? 'preview' : format,
          darkBg,
          dpi,
          smartZoom,
          hiddenLayers: hiddenList,
          cropBox,
        },
      });
      if (res.preview) setPreviewUrl(res.preview);
      if (res.layers) setLayers(res.layers);
      if (typeof res.entityCount === 'number') setEntityCount(res.entityCount);
      if (runMode === 'export') {
        setResult(res);
      }
      if (res.ok) {
        if (runMode === 'preview') {
          resetView();
          setCropRect(null);
        }
        notify(
          runMode === 'preview'
            ? `Đã mở bản vẽ (${res.entityCount ?? 0} đối tượng). Cuộn chuột để phóng to, kéo để di chuyển.`
            : `Đã xuất bản vẽ sang ${format.toUpperCase()}!`,
          'success'
        );
      } else {
        setResult(res);
        notify(res.error || 'Không đọc được bản vẽ CAD.', 'warning');
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Lỗi không xác định.';
      setResult({ ok: false, error: msg });
      notify(msg, 'warning');
    } finally {
      setBusy(false);
    }
  };

  const handlePick = async () => {
    if (!desktop?.pickFiles) {
      notify('Tính năng này chạy trên bản app Windows (.exe).', 'warning');
      return;
    }
    const picked = await desktop.pickFiles([
      { name: 'Bản vẽ CAD (DXF / DWG)', extensions: ['dxf', 'dwg'] },
    ]);
    if (picked?.[0]) {
      setFile(picked[0]);
      setPreviewUrl('');
      setLayers([]);
      setHiddenLayers(new Set());
      setEntityCount(null);
      setCropRect(null);
      setResult(null);
      await runCad(picked[0], 'preview', new Set(), null);
    }
  };

  const toggleLayer = (name: string) => {
    setHiddenLayers((prev) => {
      const next = new Set(prev);
      if (next.has(name)) next.delete(name);
      else next.add(name);
      return next;
    });
  };

  const handleWheel = (e: React.WheelEvent) => {
    e.preventDefault();
    const factor = e.deltaY < 0 ? 1.2 : 0.84;
    setZoom((z) => Math.max(0.25, Math.min(25, z * factor)));
  };

  const getRelativePos = (clientX: number, clientY: number) => {
    const el = imgRef.current;
    if (!el) return null;
    const rect = el.getBoundingClientRect();
    if (rect.width === 0 || rect.height === 0) return null;
    return {
      x: Math.max(0, Math.min(1, (clientX - rect.left) / rect.width)),
      y: Math.max(0, Math.min(1, (clientY - rect.top) / rect.height)),
    };
  };

  const onMouseDown = (e: React.MouseEvent) => {
    if (mode === 'crop') {
      const pos = getRelativePos(e.clientX, e.clientY);
      if (!pos) return;
      setIsCropping(true);
      cropStart.current = pos;
      setCropRect({ x0: pos.x, y0: pos.y, x1: pos.x, y1: pos.y });
    } else {
      setIsDragging(true);
      dragStart.current = { x: e.clientX, y: e.clientY, ox: offset.x, oy: offset.y };
    }
  };

  const onMouseMove = (e: React.MouseEvent) => {
    if (mode === 'crop' && isCropping) {
      const pos = getRelativePos(e.clientX, e.clientY);
      if (!pos) return;
      setCropRect({ x0: cropStart.current.x, y0: cropStart.current.y, x1: pos.x, y1: pos.y });
    } else if (mode === 'pan' && isDragging) {
      setOffset({
        x: dragStart.current.ox + (e.clientX - dragStart.current.x),
        y: dragStart.current.oy + (e.clientY - dragStart.current.y),
      });
    }
  };

  const onMouseUp = () => {
    setIsDragging(false);
    setIsCropping(false);
  };

  const hasValidCrop =
    Boolean(cropRect) &&
    Math.abs((cropRect?.x1 ?? 0) - (cropRect?.x0 ?? 0)) > 0.02 &&
    Math.abs((cropRect?.y1 ?? 0) - (cropRect?.y0 ?? 0)) > 0.02;

  return (
    <div className="space-y-4">
      {/* Thanh điều khiển chính */}
      <section className="draft-card rounded-3xl p-4 sm:p-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="flex items-start gap-3">
            <span className="rounded-2xl bg-amber-light p-2.5 text-amber-dark shrink-0">
              <DraftingCompass className="w-6 h-6" />
            </span>
            <div>
              <h2 className="text-lg font-extrabold text-ink">
                Xem &amp; Xuất bản vẽ CAD (.DWG / .DXF)
              </h2>
              <p className="text-xs text-ink-muted">
                Cuộn chuột để phóng to/thu nhỏ, kéo để di chuyển, <strong>bật/tắt Layer</strong> và <strong>kéo khung cắt đúng vùng bản vẽ</strong> để xuất PDF/PNG/SVG nét tuyệt đối.
              </p>
            </div>
          </div>

          <button
            onClick={handlePick}
            disabled={busy || !isDesktop}
            className="btn-hydro inline-flex items-center justify-center gap-2 rounded-2xl px-5 py-2.5 text-sm font-bold cursor-pointer shrink-0 disabled:opacity-45"
          >
            <Upload className="w-4 h-4" />
            <span>{file ? 'Mở bản vẽ khác' : 'Mở file .DWG / .DXF'}</span>
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 pt-2 border-t border-border-line/70">
          <select
            value={format}
            onChange={(e) => setFormat(e.target.value as typeof format)}
            className="rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-xs font-bold text-ink"
          >
            <option value="pdf">Xuất PDF (.pdf)</option>
            <option value="svg">Xuất SVG Vector (zoom vô cực)</option>
            <option value="png">Xuất Ảnh PNG (.png)</option>
          </select>

          <select
            value={dpi}
            onChange={(e) => setDpi(Number(e.target.value))}
            className="rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-xs font-bold text-ink"
          >
            <option value={150}>150 DPI</option>
            <option value={250}>250 DPI (Rất nét)</option>
            <option value={350}>350 DPI (In khổ lớn)</option>
          </select>

          <label className="inline-flex items-center gap-1.5 rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-xs font-bold text-ink cursor-pointer">
            <input
              type="checkbox"
              checked={smartZoom}
              onChange={(e) => setSmartZoom(e.target.checked)}
              className="accent-hydro w-3.5 h-3.5"
            />
            <span>Tự zoom sát bản vẽ</span>
          </label>

          <label className="inline-flex items-center gap-1.5 rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-xs font-bold text-ink cursor-pointer">
            <input
              type="checkbox"
              checked={darkBg}
              onChange={(e) => setDarkBg(e.target.checked)}
              className="accent-hydro w-3.5 h-3.5"
            />
            <span>Nền tối AutoCAD</span>
          </label>

          <button
            onClick={() => file && runCad(file, 'preview')}
            disabled={busy || !file}
            className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold cursor-pointer disabled:opacity-45"
          >
            <Eye className="w-3.5 h-3.5 text-hydro" />
            <span>Cập nhật xem trước</span>
          </button>

          <button
            onClick={() => file && runCad(file, 'export')}
            disabled={busy || !file}
            className="btn-brass inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-extrabold cursor-pointer disabled:opacity-45"
          >
            {busy ? <Loader2 className="w-3.5 h-3.5 animate-spin" /> : <Download className="w-3.5 h-3.5" />}
            <span>
              {hasValidCrop ? `Xuất vùng đã chọn (${format.toUpperCase()})` : `Xuất ${format.toUpperCase()}`}
            </span>
          </button>
        </div>

        {result && (
          <div
            className={`rounded-2xl border p-3.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2.5 ${
              result.ok
                ? 'bg-moss-light border-moss/30 text-moss'
                : 'bg-brick-light border-brick/30 text-brick'
            }`}
          >
            <div className="flex items-start gap-2 text-xs min-w-0">
              {result.ok ? <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5" /> : <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />}
              <div className="min-w-0">
                <div className="font-bold">{result.ok ? `Hoàn tất! Engine: ${result.engine}` : result.error}</div>
                {result.output && <div className="font-mono text-[11px] text-ink break-all mt-0.5">{result.output}</div>}
              </div>
            </div>
            {result.ok && result.output && (
              <button
                onClick={() => desktop?.showInFolder(result.output!)}
                className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold cursor-pointer shrink-0"
              >
                <FolderOpen className="w-3.5 h-3.5" />
                <span>Mở thư mục</span>
              </button>
            )}
          </div>
        )}
      </section>

      {/* Khung xem bản vẽ tương tác + Panel Layer */}
      {previewUrl && (
        <section className="grid grid-cols-1 lg:grid-cols-12 gap-4">
          <div className="lg:col-span-9 draft-card rounded-3xl p-3 flex flex-col gap-2">
            {/* Thanh công cụ Zoom / Pan / Crop */}
            <div className="flex flex-wrap items-center justify-between gap-2 px-1">
              <div className="flex items-center gap-1.5">
                <button
                  onClick={() => setMode('pan')}
                  className={`inline-flex items-center gap-1 rounded-xl px-3 py-1.5 text-xs font-bold cursor-pointer ${
                    mode === 'pan' ? 'bg-hydro text-white' : 'btn-paper text-ink-muted'
                  }`}
                >
                  <Move className="w-3.5 h-3.5" />
                  <span>Kéo di chuyển</span>
                </button>
                <button
                  onClick={() => {
                    setMode('crop');
                    resetView();
                  }}
                  className={`inline-flex items-center gap-1 rounded-xl px-3 py-1.5 text-xs font-bold cursor-pointer ${
                    mode === 'crop' ? 'bg-amber-brass text-white' : 'btn-paper text-ink-muted'
                  }`}
                >
                  <Crop className="w-3.5 h-3.5" />
                  <span>Kéo khung cắt vùng</span>
                </button>
                {hasValidCrop && (
                  <button
                    onClick={() => setCropRect(null)}
                    className="inline-flex items-center gap-1 rounded-xl px-2.5 py-1.5 text-xs font-bold text-brick hover:bg-brick-light cursor-pointer"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    <span>Bỏ chọn vùng</span>
                  </button>
                )}
              </div>

              <div className="flex items-center gap-1">
                <button
                  onClick={() => setZoom((z) => Math.max(0.25, z / 1.25))}
                  className="btn-paper rounded-lg p-1.5 cursor-pointer"
                  title="Thu nhỏ"
                >
                  <ZoomOut className="w-4 h-4" />
                </button>
                <span className="font-mono text-xs font-bold text-ink min-w-[52px] text-center">
                  {Math.round(zoom * 100)}%
                </span>
                <button
                  onClick={() => setZoom((z) => Math.min(25, z * 1.25))}
                  className="btn-paper rounded-lg p-1.5 cursor-pointer"
                  title="Phóng to"
                >
                  <ZoomIn className="w-4 h-4" />
                </button>
                <button
                  onClick={resetView}
                  className="btn-paper rounded-lg p-1.5 cursor-pointer"
                  title="Vừa khung màn hình"
                >
                  <Maximize2 className="w-4 h-4" />
                </button>
              </div>
            </div>

            {/* Viewport vẽ CAD */}
            <div
              onWheel={handleWheel}
              onMouseDown={onMouseDown}
              onMouseMove={onMouseMove}
              onMouseUp={onMouseUp}
              onMouseLeave={onMouseUp}
              onDoubleClick={resetView}
              className={`relative h-[520px] rounded-2xl border border-border-line overflow-hidden select-none flex items-center justify-center ${
                darkBg ? 'bg-[#111820]' : 'bg-white'
              } ${mode === 'crop' ? 'cursor-crosshair' : isDragging ? 'cursor-grabbing' : 'cursor-grab'}`}
            >
              <div
                style={{
                  transform: `translate(${offset.x}px, ${offset.y}px) scale(${zoom})`,
                  transformOrigin: 'center center',
                }}
                className="relative inline-block max-w-full max-h-full"
              >
                <img
                  ref={imgRef}
                  src={previewUrl}
                  alt="Xem trước bản vẽ CAD"
                  draggable={false}
                  className="max-h-[500px] w-auto object-contain block pointer-events-none"
                />
                {hasValidCrop && cropRect && (
                  <div
                    className="absolute border-2 border-amber-400 bg-amber-400/20 pointer-events-none"
                    style={{
                      left: `${Math.min(cropRect.x0, cropRect.x1) * 100}%`,
                      top: `${Math.min(cropRect.y0, cropRect.y1) * 100}%`,
                      width: `${Math.abs(cropRect.x1 - cropRect.x0) * 100}%`,
                      height: `${Math.abs(cropRect.y1 - cropRect.y0) * 100}%`,
                    }}
                  />
                )}
              </div>
            </div>
            {mode === 'crop' && (
              <p className="text-xs text-amber-dark font-semibold px-1">
                Kéo chuột vẽ khung chữ nhật quanh vùng bản vẽ cần phóng to → bấm <strong>&ldquo;Xuất vùng đã chọn&rdquo;</strong> để xuất PDF/PNG/SVG đúng phần đó cực nét!
              </p>
            )}
          </div>

          {/* Cột bật/tắt Layer */}
          <aside className="lg:col-span-3 draft-card rounded-3xl p-4 flex flex-col gap-3">
            <div className="flex items-center justify-between gap-2">
              <div className="flex items-center gap-2 text-sm font-bold text-ink">
                <Layers className="w-4 h-4 text-hydro" />
                <span>Layers ({layers.length})</span>
              </div>
              {hiddenLayers.size > 0 && (
                <button
                  onClick={() => setHiddenLayers(new Set())}
                  className="text-[11px] font-bold text-hydro hover:underline cursor-pointer"
                >
                  Hiện hết
                </button>
              )}
            </div>
            {entityCount !== null && (
              <div className="rounded-xl bg-hydro-light px-3 py-1.5 text-xs font-bold text-hydro">
                Tổng đối tượng: <span className="font-mono">{entityCount}</span>
              </div>
            )}
            <ul className="space-y-1.5 max-h-[390px] overflow-y-auto pr-1 text-xs font-mono">
              {layers.map((l) => {
                const visible = !hiddenLayers.has(l);
                return (
                  <li key={l}>
                    <label
                      className={`flex items-center gap-2 rounded-lg border px-2.5 py-1.5 cursor-pointer transition-colors ${
                        visible
                          ? 'bg-surface-soft border-border-line text-ink'
                          : 'bg-paper-deep/50 border-transparent text-ink-muted line-through'
                      }`}
                    >
                      <input
                        type="checkbox"
                        checked={visible}
                        onChange={() => toggleLayer(l)}
                        className="accent-hydro w-3.5 h-3.5 shrink-0"
                      />
                      <span className="truncate">{l}</span>
                    </label>
                  </li>
                );
              })}
            </ul>
            <button
              onClick={() => file && runCad(file, 'preview', hiddenLayers, null)}
              disabled={busy || !file}
              className="btn-paper w-full rounded-xl py-2 text-xs font-bold text-hydro cursor-pointer disabled:opacity-45"
            >
              Áp dụng lọc Layer
            </button>
          </aside>
        </section>
      )}
    </div>
  );
}
