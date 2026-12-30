import { useEffect, useState } from 'react';
import {
  Copy,
  FolderOpen,
  Power,
  Smartphone,
  Upload,
  Wifi,
} from 'lucide-react';
import type { WifiShareStatus } from '../../types/desktop';

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function WifiShareView({
  notify,
}: {
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}) {
  const desktop = window.thuyLoiDesktop;
  const isDesktop = Boolean(desktop?.isDesktop && desktop?.wifiStart);
  const [status, setStatus] = useState<WifiShareStatus>({ running: false, files: [] });
  const [busy, setBusy] = useState(false);

  // Tự động cập nhật danh sách file mới nhận từ điện thoại mỗi 2 giây khi đang bật
  useEffect(() => {
    if (!isDesktop || !desktop?.wifiStatus) return;
    desktop.wifiStatus().then(setStatus).catch(() => null);

    const timer = window.setInterval(() => {
      desktop.wifiStatus().then(setStatus).catch(() => null);
    }, 2000);
    return () => window.clearInterval(timer);
  }, [isDesktop, desktop]);

  const toggleServer = async () => {
    if (!desktop) return;
    setBusy(true);
    try {
      if (status.running) {
        const next = await desktop.wifiStop();
        setStatus(next);
        notify('Đã tắt chia sẻ file qua Wi-Fi.', 'info');
      } else {
        const next = await desktop.wifiStart();
        setStatus(next);
        notify('Đã bật! Lấy điện thoại quét mã QR để gửi/nhận file.', 'success');
      }
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Không bật được chia sẻ Wi-Fi.', 'warning');
    } finally {
      setBusy(false);
    }
  };

  const shareFromPc = async () => {
    if (!desktop?.pickFiles || !desktop?.wifiSharePcFiles) return;
    const picked = await desktop.pickFiles();
    if (!picked || picked.length === 0) return;
    const next = await desktop.wifiSharePcFiles(picked.map((f) => f.path));
    setStatus(next);
    notify(`Đã đưa ${picked.length} file lên danh sách để điện thoại tải về.`, 'success');
  };

  const copyUrl = async () => {
    if (!status.url) return;
    try {
      await navigator.clipboard.writeText(status.url);
      notify(`Đã sao chép địa chỉ: ${status.url}`, 'success');
    } catch {
      notify('Không sao chép được tự động.', 'warning');
    }
  };

  return (
    <div className="space-y-5">
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-5">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex items-start gap-3">
            <span className="rounded-2xl bg-hydro-light p-3 text-hydro shrink-0">
              <Wifi className="w-6 h-6" />
            </span>
            <div>
              <h2 className="text-lg sm:text-xl font-extrabold text-ink">
                Gửi &amp; nhận file Điện thoại ↔ Máy tính qua Wi-Fi
              </h2>
              <p className="text-xs sm:text-sm text-ink-muted mt-0.5">
                Không cần dây cáp, không cần Zalo, không giảm chất lượng ảnh! Chỉ cần điện thoại và máy tính <strong>bắt chung 1 mạng Wi-Fi</strong>.
              </p>
            </div>
          </div>

          <button
            onClick={toggleServer}
            disabled={busy || !isDesktop}
            className={`inline-flex items-center justify-center gap-2 rounded-2xl px-6 py-3 text-sm font-extrabold cursor-pointer shrink-0 transition-all disabled:opacity-45 ${
              status.running
                ? 'bg-brick text-white border border-[#8e2d20] shadow-[0_3px_0_#8e2d20]'
                : 'btn-hydro'
            }`}
          >
            <Power className="w-4 h-4" />
            <span>{status.running ? 'Tắt chia sẻ Wi-Fi' : 'Bật chia sẻ & Hiện mã QR'}</span>
          </button>
        </div>

        {!status.running ? (
          <div className="rounded-2xl border-2 border-dashed border-hydro/30 bg-hydro-light/25 p-8 text-center">
            <Smartphone className="w-10 h-10 text-hydro mx-auto mb-2" />
            <p className="font-bold text-ink text-sm">
              Bấm nút <strong>&ldquo;Bật chia sẻ &amp; Hiện mã QR&rdquo;</strong> ở góc phải để bắt đầu.
            </p>
            <p className="text-xs text-ink-muted mt-1">
              Mở camera điện thoại quét mã QR → bấm chọn ảnh/tệp là bay thẳng sang máy tính ngay!
            </p>
          </div>
        ) : (
          <div className="grid grid-cols-1 md:grid-cols-12 gap-5 items-center">
            <div className="md:col-span-5 flex flex-col items-center rounded-2xl border border-border-line bg-white p-5">
              {status.qrDataUrl && (
                <img
                  src={status.qrDataUrl}
                  alt="Mã QR kết nối Wi-Fi"
                  className="w-56 h-56 rounded-xl border border-border-line/60"
                />
              )}
              <div className="mt-3 flex items-center gap-2 rounded-xl bg-hydro-light px-3 py-1.5 font-mono text-xs font-bold text-hydro">
                <span>{status.url}</span>
                <button onClick={copyUrl} className="hover:text-hydro-dark cursor-pointer" title="Sao chép địa chỉ">
                  <Copy className="w-3.5 h-3.5" />
                </button>
              </div>
              <p className="mt-2 text-xs text-center text-ink-muted">
                Dùng <strong>Camera iPhone / Zalo / điện thoại Android</strong> quét mã trên để mở trang gửi nhận file.
              </p>
            </div>

            <div className="md:col-span-7 space-y-4">
              <div className="rounded-2xl border border-border-line bg-surface-soft p-4 flex flex-wrap items-center justify-between gap-3">
                <div className="min-w-0">
                  <div className="text-xs font-bold text-ink-muted">Thư mục tự lưu file từ điện thoại</div>
                  <div className="text-xs font-mono font-bold text-ink truncate mt-0.5">{status.saveDir}</div>
                </div>
                <button
                  onClick={() => status.saveDir && desktop?.showInFolder(status.saveDir)}
                  className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold cursor-pointer shrink-0"
                >
                  <FolderOpen className="w-4 h-4 text-hydro" />
                  <span>Mở thư mục</span>
                </button>
              </div>

              <button
                onClick={shareFromPc}
                className="btn-brass w-full inline-flex items-center justify-center gap-2 rounded-2xl px-5 py-3 text-sm font-extrabold cursor-pointer"
              >
                <Upload className="w-4 h-4" />
                <span>Gửi thêm file từ Máy tính → Điện thoại</span>
              </button>

              <div className="space-y-2">
                <h3 className="text-xs font-bold uppercase tracking-wide text-ink-muted">
                  Lịch sử gửi &amp; nhận ({status.files.length})
                </h3>
                {status.files.length === 0 ? (
                  <div className="rounded-xl border border-dashed border-border-line bg-surface-soft p-4 text-xs text-center text-ink-muted">
                    Chưa có tệp nào được gửi. Quét mã QR bằng điện thoại để gửi thử 1 ảnh!
                  </div>
                ) : (
                  <ul className="space-y-2 max-h-[220px] overflow-y-auto pr-1">
                    {status.files.map((f, idx) => (
                      <li
                        key={`${f.path}_${idx}`}
                        className="flex items-center justify-between gap-2 rounded-xl border border-border-line bg-white px-3.5 py-2.5 text-xs"
                      >
                        <div className="min-w-0">
                          <div className="flex items-center gap-2">
                            <span
                              className={`rounded-md px-2 py-0.5 text-[10px] font-bold shrink-0 ${
                                f.direction === 'from_phone'
                                  ? 'bg-moss-light text-moss'
                                  : 'bg-amber-light text-amber-dark'
                              }`}
                            >
                              {f.direction === 'from_phone' ? 'Từ ĐT → PC' : 'PC → ĐT'}
                            </span>
                            <span className="font-bold text-ink truncate">{f.name}</span>
                          </div>
                          <div className="text-[11px] text-ink-muted mt-0.5">
                            {formatBytes(f.size)} · {f.time}
                          </div>
                        </div>
                        <button
                          onClick={() => desktop?.showInFolder(f.path)}
                          className="text-xs font-bold text-hydro hover:underline shrink-0 cursor-pointer"
                        >
                          Mở
                        </button>
                      </li>
                    ))}
                  </ul>
                )}
              </div>
            </div>
          </div>
        )}
      </section>
    </div>
  );
}
