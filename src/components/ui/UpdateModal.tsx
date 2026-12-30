import { Download, RefreshCw, X, CheckCircle2 } from 'lucide-react';
import type { UpdateState } from '../../types/desktop';

function formatMB(bytes = 0): string {
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

export function UpdateModal({
  state,
  onDownload,
  onInstall,
  onClose,
}: {
  state: UpdateState | null;
  onDownload: () => void;
  onInstall: () => void;
  onClose: () => void;
}) {
  if (!state) return null;
  if (state.status !== 'available' && state.status !== 'downloading' && state.status !== 'downloaded') {
    return null;
  }

  const pct = Math.max(0, Math.min(100, Math.round(state.percent ?? 0)));
  const isPatch = state.mode === 'patch';
  const sizeLabel = state.total ? ` (~${formatMB(state.total)})` : '';

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
      <div className="absolute inset-0 bg-ink/45 backdrop-blur-[3px]" />
      <div className="draft-card relative z-10 w-full max-w-md rounded-3xl p-6 space-y-4">
        {state.status === 'available' && (
          <button
            onClick={onClose}
            className="absolute top-4 right-4 rounded-xl p-1.5 text-ink-muted hover:bg-paper-deep cursor-pointer"
            aria-label="Để sau"
          >
            <X className="w-5 h-5" />
          </button>
        )}

        <div className="flex items-start gap-3">
          <span className="rounded-2xl bg-hydro-light p-3 text-hydro shrink-0">
            {state.status === 'downloaded' ? (
              <CheckCircle2 className="w-6 h-6 text-moss" />
            ) : (
              <Download className="w-6 h-6" />
            )}
          </span>
          <div>
            <h3 className="text-lg font-extrabold text-ink">
              {state.status === 'available' && `Có bản cập nhật mới v${state.latestVersion}!`}
              {state.status === 'downloading' && `Đang tải bản cập nhật v${state.latestVersion || ''}...`}
              {state.status === 'downloaded' && `Đã tải xong bản v${state.latestVersion || ''}!`}
            </h3>
            <p className="text-xs text-ink-muted mt-0.5">
              {state.status === 'available' && isPatch && (
                <>
                  Cập nhật nhanh phần thay đổi{sizeLabel} — không cài lại toàn bộ. Phiên bản hiện tại: v{state.currentVersion}. Dữ liệu cũ giữ nguyên 100%.
                </>
              )}
              {state.status === 'available' && !isPatch &&
                `Phiên bản hiện tại: v${state.currentVersion}. Toàn bộ dữ liệu cũ của bạn sẽ được giữ nguyên 100%.`}
              {state.status === 'downloading' &&
                (isPatch
                  ? 'Đang tải gói cập nhật nhanh... Sẽ hoàn tất chỉ trong vài giây.'
                  : 'Vui lòng đợi trong giây lát. Tải xong ứng dụng sẽ tự chạy trình cài đặt nâng cấp.')}
              {state.status === 'downloaded' &&
                (isPatch
                  ? 'Bấm "Cập nhật nhanh & Mở lại" — app chỉ thay đúng phần mới trong 2 giây.'
                  : 'Bấm "Cập nhật ngay" để chạy trình cài đặt nâng cấp và tự mở lại app.')}
            </p>
          </div>
        </div>

        {state.status === 'downloading' && (
          <div className="space-y-2 pt-1">
            <div className="h-4 w-full overflow-hidden rounded-full bg-paper-deep border border-border-line">
              <div
                className="h-full bg-gradient-to-r from-moss to-hydro transition-all duration-200"
                style={{ width: `${pct}%` }}
              />
            </div>
            <div className="flex items-center justify-between text-xs font-mono font-bold text-ink-muted">
              <span>
                {formatMB(state.transferred)} / {formatMB(state.total)}
              </span>
              <span className="text-hydro">
                {pct}% · {formatMB(state.bytesPerSecond)}/s
              </span>
            </div>
          </div>
        )}

        <div className="flex items-center justify-end gap-2.5 pt-2">
          {state.status === 'available' && (
            <>
              <button
                onClick={onClose}
                className="btn-paper rounded-xl px-4 py-2.5 text-sm font-bold cursor-pointer"
              >
                Để sau
              </button>
              <button
                onClick={onDownload}
                className="btn-brass inline-flex items-center gap-2 rounded-xl px-5 py-2.5 text-sm font-extrabold cursor-pointer"
              >
                <Download className="w-4 h-4" />
                <span>Tải &amp; Cập nhật ngay</span>
              </button>
            </>
          )}

          {state.status === 'downloaded' && (
            <button
              onClick={onInstall}
              className="btn-hydro w-full inline-flex items-center justify-center gap-2 rounded-xl px-5 py-3 text-sm font-extrabold cursor-pointer"
            >
              <RefreshCw className="w-4 h-4" />
              <span>
                {isPatch ? 'Cập nhật nhanh & Khởi động lại' : 'Cài đặt nâng cấp & Khởi động lại'}
              </span>
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
