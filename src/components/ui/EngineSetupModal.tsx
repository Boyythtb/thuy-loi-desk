import { Cpu, Download, RefreshCw, X } from 'lucide-react';
import type { EngineSetupState } from '../../types/desktop';

function formatMB(bytes = 0): string {
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

export function EngineSetupModal({
  state,
  onRetry,
  onDismiss,
}: {
  state: EngineSetupState | null;
  onRetry: () => void;
  onDismiss: () => void;
}) {
  if (!state || state.status === 'idle' || state.status === 'ready') {
    return null;
  }

  const pct = Math.max(0, Math.min(100, Math.round(state.percent ?? 0)));

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
      <div className="absolute inset-0 bg-ink/45 backdrop-blur-[3px]" />
      <div className="draft-card relative z-10 w-full max-w-md rounded-3xl p-6 space-y-4">
        {state.status === 'error' && (
          <button
            onClick={onDismiss}
            className="absolute top-4 right-4 rounded-xl p-1.5 text-ink-muted hover:bg-paper-deep cursor-pointer"
            aria-label="Đóng"
          >
            <X className="w-5 h-5" />
          </button>
        )}

        <div className="flex items-start gap-3">
          <span className="rounded-2xl bg-hydro-light p-3 text-hydro shrink-0">
            {state.status === 'extracting' ? (
              <Cpu className="w-6 h-6 animate-pulse" />
            ) : (
              <Download className="w-6 h-6" />
            )}
          </span>
          <div>
            <h3 className="text-lg font-extrabold text-ink">
              {state.status === 'downloading' && 'Đang tải bộ công cụ lần đầu...'}
              {state.status === 'extracting' && 'Đang giải nén & hoàn tất...'}
              {state.status === 'error' && 'Chưa tải được bộ xử lý công cụ'}
            </h3>
            <p className="text-xs text-ink-muted mt-0.5">
              {state.status === 'downloading' &&
                `Tải 1 lần duy nhất (Engine v${state.engineVersion || '1'}) để dùng chuyển đổi PDF, Word, Excel và CAD offline. Các lần cập nhật app sau sẽ không tải lại phần này.`}
              {state.status === 'extracting' &&
                'Vui lòng đợi vài giây, hệ thống đang hoàn tất cài đặt vào thư mục dữ liệu.'}
              {state.status === 'error' && (state.message || 'Vui lòng kiểm tra kết nối mạng rồi thử lại.')}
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

        {state.status === 'extracting' && (
          <div className="h-3 w-full overflow-hidden rounded-full bg-paper-deep border border-border-line">
            <div className="h-full w-full bg-gradient-to-r from-brass via-hydro to-moss animate-pulse" />
          </div>
        )}

        {state.status === 'error' && (
          <div className="flex items-center justify-end gap-2.5 pt-2">
            <button
              onClick={onDismiss}
              className="btn-paper rounded-xl px-4 py-2.5 text-sm font-bold cursor-pointer"
            >
              Để sau
            </button>
            <button
              onClick={onRetry}
              className="btn-brass inline-flex items-center gap-2 rounded-xl px-5 py-2.5 text-sm font-extrabold cursor-pointer"
            >
              <RefreshCw className="w-4 h-4" />
              <span>Thử lại</span>
            </button>
          </div>
        )}
      </div>
    </div>
  );
}
