import { AnimatePresence, motion } from 'framer-motion';
import { AlertTriangle, X } from 'lucide-react';

interface ConfirmDialogProps {
  open: boolean;
  title: string;
  message: string;
  confirmText?: string;
  cancelText?: string;
  danger?: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}

export function ConfirmDialog({
  open,
  title,
  message,
  confirmText = 'Xác nhận',
  cancelText = 'Hủy',
  danger = true,
  onConfirm,
  onCancel,
}: ConfirmDialogProps) {
  return (
    <AnimatePresence>
      {open && (
        <div className="no-print fixed inset-0 z-50 flex items-center justify-center p-4">
          <motion.div
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            exit={{ opacity: 0 }}
            onClick={onCancel}
            className="absolute inset-0 bg-ink/35 backdrop-blur-[3px]"
          />
          <motion.div
            initial={{ opacity: 0, scale: 0.94, y: 12 }}
            animate={{ opacity: 1, scale: 1, y: 0 }}
            exit={{ opacity: 0, scale: 0.95, y: 8 }}
            transition={{ type: 'spring', stiffness: 400, damping: 28 }}
            role="dialog"
            aria-modal="true"
            aria-labelledby="confirm-title"
            className="draft-card relative z-10 w-full max-w-md rounded-3xl p-6"
          >
            <button
              onClick={onCancel}
              className="absolute top-4 right-4 rounded-xl p-1.5 text-ink-muted hover:bg-paper-deep hover:text-ink transition-colors"
              aria-label="Đóng"
            >
              <X className="w-5 h-5" />
            </button>

            <div className="flex items-start gap-3.5">
              <div
                className={`rounded-2xl p-2.5 shrink-0 ${
                  danger ? 'bg-brick-light text-brick' : 'bg-amber-light text-amber-brass'
                }`}
              >
                <AlertTriangle className="w-6 h-6" />
              </div>
              <div className="min-w-0 pr-6">
                <h3 id="confirm-title" className="text-lg font-bold text-ink">
                  {title}
                </h3>
                <p className="mt-1.5 text-sm leading-relaxed text-ink-muted">{message}</p>
              </div>
            </div>

            <div className="mt-6 flex items-center justify-end gap-2.5">
              <button
                onClick={onCancel}
                className="btn-paper rounded-xl px-4 py-2.5 text-sm font-semibold cursor-pointer"
              >
                {cancelText}
              </button>
              <button
                onClick={onConfirm}
                className={`rounded-xl px-4 py-2.5 text-sm font-semibold text-white cursor-pointer transition-transform active:translate-y-[1.5px] ${
                  danger
                    ? 'bg-brick border border-[#8e2d20] shadow-[0_3px_0_#8e2d20]'
                    : 'btn-hydro'
                }`}
              >
                {confirmText}
              </button>
            </div>
          </motion.div>
        </div>
      )}
    </AnimatePresence>
  );
}
