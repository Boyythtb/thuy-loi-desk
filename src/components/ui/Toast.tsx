import { AnimatePresence, motion } from 'framer-motion';
import { CheckCircle2, Info, AlertTriangle } from 'lucide-react';

export interface ToastMessage {
  id: string;
  text: string;
  tone: 'success' | 'info' | 'warning';
}

export function ToastContainer({ toasts }: { toasts: ToastMessage[] }) {
  return (
    <div
      className="no-print fixed bottom-20 md:bottom-6 right-4 left-4 md:left-auto z-50 flex flex-col gap-2 pointer-events-none"
      aria-live="polite"
    >
      <AnimatePresence>
        {toasts.map((t) => (
          <motion.div
            key={t.id}
            initial={{ opacity: 0, y: 18, scale: 0.96 }}
            animate={{ opacity: 1, y: 0, scale: 1 }}
            exit={{ opacity: 0, y: 10, scale: 0.96 }}
            transition={{ type: 'spring', stiffness: 420, damping: 30 }}
            className="liquid-glass pointer-events-auto flex items-center gap-2.5 rounded-2xl px-4 py-3 text-sm font-medium text-ink shadow-lg md:min-w-[260px]"
          >
            {t.tone === 'success' && <CheckCircle2 className="w-5 h-5 text-moss shrink-0" />}
            {t.tone === 'info' && <Info className="w-5 h-5 text-hydro shrink-0" />}
            {t.tone === 'warning' && <AlertTriangle className="w-5 h-5 text-amber-brass shrink-0" />}
            <span>{t.text}</span>
          </motion.div>
        ))}
      </AnimatePresence>
    </div>
  );
}
