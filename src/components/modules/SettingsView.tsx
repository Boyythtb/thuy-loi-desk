import { useEffect, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import { Download, Eye, EyeOff, KeyRound, Power, RefreshCw, RotateCcw, Type, Upload } from 'lucide-react';
import type { AiSettings, AppDatabase, FontScale } from '../../types/app';
import { downloadJSONBackup } from '../../lib/storage';
import { createInitialDatabase } from '../../data/sampleData';
import { ConfirmDialog } from '../ui/ConfirmDialog';
import { AuthSyncCard } from '../ui/AuthSyncCard';
import tboyyLogo from '../../assets/tboyy-logo.png';

interface SettingsViewProps {
  db: AppDatabase;
  onChangeDb: (next: AppDatabase) => void;
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
  authUser: User | null;
  syncStatus: 'idle' | 'syncing' | 'synced' | 'error';
  lastSyncAt: string | null;
  onManualSync: () => void;
}

const FONT_OPTIONS: { id: FontScale; label: string; sample: string }[] = [
  { id: 'normal', label: 'Vừa (Mặc định)', sample: 'Dễ nhìn trên máy tính' },
  { id: 'large', label: 'Chữ to', sample: 'Thoải mái cho mắt hơn' },
  { id: 'xlarge', label: 'Chữ rất to', sample: 'Rõ ràng tối đa' },
];

export function SettingsView({
  db,
  onChangeDb,
  notify,
  authUser,
  syncStatus,
  lastSyncAt,
  onManualSync,
}: SettingsViewProps) {
  const fileRef = useRef<HTMLInputElement>(null);
  const [confirmReset, setConfirmReset] = useState(false);
  const [autoStart, setAutoStart] = useState(false);
  const [showKeys, setShowKeys] = useState(false);
  const [appVersion, setAppVersion] = useState('1.0.0');
  const [checkingUpdate, setCheckingUpdate] = useState(false);
  const isDesktop = Boolean(window.thuyLoiDesktop?.isDesktop);

  useEffect(() => {
    window.thuyLoiDesktop?.getSystemSettings?.().then((s) => {
      setAutoStart(Boolean(s.autoStart));
    }).catch(() => null);
    window.thuyLoiDesktop?.getAppVersion?.().then((v) => {
      if (v) setAppVersion(v);
    }).catch(() => null);
  }, []);

  const handleCheckUpdate = async () => {
    if (!window.thuyLoiDesktop?.checkForUpdates) return;
    setCheckingUpdate(true);
    try {
      const res = await window.thuyLoiDesktop.checkForUpdates();
      if (!res.ok) {
        notify(res.error || 'Không kiểm tra được cập nhật.', 'warning');
      } else {
        notify('Đã gửi yêu cầu kiểm tra bản cập nhật mới từ GitHub.', 'info');
      }
    } finally {
      setCheckingUpdate(false);
    }
  };

  const toggleAutoStart = async () => {
    if (!window.thuyLoiDesktop?.setAutoStart) return;
    const next = await window.thuyLoiDesktop.setAutoStart(!autoStart);
    setAutoStart(next.autoStart);
    notify(
      next.autoStart
        ? 'Đã bật tự khởi động ngầm cùng Windows để nhắc việc luôn nổ đúng giờ.'
        : 'Đã tắt tự khởi động cùng Windows.',
      'success'
    );
  };

  const updateSettings = (patch: Partial<AppDatabase['settings']>) => {
    onChangeDb({
      ...db,
      settings: { ...db.settings, ...patch },
    });
  };

  const updateAi = (patch: Partial<AiSettings>) => {
    updateSettings({
      ai: { ...db.settings.ai, ...patch },
    });
  };

  const handleRestore = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as AppDatabase;
      if (!parsed || typeof parsed !== 'object' || !parsed.settings) {
        notify('File sao lưu không đúng định dạng.', 'warning');
        return;
      }
      onChangeDb(parsed);
      notify('Đã khôi phục toàn bộ dữ liệu từ file sao lưu.', 'success');
    } catch {
      notify('Không đọc được file sao lưu JSON.', 'warning');
    } finally {
      e.target.value = '';
    }
  };

  const handleReset = () => {
    onChangeDb(createInitialDatabase());
    setConfirmReset(false);
    notify('Đã đưa dữ liệu về bản mẫu ban đầu.', 'info');
  };

  return (
    <div className="max-w-3xl space-y-5">
      {/* Tài khoản & Đồng bộ đám mây */}
      <AuthSyncCard
        user={authUser}
        syncStatus={syncStatus}
        lastSyncAt={lastSyncAt}
        onManualSync={onManualSync}
        notify={notify}
      />

      {/* Cỡ chữ */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
        <div className="flex items-center gap-2.5">
          <span className="rounded-xl bg-hydro-light p-2 text-hydro">
            <Type className="w-5 h-5" />
          </span>
          <div>
            <h2 className="text-lg font-bold text-ink">Cỡ chữ hiển thị</h2>
            <p className="text-xs text-ink-muted">Chỉnh to nhỏ tùy theo độ thoải mái của bố mẹ khi đọc trên máy tính hoặc điện thoại.</p>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          {FONT_OPTIONS.map((opt) => {
            const active = db.settings.fontScale === opt.id;
            return (
              <button
                key={opt.id}
                onClick={() => {
                  updateSettings({ fontScale: opt.id });
                  notify(`Đã đổi sang chế độ "${opt.label}".`, 'success');
                }}
                className={`rounded-2xl border p-4 text-left transition-all cursor-pointer ${
                  active
                    ? 'bg-hydro text-white border-hydro-dark shadow-[0_3px_0_#0a4250]'
                    : 'bg-surface-soft text-ink border-border-line hover:border-hydro/40'
                }`}
              >
                <div className="font-bold text-sm">{opt.label}</div>
                <div className={`mt-1 text-xs ${active ? 'text-white/80' : 'text-ink-muted'}`}>
                  {opt.sample}
                </div>
              </button>
            );
          })}
        </div>
      </section>

      {/* Cấu hình AI (Gemini / Groq / DeepSeek) */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <span className="rounded-xl bg-hydro-light p-2 text-hydro">
              <KeyRound className="w-5 h-5" />
            </span>
            <div>
              <h2 className="text-lg font-bold text-ink">Cấu hình Trợ lý AI</h2>
              <p className="text-xs text-ink-muted">Đã điền sẵn 3 API key — tự động chuyển đổi dự phòng nếu một bên bận hoặc hết lượt.</p>
            </div>
          </div>
          <button
            onClick={() => setShowKeys((v) => !v)}
            className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3 py-1.5 text-xs font-bold text-ink cursor-pointer"
          >
            {showKeys ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
            <span>{showKeys ? 'Ẩn key' : 'Hiện key'}</span>
          </button>
        </div>

        <div className="space-y-3">
          <div>
            <label className="block text-xs font-semibold text-ink-muted mb-1">Chế độ ưu tiên gọi AI</label>
            <select
              value={db.settings.ai.preferredProvider}
              onChange={(e) => updateAi({ preferredProvider: e.target.value as AiSettings['preferredProvider'] })}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2.5 text-sm font-bold text-ink"
            >
              <option value="auto">Tự động (Ưu tiên FREE: Groq → Gemini → DeepSeek)</option>
              <option value="groq">Ưu tiên Groq (Free, siêu nhanh)</option>
              <option value="gemini">Ưu tiên Gemini (Free)</option>
              <option value="deepseek">Ưu tiên DeepSeek (Trả phí)</option>
            </select>
          </div>

          <div className="grid grid-cols-1 gap-3">
            <div>
              <label className="block text-xs font-semibold text-ink-muted mb-1">Gemini API Key</label>
              <input
                type={showKeys ? 'text' : 'password'}
                value={db.settings.ai.geminiKey}
                onChange={(e) => updateAi({ geminiKey: e.target.value })}
                className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-xs font-mono text-ink"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-ink-muted mb-1">Groq API Key</label>
              <input
                type={showKeys ? 'text' : 'password'}
                value={db.settings.ai.groqKey}
                onChange={(e) => updateAi({ groqKey: e.target.value })}
                className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-xs font-mono text-ink"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-ink-muted mb-1">DeepSeek API Key</label>
              <input
                type={showKeys ? 'text' : 'password'}
                value={db.settings.ai.deepseekKey}
                onChange={(e) => updateAi({ deepseekKey: e.target.value })}
                className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-xs font-mono text-ink"
              />
            </div>
          </div>
        </div>
      </section>

      {/* Chạy ngầm & Khởi động cùng Windows */}
      {isDesktop && (
        <section className="draft-card rounded-3xl p-5 sm:p-6 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex items-start gap-3">
            <span className="rounded-xl bg-amber-light p-2.5 text-amber-dark shrink-0">
              <Power className="w-5 h-5" />
            </span>
            <div>
              <h2 className="text-base font-bold text-ink">Chạy ngầm khay đồng hồ &amp; Khởi động cùng Windows</h2>
              <p className="text-xs text-ink-muted mt-0.5 leading-relaxed">
                Khi bấm nút <strong>X</strong>, ứng dụng sẽ thu nhỏ xuống khay hệ thống (góc phải dưới) để tiếp tục bắn thông báo nhắc việc. Chuột phải icon <strong>TBoyy</strong> để chọn <strong>Thoát hẳn</strong>.
              </p>
            </div>
          </div>

          <button
            onClick={toggleAutoStart}
            className={`rounded-2xl px-4 py-2.5 text-xs font-extrabold cursor-pointer shrink-0 transition-all ${
              autoStart ? 'btn-hydro' : 'btn-paper text-ink'
            }`}
          >
            {autoStart ? 'Đang bật tự khởi động' : 'Bật tự khởi động cùng Windows'}
          </button>
        </section>
      )}

      {/* Sao lưu & Khôi phục */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
        <div>
          <h2 className="text-lg font-bold text-ink">Sao lưu & Khôi phục dữ liệu</h2>
          <p className="mt-1 text-xs text-ink-muted leading-relaxed">
            Dữ liệu hiện được lưu trực tiếp trên trình duyệt máy này (không cần mạng vẫn dùng được). Thỉnh thoảng nên bấm <strong>Tải bản sao lưu</strong> để cất vào máy hoặc gửi lên Zalo giữ an toàn.
          </p>
        </div>

        <div className="flex flex-wrap gap-3">
          <button
            onClick={() => {
              downloadJSONBackup(db);
              notify('Đã tải file sao lưu JSON.', 'success');
            }}
            className="btn-hydro inline-flex items-center gap-2 rounded-xl px-4 py-2.5 text-sm font-bold cursor-pointer"
          >
            <Download className="w-4 h-4" />
            <span>Tải bản sao lưu (.json)</span>
          </button>

          <input ref={fileRef} type="file" accept=".json" className="hidden" onChange={handleRestore} />
          <button
            onClick={() => fileRef.current?.click()}
            className="btn-paper inline-flex items-center gap-2 rounded-xl px-4 py-2.5 text-sm font-bold cursor-pointer"
          >
            <Upload className="w-4 h-4 text-hydro" />
            <span>Khôi phục từ file</span>
          </button>

          <button
            onClick={() => setConfirmReset(true)}
            className="btn-paper inline-flex items-center gap-2 rounded-xl px-4 py-2.5 text-sm font-bold text-brick cursor-pointer"
          >
            <RotateCcw className="w-4 h-4" />
            <span>Khôi phục dữ liệu mẫu</span>
          </button>
        </div>
      </section>

      <section className="draft-card rounded-3xl p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div className="flex items-center gap-4">
          <img src={tboyyLogo} alt="TBoyy Logo" className="h-9 w-auto object-contain" />
          <div>
            <div className="text-sm font-extrabold text-ink">TBOYYSTUDIO - Nguyễn Đức Thuận</div>
            <div className="text-xs text-ink-muted">ThủyLợi Desk · Phiên bản hiện tại: <strong className="font-mono">v{appVersion}</strong></div>
          </div>
        </div>
        {isDesktop && (
          <button
            onClick={handleCheckUpdate}
            disabled={checkingUpdate}
            className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-bold text-hydro cursor-pointer shrink-0 disabled:opacity-50"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${checkingUpdate ? 'animate-spin' : ''}`} />
            <span>{checkingUpdate ? 'Đang kiểm tra...' : 'Kiểm tra cập nhật'}</span>
          </button>
        )}
      </section>

      <ConfirmDialog
        open={confirmReset}
        title="Đưa về dữ liệu mẫu ban đầu?"
        message="Các dữ liệu hiện tại trên máy sẽ bị thay thế bằng dữ liệu mẫu. Hãy tải bản sao lưu trước nếu cần giữ lại."
        confirmText="Đưa về mẫu"
        onConfirm={handleReset}
        onCancel={() => setConfirmReset(false)}
      />
    </div>
  );
}
