import { useState } from 'react';
import {
  createUserWithEmailAndPassword,
  sendPasswordResetEmail,
  signInWithEmailAndPassword,
  signOut,
  type User,
} from 'firebase/auth';
import { Cloud, CloudOff, Loader2, LogIn, LogOut, RefreshCw, UserPlus } from 'lucide-react';
import { auth } from '../../lib/firebase';

interface AuthSyncCardProps {
  user: User | null;
  syncStatus: 'idle' | 'syncing' | 'synced' | 'error';
  lastSyncAt: string | null;
  onManualSync: () => void;
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}

function mapFirebaseAuthError(code: string): string {
  switch (code) {
    case 'auth/invalid-email':
      return 'Email không đúng định dạng.';
    case 'auth/user-not-found':
    case 'auth/wrong-password':
    case 'auth/invalid-credential':
      return 'Sai email hoặc mật khẩu.';
    case 'auth/email-already-in-use':
      return 'Email này đã được đăng ký rồi. Hãy chuyển sang tab Đăng nhập.';
    case 'auth/weak-password':
      return 'Mật khẩu cần ít nhất 6 ký tự.';
    case 'auth/network-request-failed':
      return 'Không có kết nối mạng.';
    default:
      return `Lỗi tài khoản (${code}).`;
  }
}

export function AuthSyncCard({
  user,
  syncStatus,
  lastSyncAt,
  onManualSync,
  notify,
}: AuthSyncCardProps) {
  const [mode, setMode] = useState<'login' | 'register'>('login');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [busy, setBusy] = useState(false);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!email.trim() || !password.trim()) {
      notify('Vui lòng nhập đầy đủ Email và Mật khẩu.', 'warning');
      return;
    }
    setBusy(true);
    try {
      if (mode === 'login') {
        await signInWithEmailAndPassword(auth, email.trim(), password);
        notify('Đăng nhập thành công! Đang đồng bộ dữ liệu...', 'success');
      } else {
        await createUserWithEmailAndPassword(auth, email.trim(), password);
        notify('Tạo tài khoản thành công! Dữ liệu sẽ tự đồng bộ lên mây.', 'success');
      }
      setPassword('');
    } catch (err: unknown) {
      const code = (err as { code?: string })?.code ?? '';
      notify(mapFirebaseAuthError(code), 'warning');
    } finally {
      setBusy(false);
    }
  };

  const handleResetPassword = async () => {
    if (!email.trim()) {
      notify('Hãy nhập Email trước rồi bấm Quên mật khẩu.', 'warning');
      return;
    }
    try {
      await sendPasswordResetEmail(auth, email.trim());
      notify('Đã gửi email đặt lại mật khẩu. Hãy kiểm tra hộp thư.', 'success');
    } catch (err: unknown) {
      const code = (err as { code?: string })?.code ?? '';
      notify(mapFirebaseAuthError(code), 'warning');
    }
  };

  const handleLogout = async () => {
    await signOut(auth);
    notify('Đã đăng xuất. Dữ liệu vẫn được giữ an toàn trên máy này.', 'info');
  };

  if (user) {
    return (
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <span className="rounded-2xl bg-moss-light p-2.5 text-moss">
              <Cloud className="w-6 h-6" />
            </span>
            <div>
              <h2 className="text-base font-extrabold text-ink">Đồng bộ tài khoản đang bật</h2>
              <p className="text-xs text-ink-muted font-mono">{user.email}</p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <button
              onClick={onManualSync}
              disabled={syncStatus === 'syncing'}
              className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-bold cursor-pointer disabled:opacity-50"
            >
              <RefreshCw className={`w-3.5 h-3.5 ${syncStatus === 'syncing' ? 'animate-spin' : ''}`} />
              <span>{syncStatus === 'syncing' ? 'Đang đồng bộ...' : 'Đồng bộ ngay'}</span>
            </button>
            <button
              onClick={handleLogout}
              className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold text-brick cursor-pointer"
            >
              <LogOut className="w-3.5 h-3.5" />
              <span>Đăng xuất</span>
            </button>
          </div>
        </div>

        <div className="rounded-2xl bg-surface-soft border border-border-line px-4 py-3 text-xs text-ink-muted flex flex-wrap items-center justify-between gap-2">
          <span>
            Mọi thay đổi (Sổ việc, Lịch nhắc, Bảng tính, Chấm công, Danh bạ, Lịch sử chat AI) đều tự đồng bộ giữa các máy tính đăng nhập cùng tài khoản này.
          </span>
          <span className="font-mono font-bold text-moss shrink-0">
            {lastSyncAt ? `Cập nhật: ${new Date(lastSyncAt).toLocaleTimeString('vi-VN')}` : 'Sẵn sàng'}
          </span>
        </div>
      </section>
    );
  }

  return (
    <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
      <div className="flex items-start gap-3">
        <span className="rounded-2xl bg-hydro-light p-2.5 text-hydro shrink-0">
          <CloudOff className="w-6 h-6" />
        </span>
        <div>
          <h2 className="text-lg font-extrabold text-ink">Đăng nhập &amp; Đồng bộ tài khoản</h2>
          <p className="text-xs text-ink-muted mt-0.5">
            Tạo 1 tài khoản dùng chung cho các máy tính (ở nhà / cơ quan) để tự động đồng bộ Sổ việc, Lịch nhắc, Bảng tính, Chấm công, Danh bạ và Lịch sử chat AI.
          </p>
        </div>
      </div>

      <div className="flex gap-2">
        <button
          type="button"
          onClick={() => setMode('login')}
          className={`inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-bold cursor-pointer ${
            mode === 'login' ? 'bg-hydro text-white shadow-[0_2px_0_#0a4250]' : 'btn-paper text-ink-muted'
          }`}
        >
          <LogIn className="w-3.5 h-3.5" />
          <span>Đăng nhập</span>
        </button>
        <button
          type="button"
          onClick={() => setMode('register')}
          className={`inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-bold cursor-pointer ${
            mode === 'register' ? 'bg-amber-brass text-white shadow-[0_2px_0_#9f6114]' : 'btn-paper text-ink-muted'
          }`}
        >
          <UserPlus className="w-3.5 h-3.5" />
          <span>Tạo tài khoản mới</span>
        </button>
      </div>

      <form onSubmit={handleSubmit} className="grid grid-cols-1 sm:grid-cols-12 gap-3 items-end">
        <div className="sm:col-span-5">
          <label className="block text-xs font-semibold text-ink-muted mb-1">Email</label>
          <input
            type="email"
            value={email}
            onChange={(e) => setEmail(e.target.value)}
            placeholder="vidu@gmail.com"
            className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2.5 text-sm text-ink"
          />
        </div>
        <div className="sm:col-span-4">
          <label className="block text-xs font-semibold text-ink-muted mb-1">Mật khẩu (≥ 6 ký tự)</label>
          <input
            type="password"
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            placeholder="••••••"
            className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2.5 text-sm text-ink"
          />
        </div>
        <div className="sm:col-span-3">
          <button
            type="submit"
            disabled={busy}
            className="btn-hydro w-full inline-flex items-center justify-center gap-1.5 rounded-xl px-4 py-2.5 text-sm font-bold cursor-pointer disabled:opacity-50"
          >
            {busy ? <Loader2 className="w-4 h-4 animate-spin" /> : mode === 'login' ? <LogIn className="w-4 h-4" /> : <UserPlus className="w-4 h-4" />}
            <span>{mode === 'login' ? 'Đăng nhập' : 'Đăng ký'}</span>
          </button>
        </div>
      </form>

      {mode === 'login' && (
        <button
          type="button"
          onClick={handleResetPassword}
          className="text-xs font-bold text-hydro hover:underline cursor-pointer"
        >
          Quên mật khẩu?
        </button>
      )}
    </section>
  );
}
