import { useCallback, useEffect, useRef, useState } from 'react';
import { AnimatePresence, motion } from 'framer-motion';
import { Cloud, Download, Droplets, Menu, X } from 'lucide-react';
import { onAuthStateChanged, type User } from 'firebase/auth';
import type { AppDatabase, FontScale, ModuleId } from './types/app';
import { APP_MODULES } from './data/modules';
import { loadDatabase, saveDatabase } from './lib/storage';
import { auth } from './lib/firebase';
import {
  CHAT_STORAGE_KEY,
  mergeCloudIntoLocalDb,
  pullCloudData,
  pushCloudData,
  subscribeCloudData,
} from './lib/cloudSync';
import { createId } from './lib/utils';
import { ModuleIcon } from './components/ui/ModuleIcon';
import { ToastContainer, type ToastMessage } from './components/ui/Toast';
import { UpdateModal } from './components/ui/UpdateModal';
import { EngineSetupModal } from './components/ui/EngineSetupModal';
import type { EngineSetupState, UpdateState } from './types/desktop';
import { DashboardView } from './components/modules/DashboardView';
import { AiAssistantView } from './components/modules/AiAssistantView';
import { BienBanDesignerView } from './components/modules/BienBanDesignerView';
import { TasksView } from './components/modules/TasksView';
import { SpreadsheetView } from './components/modules/SpreadsheetView';
import { AttendanceView } from './components/modules/AttendanceView';
import { ConverterView } from './components/modules/ConverterView';
import { FileConverterView } from './components/modules/FileConverterView';
import { DocCompareView } from './components/modules/DocCompareView';
import { DocTranslatorView } from './components/modules/DocTranslatorView';
import { WifiShareView } from './components/modules/WifiShareView';
import { CadViewerView } from './components/modules/CadViewerView';
import { DiskCleanerView } from './components/modules/DiskCleanerView';
import { ContactsView } from './components/modules/ContactsView';
import { SettingsView } from './components/modules/SettingsView';
import tboyyLogo from './assets/tboyy-logo.png';

const SCALE_ORDER: FontScale[] = ['normal', 'large', 'xlarge'];

export function App() {
  const [db, setDb] = useState<AppDatabase>(() => loadDatabase());
  const [activeModule, setActiveModule] = useState<ModuleId>('dashboard');
  const [visitedModules, setVisitedModules] = useState<ModuleId[]>(['dashboard']);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  useEffect(() => {
    setVisitedModules((prev) => (prev.includes(activeModule) ? prev : [...prev, activeModule]));
  }, [activeModule]);
  const [focusNewTask, setFocusNewTask] = useState(false);
  const [toasts, setToasts] = useState<ToastMessage[]>([]);
  const [updateState, setUpdateState] = useState<UpdateState | null>(null);
  const [updateModalDismissed, setUpdateModalDismissed] = useState(false);
  const [engineSetupState, setEngineSetupState] = useState<EngineSetupState | null>(null);
  const [engineModalDismissed, setEngineModalDismissed] = useState(false);

  // Firebase Auth & Real-Time Cloud Sync
  const [authUser, setAuthUser] = useState<User | null>(null);
  const [syncStatus, setSyncStatus] = useState<'idle' | 'syncing' | 'synced' | 'error'>('idle');
  const [lastSyncAt, setLastSyncAt] = useState<string | null>(null);
  const applyingRemoteRef = useRef(false);
  const lastUploadedAtRef = useRef<string | null>(null);
  const syncTimerRef = useRef<number | null>(null);

  const notify = useCallback((text: string, tone: ToastMessage['tone'] = 'info') => {
    const id = createId('toast');
    setToasts((prev) => [...prev.slice(-2), { id, text, tone }]);
    window.setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3200);
  }, []);

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, async (u) => {
      setAuthUser(u);
      if (!u) {
        setSyncStatus('idle');
        return;
      }
      setSyncStatus('syncing');
      try {
        const remote = await pullCloudData(u.uid);
        if (remote?.dbJson) {
          applyingRemoteRef.current = true;
          const remoteDb = JSON.parse(remote.dbJson) as AppDatabase;
          setDb((prev) => mergeCloudIntoLocalDb(prev, remoteDb));
          if (remote.aiChatJson) {
            window.localStorage.setItem(CHAT_STORAGE_KEY, remote.aiChatJson);
          }
          lastUploadedAtRef.current = remote.updatedAt;
          setLastSyncAt(remote.updatedAt);
          window.setTimeout(() => {
            applyingRemoteRef.current = false;
          }, 500);
        } else {
          const aiChat = window.localStorage.getItem(CHAT_STORAGE_KEY) || '[]';
          const stamp = await pushCloudData(u.uid, u.email || '', db, aiChat);
          lastUploadedAtRef.current = stamp;
          setLastSyncAt(stamp);
        }
        setSyncStatus('synced');
      } catch {
        setSyncStatus('error');
      }
    });
    return () => unsub();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Lắng nghe cập nhật thời gian thực từ các máy khác đăng nhập cùng tài khoản
  useEffect(() => {
    if (!authUser) return;
    const unsub = subscribeCloudData(authUser.uid, (remote) => {
      if (remote.updatedAt && remote.updatedAt === lastUploadedAtRef.current) return;
      try {
        applyingRemoteRef.current = true;
        const remoteDb = JSON.parse(remote.dbJson) as AppDatabase;
        setDb((prev) => mergeCloudIntoLocalDb(prev, remoteDb));
        if (remote.aiChatJson) {
          window.localStorage.setItem(CHAT_STORAGE_KEY, remote.aiChatJson);
        }
        lastUploadedAtRef.current = remote.updatedAt;
        setLastSyncAt(remote.updatedAt);
        setSyncStatus('synced');
        window.setTimeout(() => {
          applyingRemoteRef.current = false;
        }, 500);
      } catch {
        applyingRemoteRef.current = false;
      }
    });
    return () => unsub();
  }, [authUser]);

  // Tự động đẩy dữ liệu lên mây (debounce 1.5s) mỗi khi người dùng thay đổi
  useEffect(() => {
    if (!authUser || applyingRemoteRef.current) return;
    if (syncTimerRef.current) window.clearTimeout(syncTimerRef.current);
    syncTimerRef.current = window.setTimeout(async () => {
      try {
        setSyncStatus('syncing');
        const aiChat = window.localStorage.getItem(CHAT_STORAGE_KEY) || '[]';
        const stamp = await pushCloudData(authUser.uid, authUser.email || '', db, aiChat);
        lastUploadedAtRef.current = stamp;
        setLastSyncAt(stamp);
        setSyncStatus('synced');
      } catch {
        setSyncStatus('error');
      }
    }, 1500);
    return () => {
      if (syncTimerRef.current) window.clearTimeout(syncTimerRef.current);
    };
  }, [db, authUser]);

  const handleManualSync = useCallback(async () => {
    if (!authUser) return;
    setSyncStatus('syncing');
    try {
      const aiChat = window.localStorage.getItem(CHAT_STORAGE_KEY) || '[]';
      const stamp = await pushCloudData(authUser.uid, authUser.email || '', db, aiChat);
      lastUploadedAtRef.current = stamp;
      setLastSyncAt(stamp);
      setSyncStatus('synced');
      notify('Đã đồng bộ toàn bộ dữ liệu lên đám mây!', 'success');
    } catch {
      setSyncStatus('error');
      notify('Đồng bộ thất bại. Kiểm tra mạng và thử lại.', 'warning');
    }
  }, [authUser, db, notify]);

  // Lắng nghe sự kiện tự động cập nhật từ GitHub Releases
  useEffect(() => {
    const off = window.thuyLoiDesktop?.onUpdateState?.((state) => {
      setUpdateState(state);
      if (state.status === 'available' || state.status === 'downloading' || state.status === 'downloaded') {
        setUpdateModalDismissed(false);
      }
    });
    const offEngine = window.thuyLoiDesktop?.onEngineSetupState?.((state) => {
      setEngineSetupState(state);
      if (state.status === 'downloading' || state.status === 'extracting' || state.status === 'error') {
        setEngineModalDismissed(false);
      } else if (state.status === 'ready') {
        notify('Đã sẵn sàng bộ xử lý PDF, Word, Excel & CAD offline!', 'success');
      }
    });
    return () => {
      off?.();
      offEngine?.();
    };
  }, [notify]);

  // Lưu tự động mỗi khi db thay đổi
  useEffect(() => {
    saveDatabase(db);
  }, [db]);

  // Áp dụng cỡ chữ lên thẻ html
  useEffect(() => {
    document.documentElement.setAttribute('data-font-scale', db.settings.fontScale);
  }, [db.settings.fontScale]);

  const playChime = useCallback(() => {
    try {
      const AudioCtx = window.AudioContext || (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext;
      if (!AudioCtx) return;
      const ctx = new AudioCtx();
      [587.33, 880].forEach((freq, idx) => {
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'sine';
        osc.frequency.value = freq;
        gain.gain.setValueAtTime(0.001, ctx.currentTime + idx * 0.16);
        gain.gain.exponentialRampToValueAtTime(0.14, ctx.currentTime + idx * 0.16 + 0.03);
        gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + idx * 0.16 + 0.45);
        osc.connect(gain);
        gain.connect(ctx.destination);
        osc.start(ctx.currentTime + idx * 0.16);
        osc.stop(ctx.currentTime + idx * 0.16 + 0.48);
      });
    } catch {
      // Bỏ qua nếu trình duyệt chặn audio
    }
  }, []);

  // Lắng nghe click từ thông báo Windows -> mở đúng mục (mặc định Sổ việc)
  useEffect(() => {
    const off = window.thuyLoiDesktop?.onNavigateModule?.((moduleId) => {
      if (moduleId) {
        setActiveModule(moduleId as ModuleId);
        setMobileMenuOpen(false);
      }
    });
    return () => {
      off?.();
    };
  }, []);

  const sendSystemAlert = useCallback(
    async (title: string, body: string, targetModule: ModuleId = 'tasks') => {
      playChime();
      notify(`${title}: ${body}`, 'warning');
      if (window.thuyLoiDesktop?.showNotification) {
        await window.thuyLoiDesktop.showNotification(title, body, targetModule);
      } else if ('Notification' in window) {
        if (Notification.permission === 'granted') {
          const n = new Notification(title, { body });
          n.onclick = () => {
            window.focus();
            setActiveModule(targetModule);
          };
        } else if (Notification.permission !== 'denied') {
          const p = await Notification.requestPermission();
          if (p === 'granted') new Notification(title, { body });
        }
      }
    },
    [notify, playChime]
  );

  // Tự động kiểm tra lịch nhắc mỗi 15 giây để gửi thông báo đúng ngày giờ
  useEffect(() => {
    const checkReminders = () => {
      const now = Date.now();
      const dueList = db.tasks.filter((t) => {
        if (t.done || !t.remind || t.notified || !t.dueDate || !t.dueTime) return false;
        const targetMs = new Date(`${t.dueDate}T${t.dueTime}:00`).getTime();
        if (!Number.isFinite(targetMs)) return false;
        return now >= targetMs && now - targetMs <= 12 * 3600 * 1000;
      });
      if (dueList.length === 0) return;

      dueList.forEach((t) => {
        sendSystemAlert('Nhắc việc — ThủyLợi Desk', `${t.title}${t.note ? ` (${t.note})` : ''}`);
      });

      const ids = new Set(dueList.map((t) => t.id));
      setDb((prev) => ({
        ...prev,
        tasks: prev.tasks.map((t) => (ids.has(t.id) ? { ...t, notified: true } : t)),
      }));
    };

    checkReminders();
    const timer = window.setInterval(checkReminders, 15000);
    return () => window.clearInterval(timer);
  }, [db.tasks, sendSystemAlert]);

  const cycleFontScale = () => {
    const idx = SCALE_ORDER.indexOf(db.settings.fontScale);
    const next = SCALE_ORDER[(idx + 1) % SCALE_ORDER.length];
    setDb((prev) => ({ ...prev, settings: { ...prev.settings, fontScale: next } }));
    const label = next === 'normal' ? 'Vừa' : next === 'large' ? 'To' : 'Rất to';
    notify(`Cỡ chữ: ${label}`, 'info');
  };

  const handleNavigate = (id: ModuleId) => {
    setActiveModule(id);
    setMobileMenuOpen(false);
    setFocusNewTask(false);
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleQuickAddTask = () => {
    setActiveModule('tasks');
    setFocusNewTask(true);
    setMobileMenuOpen(false);
  };

  const activeConfig = APP_MODULES.find((m) => m.id === activeModule) ?? APP_MODULES[0];
  const groups = ['Chính', 'Văn phòng & Tin học', 'Tiện ích'] as const;

  return (
    <div className="min-h-screen flex flex-col md:flex-row">
      {/* Sidebar Desktop */}
      <aside className="no-print hidden md:flex md:w-72 md:flex-col md:fixed md:inset-y-0 md:left-0 z-30 border-r border-border-line bg-surface/92 backdrop-blur-md">
        <div className="p-5 border-b border-border-line/80 flex items-center gap-3">
          <div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-gradient-to-br from-hydro to-hydro-dark text-white shadow-[0_3px_0_#0a4250]">
            <Droplets className="w-6 h-6" />
          </div>
          <div className="min-w-0">
            <div className="text-base font-extrabold tracking-tight text-ink leading-tight">
              ThủyLợi Desk
            </div>
            <div className="text-[11px] font-semibold text-amber-dark truncate">
              Xây dựng &amp; Thủy lợi
            </div>
          </div>
        </div>

        <nav className="flex-1 overflow-y-auto px-3.5 py-4 space-y-5">
          {groups.map((grp) => (
            <div key={grp}>
              <div className="px-2.5 mb-2 text-[11px] font-bold uppercase tracking-wider text-ink-muted/80">
                {grp}
              </div>
              <div className="space-y-1">
                {APP_MODULES.filter((m) => m.group === grp).map((mod) => {
                  const active = mod.id === activeModule;
                  return (
                    <button
                      key={mod.id}
                      onClick={() => handleNavigate(mod.id)}
                      className={`w-full flex items-center gap-3 rounded-2xl px-3.5 py-2.5 text-sm font-bold transition-all cursor-pointer ${
                        active
                          ? 'bg-hydro text-white shadow-[0_3px_0_#0a4250]'
                          : 'text-ink-muted hover:bg-paper-deep/70 hover:text-ink'
                      }`}
                    >
                      <ModuleIcon name={mod.iconName} className="w-4.5 h-4.5 shrink-0" />
                      <span className="truncate">{mod.label}</span>
                    </button>
                  );
                })}
              </div>
            </div>
          ))}
        </nav>

        <div className="p-4 border-t border-border-line/80 space-y-2.5">
          <div className="rounded-2xl bg-paper-deep/65 p-3 flex flex-col items-center text-center gap-1.5">
            <img
              src={tboyyLogo}
              alt="TBoyy Logo"
              className="h-7 w-auto object-contain"
            />
            <div className="text-[11px] font-bold tracking-wide text-ink leading-tight">
              TBOYYSTUDIO - Nguyễn Đức Thuận
            </div>
          </div>
          <div className="text-[11px] text-center text-ink-muted">
            Lưu tự động trên máy · Dùng offline
          </div>
        </div>
      </aside>

      {/* Mobile Drawer Menu */}
      <AnimatePresence>
        {mobileMenuOpen && (
          <div className="no-print fixed inset-0 z-40 md:hidden">
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setMobileMenuOpen(false)}
              className="absolute inset-0 bg-ink/40 backdrop-blur-[2px]"
            />
            <motion.aside
              initial={{ x: '-100%' }}
              animate={{ x: 0 }}
              exit={{ x: '-100%' }}
              transition={{ type: 'spring', stiffness: 360, damping: 32 }}
              className="relative z-10 h-full w-72 max-w-[85vw] bg-surface border-r border-border-line p-4 flex flex-col"
            >
              <div className="flex items-center justify-between pb-4 border-b border-border-line">
                <div className="flex items-center gap-2.5">
                  <div className="flex h-10 w-10 items-center justify-center rounded-2xl bg-hydro text-white">
                    <Droplets className="w-5 h-5" />
                  </div>
                  <span className="font-extrabold text-ink">ThủyLợi Desk</span>
                </div>
                <button
                  onClick={() => setMobileMenuOpen(false)}
                  className="rounded-xl p-2 text-ink-muted hover:bg-paper-deep"
                  aria-label="Đóng menu"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>
              <nav className="mt-4 flex-1 overflow-y-auto space-y-1.5">
                {APP_MODULES.map((mod) => {
                  const active = mod.id === activeModule;
                  return (
                    <button
                      key={mod.id}
                      onClick={() => handleNavigate(mod.id)}
                      className={`w-full flex items-center gap-3 rounded-2xl px-3.5 py-3 text-sm font-bold cursor-pointer ${
                        active ? 'bg-hydro text-white' : 'text-ink-muted hover:bg-paper-deep'
                      }`}
                    >
                      <ModuleIcon name={mod.iconName} className="w-5 h-5" />
                      <span>{mod.label}</span>
                    </button>
                  );
                })}
              </nav>
              <div className="pt-3 mt-3 border-t border-border-line flex flex-col items-center gap-1">
                <img src={tboyyLogo} alt="TBoyy Logo" className="h-6 w-auto object-contain" />
                <div className="text-[11px] font-bold text-ink">TBOYYSTUDIO - Nguyễn Đức Thuận</div>
              </div>
            </motion.aside>
          </div>
        )}
      </AnimatePresence>

      {/* Main Content */}
      <div className="flex-1 md:pl-72 flex flex-col min-w-0">
        {/* Topbar Liquid Glass */}
        <header className="no-print sticky top-0 z-20 liquid-glass border-b border-border-line/70 px-4 sm:px-6 py-3 flex items-center justify-between gap-3">
          <div className="flex items-center gap-3 min-w-0">
            <button
              onClick={() => setMobileMenuOpen(true)}
              className="md:hidden btn-paper rounded-xl p-2 cursor-pointer"
              aria-label="Mở menu"
            >
              <Menu className="w-5 h-5" />
            </button>
            <div className="min-w-0">
              <h1 className="text-base sm:text-lg font-extrabold text-ink truncate">
                {activeConfig.label}
              </h1>
              <p className="hidden sm:block text-xs text-ink-muted truncate">
                {activeConfig.description}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            {updateState &&
              (updateState.status === 'available' ||
                updateState.status === 'downloading' ||
                updateState.status === 'downloaded') && (
                <button
                  onClick={() => setUpdateModalDismissed(false)}
                  className="btn-brass inline-flex items-center gap-1.5 rounded-xl px-3 py-2 text-xs font-extrabold cursor-pointer"
                  title="Bấm để xem và tải bản cập nhật mới"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>
                    {updateState.status === 'downloading'
                      ? `Đang tải ${Math.round(updateState.percent ?? 0)}%`
                      : updateState.status === 'downloaded'
                      ? `Cài v${updateState.latestVersion}`
                      : `Có bản mới v${updateState.latestVersion}`}
                  </span>
                </button>
              )}
            <button
              onClick={() => handleNavigate('settings')}
              title={authUser ? `Đang đồng bộ: ${authUser.email}` : 'Đăng nhập để đồng bộ tài khoản'}
              className={`btn-paper inline-flex items-center gap-1.5 rounded-xl px-3 py-2 text-xs font-bold cursor-pointer ${
                authUser ? 'text-moss' : 'text-ink-muted'
              }`}
            >
              <Cloud className="w-4 h-4" />
              <span className="hidden sm:inline max-w-[140px] truncate">
                {authUser ? authUser.email?.split('@')[0] : 'Đăng nhập'}
              </span>
            </button>
            <button
              onClick={cycleFontScale}
              title="Bấm để phóng to / thu nhỏ chữ"
              className="btn-paper rounded-xl px-3 py-2 text-xs font-extrabold text-hydro cursor-pointer"
            >
              {db.settings.fontScale === 'normal'
                ? 'A'
                : db.settings.fontScale === 'large'
                ? 'A+'
                : 'A++'}
            </button>
          </div>
        </header>

        {/* Workspace Content */}
        <main className="flex-1 w-full max-w-6xl mx-auto px-4 sm:px-6 py-5 sm:py-6 pb-24 md:pb-10">
          {(
            [
              [
                'dashboard',
                <DashboardView
                  db={db}
                  onNavigate={handleNavigate}
                  onQuickAddTask={handleQuickAddTask}
                />,
              ],
              ['ai_assistant', <AiAssistantView aiSettings={db.settings.ai} notify={notify} />],
              ['bien_ban_designer', <BienBanDesignerView notify={notify} />],
              ['file_converter', <FileConverterView notify={notify} />],
              ['doc_compare', <DocCompareView notify={notify} />],
              ['doc_translator', <DocTranslatorView aiSettings={db.settings.ai} notify={notify} />],
              ['wifi_share', <WifiShareView notify={notify} />],
              ['cad_viewer', <CadViewerView notify={notify} />],
              ['disk_cleaner', <DiskCleanerView notify={notify} />],
              [
                'tasks',
                <TasksView
                  tasks={db.tasks}
                  onChange={(tasks) => setDb((prev) => ({ ...prev, tasks }))}
                  notify={notify}
                  onTestAlert={() =>
                    sendSystemAlert(
                      'Thử thông báo — ThủyLợi Desk',
                      'Chuông nhắc và thông báo Windows đang hoạt động tốt!'
                    )
                  }
                  autoFocusNew={focusNewTask}
                />,
              ],
              [
                'spreadsheet',
                <SpreadsheetView
                  sheets={db.sheets}
                  onChange={(sheets) => setDb((prev) => ({ ...prev, sheets }))}
                  notify={notify}
                />,
              ],
              [
                'attendance',
                <AttendanceView
                  attendance={db.attendance}
                  defaultSite={db.settings.defaultSite}
                  onChange={(attendance) => setDb((prev) => ({ ...prev, attendance }))}
                  notify={notify}
                />,
              ],
              ['converter', <ConverterView notify={notify} />],
              [
                'contacts',
                <ContactsView
                  contacts={db.contacts}
                  links={db.links}
                  onChangeContacts={(contacts) => setDb((prev) => ({ ...prev, contacts }))}
                  onChangeLinks={(links) => setDb((prev) => ({ ...prev, links }))}
                  notify={notify}
                />,
              ],
              [
                'settings',
                <SettingsView
                  db={db}
                  onChangeDb={setDb}
                  notify={notify}
                  authUser={authUser}
                  syncStatus={syncStatus}
                  lastSyncAt={lastSyncAt}
                  onManualSync={handleManualSync}
                />,
              ],
            ] as [ModuleId, React.ReactNode][]
          )
            .filter(([id]) => visitedModules.includes(id))
            .map(([id, node]) => (
              <div
                key={id}
                className={activeModule === id ? 'block' : 'hidden'}
                aria-hidden={activeModule !== id}
              >
                {node}
              </div>
            ))}
        </main>

        {/* Thanh điều hướng dưới cùng cho điện thoại */}
        <nav className="no-print md:hidden fixed bottom-0 inset-x-0 z-30 liquid-glass border-t border-border-line px-2 py-1.5 flex items-center justify-around">
          {(['dashboard', 'ai_assistant', 'tasks', 'file_converter', 'cad_viewer'] as ModuleId[]).map(
            (id) => {
              const mod = APP_MODULES.find((m) => m.id === id)!;
              const active = id === activeModule;
              return (
                <button
                  key={id}
                  onClick={() => handleNavigate(id)}
                  className={`flex flex-col items-center gap-0.5 rounded-xl px-2.5 py-1.5 text-[11px] font-bold transition-colors ${
                    active ? 'text-hydro bg-hydro-light' : 'text-ink-muted'
                  }`}
                >
                  <ModuleIcon name={mod.iconName} className="w-4.5 h-4.5" />
                  <span>{mod.shortLabel}</span>
                </button>
              );
            }
          )}
        </nav>
      </div>

      <ToastContainer toasts={toasts} />
      {!engineModalDismissed && (
        <EngineSetupModal
          state={engineSetupState}
          onRetry={() => window.thuyLoiDesktop?.retryEngineSetup?.()}
          onDismiss={() => setEngineModalDismissed(true)}
        />
      )}
      {!updateModalDismissed && (
        <UpdateModal
          state={updateState}
          onDownload={() => window.thuyLoiDesktop?.downloadUpdate?.()}
          onInstall={() => window.thuyLoiDesktop?.installUpdateNow?.()}
          onClose={() => setUpdateModalDismissed(true)}
        />
      )}
    </div>
  );
}

export default App;
