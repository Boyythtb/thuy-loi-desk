import { motion } from 'framer-motion';
import {
  ArrowRight,
  CheckCircle2,
  Clock,
  FileText,
  Layers,
  Pin,
  Sparkles,
  SunMedium,
  Wrench,
} from 'lucide-react';
import type { AppDatabase, ModuleId } from '../../types/app';
import { FUTURE_EXPERT_MODULES } from '../../data/modules';
import { currentMonthKey, formatDateVN, getGreetingVN, todayISO } from '../../lib/utils';

interface DashboardViewProps {
  db: AppDatabase;
  onNavigate: (moduleId: ModuleId) => void;
  onQuickAddTask: () => void;
}

export function DashboardView({ db, onNavigate }: DashboardViewProps) {
  const today = todayISO();
  const monthKey = currentMonthKey();
  const pendingTasks = db.tasks.filter((t) => !t.done);
  const dueTodayTasks = pendingTasks.filter((t) => t.dueDate === today);

  const monthRecords = Object.values(db.attendance).filter((r) => r.date.startsWith(monthKey));
  const totalWorkDays = monthRecords.reduce((sum, r) => {
    if (r.status === 'full') return sum + 1;
    if (r.status === 'half') return sum + 0.5;
    if (r.status === 'overtime') return sum + 1.5;
    return sum;
  }, 0);

  const dateDisplay = new Date().toLocaleDateString('vi-VN', {
    weekday: 'long',
    day: '2-digit',
    month: '2-digit',
    year: 'numeric',
  });

  const shortcuts: { id: ModuleId; title: string; desc: string; tone: string }[] = [
    {
      id: 'file_converter',
      title: 'Chuyển đổi file & PDF',
      desc: 'PDF ↔ Word/Excel/Ảnh, ghép/tách PDF',
      tone: 'bg-hydro-light text-hydro border-hydro/20',
    },
    {
      id: 'cad_viewer',
      title: 'Xem & đổi bản vẽ CAD',
      desc: 'Mở DXF/DWG, zoom/kéo, lọc layer, xuất PDF',
      tone: 'bg-[#ebe8f2] text-[#453a6b] border-[#453a6b]/15',
    },
    {
      id: 'wifi_share',
      title: 'Gửi file qua Wi-Fi',
      desc: 'Quét mã QR bắn ảnh/file hai chiều',
      tone: 'bg-amber-light text-amber-dark border-amber-brass/25',
    },
    {
      id: 'tasks',
      title: 'Sổ việc & Nhắc lịch',
      desc: 'Ghi việc, hẹn ngày giờ tự động báo chuông',
      tone: 'bg-moss-light text-moss border-moss/20',
    },
  ];

  return (
    <div className="space-y-6">
      {/* Banner chào buổi + nút thao tác nhanh */}
      <motion.section
        initial={{ opacity: 0, y: 12 }}
        animate={{ opacity: 1, y: 0 }}
        transition={{ type: 'spring', stiffness: 320, damping: 28 }}
        className="relative overflow-hidden rounded-3xl border border-hydro-dark/20 bg-gradient-to-br from-[#0f5c6e] via-[#12687c] to-[#0b4452] p-6 sm:p-8 text-white shadow-[0_14px_34px_rgba(15,92,110,0.22)]"
      >
        {/* Họa tiết đường bình độ / bản vẽ thủy lợi chìm */}
        <svg
          className="pointer-events-none absolute -right-10 -bottom-10 h-64 w-64 opacity-15"
          viewBox="0 0 240 240"
          fill="none"
          aria-hidden="true"
        >
          <path d="M10 180 Q 60 120, 120 150 T 230 100" stroke="white" strokeWidth="2.5" />
          <path d="M0 205 Q 70 145, 130 175 T 240 125" stroke="white" strokeWidth="1.5" />
          <path d="M20 150 Q 80 90, 140 120 T 240 70" stroke="white" strokeWidth="1.5" />
          <circle cx="170" cy="80" r="46" stroke="white" strokeWidth="1.2" strokeDasharray="5 5" />
        </svg>

        <div className="relative z-10 flex flex-col gap-5 lg:flex-row lg:items-center lg:justify-between">
          <div>
            <div className="inline-flex items-center gap-2 rounded-full bg-white/14 px-3 py-1 text-xs font-semibold tracking-wide text-amber-100 backdrop-blur-sm">
              <SunMedium className="w-3.5 h-3.5" />
              <span className="capitalize">{dateDisplay}</span>
            </div>
            <h1 className="mt-3 text-2xl sm:text-3xl font-extrabold tracking-tight leading-snug">
              {getGreetingVN()}!
            </h1>
            <p className="mt-1.5 text-sm sm:text-base text-white/85 max-w-2xl">
              Trợ lý công việc &amp; tiện ích tin học — hỏi AI làm file Word/Excel, đổi file PDF/CAD, chia sẻ Wi-Fi QR, nhắc việc và dọn ổ đĩa.
            </p>
          </div>

          <div className="flex flex-wrap gap-3 shrink-0">
            <button
              onClick={() => onNavigate('ai_assistant')}
              className="btn-brass inline-flex items-center gap-2 rounded-2xl px-5 py-3 text-sm font-bold cursor-pointer"
            >
              <Sparkles className="w-4 h-4 stroke-[2.5]" />
              <span>Hỏi Trợ lý AI</span>
            </button>
            <button
              onClick={() => onNavigate('file_converter')}
              className="inline-flex items-center gap-2 rounded-2xl border border-white/30 bg-white/14 px-5 py-3 text-sm font-semibold text-white backdrop-blur-sm hover:bg-white/22 transition-colors cursor-pointer"
            >
              <Layers className="w-4 h-4" />
              <span>Chuyển đổi file</span>
            </button>
          </div>
        </div>
      </motion.section>

      {/* 4 chỉ số nhanh */}
      <section className="grid grid-cols-2 lg:grid-cols-4 gap-3.5 sm:gap-4">
        {[
          {
            label: 'Việc chưa xong',
            value: pendingTasks.length,
            sub: `${dueTodayTasks.length} việc hạn hôm nay`,
            icon: Clock,
            color: 'text-amber-dark bg-amber-light',
            target: 'tasks' as ModuleId,
          },
          {
            label: 'Ngày công tháng',
            value: totalWorkDays,
            sub: `${monthRecords.length} ngày đã ghi`,
            icon: CheckCircle2,
            color: 'text-moss bg-moss-light',
            target: 'attendance' as ModuleId,
          },
          {
            label: 'Danh bạ liên hệ',
            value: db.contacts.length,
            sub: 'Đối tác & đội thi công',
            icon: FileText,
            color: 'text-hydro bg-hydro-light',
            target: 'contacts' as ModuleId,
          },
          {
            label: 'Bảng tính & Danh bạ',
            value: `${db.sheets.length} / ${db.contacts.length}`,
            sub: 'Bảng Excel / Liên hệ',
            icon: Layers,
            color: 'text-[#453a6b] bg-[#ebe8f2]',
            target: 'spreadsheet' as ModuleId,
          },
        ].map((item, idx) => (
          <motion.button
            key={item.label}
            initial={{ opacity: 0, y: 10 }}
            animate={{ opacity: 1, y: 0 }}
            transition={{ delay: 0.04 * idx, type: 'spring', stiffness: 320, damping: 28 }}
            whileHover={{ y: -2 }}
            whileTap={{ scale: 0.98 }}
            onClick={() => onNavigate(item.target)}
            className="draft-card rounded-2xl p-4 sm:p-5 text-left transition-colors hover:border-hydro/40 cursor-pointer"
          >
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs sm:text-sm font-semibold text-ink-muted">{item.label}</span>
              <span className={`rounded-xl p-2 ${item.color}`}>
                <item.icon className="w-4 h-4" />
              </span>
            </div>
            <div className="mt-2.5 font-mono text-2xl sm:text-3xl font-bold text-ink">{item.value}</div>
            <div className="mt-1 text-xs text-ink-muted">{item.sub}</div>
          </motion.button>
        ))}
      </section>

      {/* Lối tắt công cụ tin học */}
      <section>
        <div className="flex items-center justify-between mb-3">
          <h2 className="text-base sm:text-lg font-bold text-ink">Mở nhanh công cụ tin học</h2>
        </div>
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3.5">
          {shortcuts.map((sc) => (
            <button
              key={sc.id}
              onClick={() => onNavigate(sc.id)}
              className="group draft-card flex flex-col justify-between rounded-2xl p-4 text-left hover:border-hydro/45 transition-all cursor-pointer"
            >
              <div>
                <span className={`inline-block rounded-lg border px-2.5 py-1 text-xs font-bold ${sc.tone}`}>
                  {sc.title}
                </span>
                <p className="mt-2.5 text-sm text-ink-muted leading-snug">{sc.desc}</p>
              </div>
              <div className="mt-3 flex items-center gap-1 text-xs font-bold text-hydro group-hover:translate-x-1 transition-transform">
                <span>Mở ngay</span>
                <ArrowRight className="w-3.5 h-3.5" />
              </div>
            </button>
          ))}
        </div>
      </section>

      {/* 2 cột: Việc ưu tiên + Văn bản ghim */}
      <section className="grid grid-cols-1 lg:grid-cols-2 gap-4 sm:gap-5">
        <div className="draft-card rounded-3xl p-5">
          <div className="flex items-center justify-between mb-4">
            <h2 className="text-base font-bold text-ink">Việc cần làm gần nhất</h2>
            <button
              onClick={() => onNavigate('tasks')}
              className="text-xs font-bold text-hydro hover:underline cursor-pointer"
            >
              Xem tất cả →
            </button>
          </div>
          {pendingTasks.length === 0 ? (
            <div className="rounded-2xl border border-dashed border-border-line bg-surface-soft p-6 text-center text-sm text-ink-muted">
              Không có việc tồn đọng. Bấm &ldquo;Thêm việc mới&rdquo; để ghi lại đầu việc cần nhớ.
            </div>
          ) : (
            <ul className="space-y-2.5">
              {pendingTasks.slice(0, 4).map((task) => (
                <li
                  key={task.id}
                  onClick={() => onNavigate('tasks')}
                  className="flex items-start justify-between gap-3 rounded-2xl border border-border-line/70 bg-surface-soft p-3.5 hover:border-hydro/40 cursor-pointer transition-colors"
                >
                  <div className="min-w-0">
                    <p className="font-semibold text-sm text-ink truncate">{task.title}</p>
                    <p className="mt-0.5 text-xs text-ink-muted">
                      {task.category} · Hạn {formatDateVN(task.dueDate)}
                    </p>
                  </div>
                  <span
                    className={`shrink-0 rounded-full px-2.5 py-0.5 text-xs font-bold ${
                      task.priority === 'Cao'
                        ? 'bg-brick-light text-brick'
                        : task.priority === 'Trung bình'
                        ? 'bg-amber-light text-amber-dark'
                        : 'bg-hydro-light text-hydro'
                    }`}
                  >
                    {task.priority}
                  </span>
                </li>
              ))}
            </ul>
          )}
        </div>

        <div className="draft-card rounded-3xl p-5">
          <div className="flex items-center justify-between mb-4">
            <h2 className="text-base font-bold text-ink flex items-center gap-2">
              <Pin className="w-4 h-4 text-amber-brass" />
              <span>Việc có hẹn giờ nhắc</span>
            </h2>
            <button
              onClick={() => onNavigate('tasks')}
              className="text-xs font-bold text-hydro hover:underline cursor-pointer"
            >
              Mở sổ việc →
            </button>
          </div>
          {pendingTasks.filter((t) => t.remind && t.dueTime).length === 0 ? (
            <div className="rounded-2xl border border-dashed border-border-line bg-surface-soft p-6 text-center text-sm text-ink-muted">
              Chưa có công việc nào bật hẹn giờ nhắc. Vào Sổ việc để thêm giờ nhắc tự động báo trên Windows.
            </div>
          ) : (
            <ul className="space-y-2.5">
              {pendingTasks
                .filter((t) => t.remind && t.dueTime)
                .slice(0, 4)
                .map((task) => (
                  <li
                    key={task.id}
                    onClick={() => onNavigate('tasks')}
                    className="flex items-center justify-between gap-3 rounded-2xl border border-border-line/70 bg-surface-soft p-3.5 hover:border-hydro/40 cursor-pointer transition-colors"
                  >
                    <div className="min-w-0">
                      <p className="font-semibold text-sm text-ink truncate">{task.title}</p>
                      <p className="mt-0.5 text-xs text-ink-muted truncate">{task.category}</p>
                    </div>
                    <span className="font-mono text-xs font-bold text-amber-dark bg-amber-light px-2.5 py-1 rounded-lg shrink-0">
                      {formatDateVN(task.dueDate)} · {task.dueTime}
                    </span>
                  </li>
                ))}
            </ul>
          )}
        </div>
      </section>

      {/* Khe cắm mở rộng cho tính năng chuyên môn sâu */}
      <section className="rounded-3xl border border-dashed border-hydro/35 bg-hydro-light/45 p-5 sm:p-6">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2 mb-4">
          <div className="flex items-center gap-2.5">
            <span className="rounded-xl bg-hydro text-white p-2">
              <Wrench className="w-4 h-4" />
            </span>
            <div>
              <h2 className="text-base font-bold text-ink">Khu vực sẵn sàng gắn mô-đun chuyên môn sâu</h2>
              <p className="text-xs text-ink-muted">
                Kiến trúc đã chia sẵn từng mô-đun — khi cần tính toán kỹ thuật thủy lợi/xây dựng nào chỉ việc cắm thêm.
              </p>
            </div>
          </div>
          <span className="inline-flex items-center gap-1.5 rounded-full bg-white px-3 py-1 text-xs font-semibold text-hydro border border-hydro/20 w-fit">
            <Sparkles className="w-3.5 h-3.5 text-amber-brass" />
            Dễ nâng cấp
          </span>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
          {FUTURE_EXPERT_MODULES.map((slot) => (
            <div
              key={slot.id}
              className="rounded-2xl border border-hydro/15 bg-white/75 p-4 flex flex-col justify-between"
            >
              <div>
                <span className="inline-block rounded-md bg-paper-deep px-2 py-0.5 text-[11px] font-bold text-ink-muted">
                  {slot.tag}
                </span>
                <h3 className="mt-2 text-sm font-bold text-ink">{slot.title}</h3>
                <p className="mt-1 text-xs leading-relaxed text-ink-muted">{slot.subtitle}</p>
              </div>
            </div>
          ))}
        </div>
      </section>
    </div>
  );
}
