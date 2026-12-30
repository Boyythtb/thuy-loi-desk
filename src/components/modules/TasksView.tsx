import { useMemo, useState } from 'react';
import { motion } from 'framer-motion';
import { Bell, BellRing, Check, Clock, Plus, Search, Trash2, Calendar, Tag } from 'lucide-react';
import type { TaskCategory, TaskItem, TaskPriority } from '../../types/app';
import { createId, formatDateVN, todayISO } from '../../lib/utils';
import { ConfirmDialog } from '../ui/ConfirmDialog';

interface TasksViewProps {
  tasks: TaskItem[];
  onChange: (tasks: TaskItem[]) => void;
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
  onTestAlert?: () => void;
  autoFocusNew?: boolean;
}

const CATEGORIES: TaskCategory[] = ['Công trường', 'Hồ sơ giấy tờ', 'Họp & Báo cáo', 'Khác'];
const PRIORITIES: TaskPriority[] = ['Cao', 'Trung bình', 'Thấp'];

function currentTimePlusMinutes(mins = 5): string {
  const d = new Date(Date.now() + mins * 60000);
  return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

export function TasksView({ tasks, onChange, notify, onTestAlert, autoFocusNew }: TasksViewProps) {
  const [title, setTitle] = useState('');
  const [note, setNote] = useState('');
  const [category, setCategory] = useState<TaskCategory>('Công trường');
  const [priority, setPriority] = useState<TaskPriority>('Trung bình');
  const [dueDate, setDueDate] = useState(todayISO());
  const [dueTime, setDueTime] = useState(currentTimePlusMinutes(10));
  const [remind, setRemind] = useState(true);
  const [filter, setFilter] = useState<'all' | 'today' | 'remind' | 'pending' | 'done'>('all');
  const [search, setSearch] = useState('');
  const [deleteId, setDeleteId] = useState<string | null>(null);

  const today = todayISO();

  const filteredTasks = useMemo(() => {
    const q = search.trim().toLowerCase();
    return tasks.filter((t) => {
      if (filter === 'today' && t.dueDate !== today) return false;
      if (filter === 'remind' && (!t.remind || t.done)) return false;
      if (filter === 'pending' && t.done) return false;
      if (filter === 'done' && !t.done) return false;
      if (q && !t.title.toLowerCase().includes(q) && !t.note.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [tasks, filter, search, today]);

  const handleAdd = (e: React.FormEvent) => {
    e.preventDefault();
    const clean = title.trim();
    if (!clean) {
      notify('Vui lòng nhập nội dung công việc.', 'warning');
      return;
    }
    const newTask: TaskItem = {
      id: createId('task'),
      title: clean,
      note: note.trim(),
      category,
      priority,
      dueDate: dueDate || today,
      dueTime: remind ? dueTime || '08:00' : dueTime,
      remind,
      notified: false,
      done: false,
      createdAt: new Date().toISOString(),
    };
    onChange([newTask, ...tasks]);
    setTitle('');
    setNote('');
    notify(
      remind && newTask.dueTime
        ? `Đã thêm việc & hẹn thông báo lúc ${newTask.dueTime} ngày ${formatDateVN(newTask.dueDate)}.`
        : 'Đã thêm công việc mới.',
      'success'
    );
  };

  const toggleDone = (id: string) => {
    onChange(tasks.map((t) => (t.id === id ? { ...t, done: !t.done } : t)));
  };

  const toggleRemind = (id: string) => {
    onChange(
      tasks.map((t) =>
        t.id === id
          ? {
              ...t,
              remind: !t.remind,
              dueTime: t.dueTime || currentTimePlusMinutes(5),
              notified: false,
            }
          : t
      )
    );
  };

  const handleDelete = () => {
    if (!deleteId) return;
    onChange(tasks.filter((t) => t.id !== deleteId));
    setDeleteId(null);
    notify('Đã xóa công việc.', 'info');
  };

  return (
    <div className="space-y-5">
      {/* Form thêm việc có hẹn giờ thông báo */}
      <form onSubmit={handleAdd} className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 className="text-lg font-bold text-ink">Ghi công việc &amp; Hẹn giờ nhắc</h2>
            <p className="text-xs text-ink-muted">
              Còn {tasks.filter((t) => !t.done).length} việc chưa xong ·{' '}
              {tasks.filter((t) => !t.done && t.remind).length} việc đang bật chuông nhắc
            </p>
          </div>
          {onTestAlert && (
            <button
              type="button"
              onClick={onTestAlert}
              className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3.5 py-2 text-xs font-bold text-hydro cursor-pointer"
            >
              <BellRing className="w-4 h-4 text-amber-brass" />
              <span>Thử thông báo</span>
            </button>
          )}
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-3">
          <div className="md:col-span-6">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Nội dung công việc *</label>
            <input
              type="text"
              autoFocus={autoFocusNew}
              value={title}
              onChange={(e) => setTitle(e.target.value)}
              placeholder="Ví dụ: Gọi xe giao đá 1x2, họp giao ban..."
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2.5 text-sm text-ink placeholder:text-ink-muted/60 focus:border-hydro"
            />
          </div>

          <div className="md:col-span-3">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Phân loại</label>
            <select
              value={category}
              onChange={(e) => setCategory(e.target.value as TaskCategory)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2.5 text-sm text-ink"
            >
              {CATEGORIES.map((c) => (
                <option key={c} value={c}>
                  {c}
                </option>
              ))}
            </select>
          </div>

          <div className="md:col-span-3">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Mức ưu tiên</label>
            <select
              value={priority}
              onChange={(e) => setPriority(e.target.value as TaskPriority)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2.5 text-sm text-ink"
            >
              {PRIORITIES.map((p) => (
                <option key={p} value={p}>
                  {p}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-5">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Ghi chú thêm</label>
            <input
              type="text"
              value={note}
              onChange={(e) => setNote(e.target.value)}
              placeholder="Địa điểm, người liên hệ..."
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2.5 text-sm text-ink placeholder:text-ink-muted/60"
            />
          </div>
          <div className="md:col-span-3">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Ngày</label>
            <input
              type="date"
              value={dueDate}
              onChange={(e) => setDueDate(e.target.value)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2.5 text-sm text-ink font-mono"
            />
          </div>
          <div className="md:col-span-2">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Giờ nhắc</label>
            <input
              type="time"
              value={dueTime}
              onChange={(e) => setDueTime(e.target.value)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2.5 text-sm text-ink font-mono"
            />
          </div>
          <div className="md:col-span-2">
            <button
              type="submit"
              className="btn-hydro w-full inline-flex items-center justify-center gap-1.5 rounded-xl px-4 py-2.5 text-sm font-bold cursor-pointer"
            >
              <Plus className="w-4 h-4 stroke-[2.5]" />
              <span>Thêm</span>
            </button>
          </div>
        </div>

        <label className="inline-flex items-center gap-2 text-xs font-bold text-ink cursor-pointer">
          <input
            type="checkbox"
            checked={remind}
            onChange={(e) => setRemind(e.target.checked)}
            className="accent-hydro w-4 h-4"
          />
          <Bell className="w-3.5 h-3.5 text-amber-brass" />
          <span>Gửi thông báo Windows &amp; chuông nhẹ khi đến đúng ngày giờ đã chọn</span>
        </label>
      </form>

      {/* Bộ lọc & tìm kiếm */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div className="flex flex-wrap gap-2">
          {[
            { id: 'all', label: 'Tất cả' },
            { id: 'remind', label: 'Có hẹn giờ' },
            { id: 'today', label: 'Hôm nay' },
            { id: 'pending', label: 'Chưa xong' },
            { id: 'done', label: 'Đã xong' },
          ].map((tab) => (
            <button
              key={tab.id}
              onClick={() => setFilter(tab.id as typeof filter)}
              className={`rounded-xl px-3.5 py-2 text-xs sm:text-sm font-bold transition-all cursor-pointer ${
                filter === tab.id
                  ? 'bg-hydro text-white shadow-[0_2px_0_#0a4250]'
                  : 'btn-paper text-ink-muted'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>

        <div className="relative w-full sm:w-64">
          <Search className="w-4 h-4 text-ink-muted absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Tìm việc..."
            className="w-full rounded-xl border border-border-line bg-surface pl-9 pr-3 py-2 text-sm text-ink"
          />
        </div>
      </div>

      {/* Danh sách công việc */}
      <div className="space-y-2.5">
        {filteredTasks.length === 0 ? (
          <div className="draft-card rounded-2xl p-8 text-center text-sm text-ink-muted">
            Chưa có công việc nào trong mục lọc này.
          </div>
        ) : (
          filteredTasks.map((task) => (
            <motion.div
              layout
              key={task.id}
              initial={{ opacity: 0, y: 8 }}
              animate={{ opacity: 1, y: 0 }}
              className={`draft-card rounded-2xl p-4 flex items-start gap-3.5 transition-opacity ${
                task.done ? 'opacity-70 bg-surface-soft' : ''
              }`}
            >
              <button
                type="button"
                onClick={() => toggleDone(task.id)}
                aria-label={task.done ? 'Đánh dấu chưa xong' : 'Đánh dấu hoàn thành'}
                className={`mt-0.5 flex h-6 w-6 shrink-0 items-center justify-center rounded-lg border-2 transition-colors cursor-pointer ${
                  task.done
                    ? 'border-moss bg-moss text-white'
                    : 'border-hydro/45 bg-surface hover:border-hydro'
                }`}
              >
                {task.done && <Check className="w-4 h-4 stroke-[3]" />}
              </button>

              <div className="flex-1 min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <h3
                    className={`font-bold text-sm sm:text-base ${
                      task.done ? 'line-through text-ink-muted' : 'text-ink'
                    }`}
                  >
                    {task.title}
                  </h3>
                  <span
                    className={`rounded-full px-2.5 py-0.5 text-[11px] font-bold ${
                      task.priority === 'Cao'
                        ? 'bg-brick-light text-brick'
                        : task.priority === 'Trung bình'
                        ? 'bg-amber-light text-amber-dark'
                        : 'bg-hydro-light text-hydro'
                    }`}
                  >
                    {task.priority}
                  </span>
                  {task.remind && !task.done && (
                    <span
                      className={`inline-flex items-center gap-1 rounded-full px-2.5 py-0.5 text-[11px] font-bold ${
                        task.notified
                          ? 'bg-moss-light text-moss'
                          : 'bg-amber-light text-amber-dark'
                      }`}
                    >
                      <Bell className="w-3 h-3" />
                      {task.notified ? 'Đã nhắc' : 'Đang hẹn'}
                    </span>
                  )}
                </div>
                {task.note && <p className="mt-1 text-sm text-ink-muted leading-relaxed">{task.note}</p>}
                <div className="mt-2 flex flex-wrap items-center gap-3 text-xs text-ink-muted">
                  <span className="inline-flex items-center gap-1">
                    <Tag className="w-3.5 h-3.5" />
                    {task.category}
                  </span>
                  <span className="inline-flex items-center gap-1 font-mono">
                    <Calendar className="w-3.5 h-3.5" />
                    {formatDateVN(task.dueDate)}
                  </span>
                  {task.dueTime && (
                    <span className="inline-flex items-center gap-1 font-mono font-bold text-hydro">
                      <Clock className="w-3.5 h-3.5" />
                      {task.dueTime}
                    </span>
                  )}
                </div>
              </div>

              <div className="flex items-center gap-1 shrink-0">
                <button
                  type="button"
                  onClick={() => toggleRemind(task.id)}
                  className={`rounded-xl p-2 transition-colors cursor-pointer ${
                    task.remind
                      ? 'bg-amber-light text-amber-dark'
                      : 'text-ink-muted hover:bg-paper-deep'
                  }`}
                  title={task.remind ? 'Tắt thông báo nhắc' : 'Bật thông báo nhắc'}
                >
                  <Bell className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => setDeleteId(task.id)}
                  className="rounded-xl p-2 text-ink-muted hover:bg-brick-light hover:text-brick transition-colors cursor-pointer"
                  aria-label="Xóa công việc"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              </div>
            </motion.div>
          ))
        )}
      </div>

      <ConfirmDialog
        open={Boolean(deleteId)}
        title="Xóa công việc này?"
        message="Công việc sẽ bị xóa khỏi danh sách và không thể hoàn tác."
        confirmText="Xóa"
        onConfirm={handleDelete}
        onCancel={() => setDeleteId(null)}
      />
    </div>
  );
}
