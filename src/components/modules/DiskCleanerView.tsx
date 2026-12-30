import { useCallback, useEffect, useState } from 'react';
import {
  FolderOpen,
  HardDrive,
  Loader2,
  RefreshCw,
  Search,
  Sparkles,
  Trash2,
} from 'lucide-react';
import type { CleanItem, DriveInfo, LargeFileItem } from '../../types/desktop';
import { ConfirmDialog } from '../ui/ConfirmDialog';

function formatSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

export function DiskCleanerView({
  notify,
}: {
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}) {
  const desktop = window.thuyLoiDesktop;
  const isDesktop = Boolean(desktop?.isDesktop && desktop?.diskGetDrives);

  const [drives, setDrives] = useState<DriveInfo[]>([]);
  const [junkItems, setJunkItems] = useState<CleanItem[]>([]);
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [scanning, setScanning] = useState(false);
  const [cleaning, setCleaning] = useState(false);
  const [confirmClean, setConfirmClean] = useState(false);

  // Quét file nặng trên từng ổ
  const [selectedDrive, setSelectedDrive] = useState('C:');
  const [minMB, setMinMB] = useState(150);
  const [largeFiles, setLargeFiles] = useState<LargeFileItem[]>([]);
  const [scanningLarge, setScanningLarge] = useState(false);

  const refreshDrivesAndJunk = useCallback(async () => {
    if (!desktop?.diskGetDrives || !desktop?.diskScanJunk) return;
    setScanning(true);
    try {
      const [drvList, junkList] = await Promise.all([
        desktop.diskGetDrives(),
        desktop.diskScanJunk(),
      ]);
      setDrives(drvList);
      if (drvList.length > 0 && !drvList.some((d) => d.letter === selectedDrive)) {
        setSelectedDrive(drvList[0].letter);
      }
      setJunkItems(junkList);
      setSelectedIds(new Set(junkList.filter((j) => j.bytes > 0).map((j) => j.id)));
    } catch {
      notify('Không quét được dung lượng ổ đĩa.', 'warning');
    } finally {
      setScanning(false);
    }
  }, [desktop, notify, selectedDrive]);

  useEffect(() => {
    if (isDesktop) {
      refreshDrivesAndJunk();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [isDesktop]);

  const toggleJunk = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const totalSelectedBytes = junkItems
    .filter((j) => selectedIds.has(j.id))
    .reduce((sum, j) => sum + j.bytes, 0);

  const handleClean = async () => {
    setConfirmClean(false);
    if (!desktop?.diskCleanJunk || selectedIds.size === 0) return;
    setCleaning(true);
    try {
      const res = await desktop.diskCleanJunk(Array.from(selectedIds));
      notify(`Đã dọn sạch ${formatSize(res.freedBytes)} rác an toàn!`, 'success');
      await refreshDrivesAndJunk();
    } catch {
      notify('Có lỗi khi dọn rác.', 'warning');
    } finally {
      setCleaning(false);
    }
  };

  const handleScanLarge = async () => {
    if (!desktop?.diskScanLargeFiles) return;
    setScanningLarge(true);
    setLargeFiles([]);
    try {
      const list = await desktop.diskScanLargeFiles(selectedDrive, minMB);
      setLargeFiles(list);
      notify(
        list.length > 0
          ? `Tìm thấy ${list.length} tệp nặng nhất trên ổ ${selectedDrive}.`
          : `Không có tệp nào lớn hơn ${minMB} MB trên ổ ${selectedDrive}.`,
        'info'
      );
    } catch {
      notify('Không quét được file nặng.', 'warning');
    } finally {
      setScanningLarge(false);
    }
  };

  return (
    <div className="space-y-5">
      {/* Tổng quan TẤT CẢ các ổ đĩa */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-start gap-3">
            <span className="rounded-2xl bg-hydro-light p-2.5 text-hydro shrink-0">
              <HardDrive className="w-6 h-6" />
            </span>
            <div>
              <h2 className="text-lg font-extrabold text-ink">Dung lượng tất cả các ổ đĩa</h2>
              <p className="text-xs text-ink-muted">
                Theo dõi ổ C:, D:, E:... theo thời gian thực để tránh đầy ổ làm máy chậm.
              </p>
            </div>
          </div>

          <button
            onClick={refreshDrivesAndJunk}
            disabled={scanning || !isDesktop}
            className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-bold cursor-pointer disabled:opacity-45"
          >
            {scanning ? <Loader2 className="w-4 h-4 animate-spin" /> : <RefreshCw className="w-4 h-4 text-hydro" />}
            <span>Quét lại</span>
          </button>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3.5">
          {drives.map((d) => {
            const danger = d.usedPct >= 88;
            const warn = d.usedPct >= 75 && d.usedPct < 88;
            return (
              <div
                key={d.letter}
                className="rounded-2xl border border-border-line bg-surface-soft p-4 space-y-2.5"
              >
                <div className="flex items-center justify-between gap-2">
                  <div className="font-extrabold text-ink text-base">
                    {d.letter} <span className="text-xs font-semibold text-ink-muted">{d.label}</span>
                  </div>
                  <span
                    className={`font-mono text-xs font-bold px-2 py-0.5 rounded-full ${
                      danger
                        ? 'bg-brick-light text-brick'
                        : warn
                        ? 'bg-amber-light text-amber-dark'
                        : 'bg-moss-light text-moss'
                    }`}
                  >
                    {d.usedPct}%
                  </span>
                </div>

                <div className="h-3 w-full rounded-full bg-paper-deep overflow-hidden">
                  <div
                    className={`h-full rounded-full transition-all duration-500 ${
                      danger ? 'bg-brick' : warn ? 'bg-amber-brass' : 'bg-hydro'
                    }`}
                    style={{ width: `${Math.min(100, d.usedPct)}%` }}
                  />
                </div>

                <div className="flex items-center justify-between text-xs text-ink-muted font-mono">
                  <span>Trống: <strong className="text-ink">{formatSize(d.freeBytes)}</strong></span>
                  <span>Tổng: {formatSize(d.totalBytes)}</span>
                </div>
              </div>
            );
          })}
        </div>
      </section>

      {/* Dọn rác an toàn */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-base font-extrabold text-ink flex items-center gap-2">
              <Sparkles className="w-4 h-4 text-amber-brass" />
              <span>Dọn rác an toàn trên tất cả các ổ</span>
            </h3>
            <p className="text-xs text-ink-muted mt-0.5">
              Chỉ xóa file tạm hệ thống, cache web &amp; thùng rác — <strong>tuyệt đối không đụng tài liệu cá nhân hay mật khẩu đã lưu</strong>.
            </p>
          </div>

          <button
            onClick={() => setConfirmClean(true)}
            disabled={cleaning || selectedIds.size === 0 || !isDesktop}
            className="btn-brass inline-flex items-center justify-center gap-2 rounded-2xl px-5 py-2.5 text-sm font-extrabold cursor-pointer shrink-0 disabled:opacity-45"
          >
            {cleaning ? <Loader2 className="w-4 h-4 animate-spin" /> : <Trash2 className="w-4 h-4" />}
            <span>Dọn ngay ({formatSize(totalSelectedBytes)})</span>
          </button>
        </div>

        <div className="space-y-2">
          {junkItems.map((item) => {
            const checked = selectedIds.has(item.id);
            return (
              <label
                key={item.id}
                className="flex items-center justify-between gap-3 rounded-2xl border border-border-line bg-surface-soft p-3.5 cursor-pointer hover:border-hydro/40 transition-colors"
              >
                <div className="flex items-start gap-3 min-w-0">
                  <input
                    type="checkbox"
                    checked={checked}
                    onChange={() => toggleJunk(item.id)}
                    className="accent-hydro w-4 h-4 mt-0.5 shrink-0"
                  />
                  <div className="min-w-0">
                    <div className="font-bold text-sm text-ink">{item.label}</div>
                    <div className="text-xs text-ink-muted">{item.description}</div>
                  </div>
                </div>
                <div className="text-right shrink-0 font-mono">
                  <div className="text-sm font-extrabold text-hydro">{formatSize(item.bytes)}</div>
                  <div className="text-[11px] text-ink-muted">{item.count} tệp</div>
                </div>
              </label>
            );
          })}
        </div>
      </section>

      {/* Tìm file nặng nhất trên từng ổ */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h3 className="text-base font-extrabold text-ink">Tìm tệp chiếm nhiều dung lượng nhất</h3>
            <p className="text-xs text-ink-muted">
              Chọn bất kỳ ổ nào (C:, D:, E:...) để tìm top 20 file nặng nhất, tự xem và mở thư mục xóa bớt nếu cần.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <select
              value={selectedDrive}
              onChange={(e) => setSelectedDrive(e.target.value)}
              className="rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-xs font-bold text-ink"
            >
              {drives.map((d) => (
                <option key={d.letter} value={d.letter}>
                  Ổ {d.letter} ({d.label})
                </option>
              ))}
            </select>
            <select
              value={minMB}
              onChange={(e) => setMinMB(Number(e.target.value))}
              className="rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-xs font-bold text-ink"
            >
              <option value={50}>Từ 50 MB trở lên</option>
              <option value={150}>Từ 150 MB trở lên</option>
              <option value={500}>Từ 500 MB trở lên</option>
              <option value={1024}>Từ 1 GB trở lên</option>
            </select>
            <button
              onClick={handleScanLarge}
              disabled={scanningLarge || !isDesktop}
              className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-bold cursor-pointer disabled:opacity-45"
            >
              {scanningLarge ? <Loader2 className="w-4 h-4 animate-spin" /> : <Search className="w-4 h-4" />}
              <span>Quét ổ {selectedDrive}</span>
            </button>
          </div>
        </div>

        {largeFiles.length > 0 && (
          <ul className="space-y-2 max-h-[340px] overflow-y-auto pr-1">
            {largeFiles.map((f) => (
              <li
                key={f.path}
                className="flex items-center justify-between gap-3 rounded-xl border border-border-line bg-white px-3.5 py-2.5 text-xs"
              >
                <div className="min-w-0">
                  <div className="font-bold text-ink truncate">{f.name}</div>
                  <div className="font-mono text-[11px] text-ink-muted truncate">{f.path}</div>
                </div>
                <div className="flex items-center gap-2.5 shrink-0">
                  <span className="font-mono font-extrabold text-brick">{formatSize(f.bytes)}</span>
                  <button
                    onClick={() => desktop?.showInFolder(f.path)}
                    className="btn-paper inline-flex items-center gap-1 rounded-lg px-2.5 py-1.5 text-[11px] font-bold text-hydro cursor-pointer"
                  >
                    <FolderOpen className="w-3.5 h-3.5" />
                    <span>Mở</span>
                  </button>
                </div>
              </li>
            ))}
          </ul>
        )}
      </section>

      <ConfirmDialog
        open={confirmClean}
        title="Dọn sạch các mục rác đã chọn?"
        message={`Ứng dụng sẽ xóa an toàn khoảng ${formatSize(totalSelectedBytes)} file tạm / cache / thùng rác. Tài liệu cá nhân của bố mẹ sẽ KHÔNG bị ảnh hưởng.`}
        confirmText="Dọn sạch ngay"
        danger={false}
        onConfirm={handleClean}
        onCancel={() => setConfirmClean(false)}
      />
    </div>
  );
}
