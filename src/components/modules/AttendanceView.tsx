import { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  ChevronLeft,
  ChevronRight,
  Cloud,
  CloudRain,
  Download,
  Sun,
} from 'lucide-react';
import type { AttendanceRecord, AttendanceStatus, WeatherType } from '../../types/app';
import { formatDateVN } from '../../lib/utils';

interface AttendanceViewProps {
  attendance: Record<string, AttendanceRecord>;
  defaultSite: string;
  onChange: (next: Record<string, AttendanceRecord>) => void;
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}

const STATUS_META: Record<
  AttendanceStatus,
  { label: string; short: string; points: number; badge: string }
> = {
  full: { label: 'Cả ngày (1 công)', short: '1.0', points: 1, badge: 'bg-moss-light text-moss border-moss/30' },
  half: { label: 'Nửa ngày (0.5 công)', short: '0.5', points: 0.5, badge: 'bg-amber-light text-amber-dark border-amber-brass/35' },
  overtime: { label: 'Tăng ca (1.5 công)', short: '1.5', points: 1.5, badge: 'bg-hydro-light text-hydro border-hydro/35' },
  off: { label: 'Nghỉ', short: 'N', points: 0, badge: 'bg-brick-light text-brick border-brick/30' },
};

export function AttendanceView({
  attendance,
  defaultSite,
  onChange,
  notify,
}: AttendanceViewProps) {
  const now = new Date();
  const [year, setYear] = useState(now.getFullYear());
  const [month, setMonth] = useState(now.getMonth()); // 0..11
  const [selectedDay, setSelectedDay] = useState<number>(now.getDate());

  const monthPrefix = `${year}-${String(month + 1).padStart(2, '0')}`;
  const selectedISO = `${monthPrefix}-${String(selectedDay).padStart(2, '0')}`;

  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const firstWeekday = (new Date(year, month, 1).getDay() + 6) % 7; // Mon=0..Sun=6

  const selectedRecord: AttendanceRecord = attendance[selectedISO] ?? {
    date: selectedISO,
    status: 'full',
    weather: 'Nắng',
    site: defaultSite,
    note: '',
  };

  const monthSummary = useMemo(() => {
    let totalDays = 0;
    let rainDays = 0;
    let recorded = 0;
    for (let d = 1; d <= daysInMonth; d++) {
      const key = `${monthPrefix}-${String(d).padStart(2, '0')}`;
      const rec = attendance[key];
      if (!rec) continue;
      recorded++;
      totalDays += STATUS_META[rec.status].points;
      if (rec.weather === 'Mưa') rainDays++;
    }
    return { totalDays, rainDays, recorded };
  }, [attendance, monthPrefix, daysInMonth]);

  const saveRecord = (patch: Partial<AttendanceRecord>) => {
    const nextRec: AttendanceRecord = {
      ...selectedRecord,
      ...patch,
      date: selectedISO,
    };
    onChange({
      ...attendance,
      [selectedISO]: nextRec,
    });
  };

  const clearRecord = () => {
    const copy = { ...attendance };
    delete copy[selectedISO];
    onChange(copy);
    notify(`Đã xóa chấm công ngày ${formatDateVN(selectedISO)}.`, 'info');
  };

  const goPrevMonth = () => {
    if (month === 0) {
      setYear((y) => y - 1);
      setMonth(11);
    } else {
      setMonth((m) => m - 1);
    }
    setSelectedDay(1);
  };

  const goNextMonth = () => {
    if (month === 11) {
      setYear((y) => y + 1);
      setMonth(0);
    } else {
      setMonth((m) => m + 1);
    }
    setSelectedDay(1);
  };

  const exportAttendanceExcel = () => {
    const rows = [];
    for (let d = 1; d <= daysInMonth; d++) {
      const key = `${monthPrefix}-${String(d).padStart(2, '0')}`;
      const rec = attendance[key];
      rows.push({
        Ngày: formatDateVN(key),
        'Trạng thái': rec ? STATUS_META[rec.status].label : 'Chưa ghi',
        'Số công': rec ? STATUS_META[rec.status].points : 0,
        'Thời tiết': rec ? rec.weather : '',
        'Công trình': rec ? rec.site : '',
        'Ghi chú': rec ? rec.note : '',
      });
    }
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, `Thang_${month + 1}_${year}`);
    XLSX.writeFile(wb, `ChamCong-Thang${month + 1}-${year}.xlsx`);
    notify(`Đã xuất bảng chấm công tháng ${month + 1}/${year}.`, 'success');
  };

  return (
    <div className="space-y-5">
      {/* Tổng hợp tháng */}
      <div className="draft-card rounded-3xl p-4 sm:p-5 flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <button
            onClick={goPrevMonth}
            className="btn-paper rounded-xl p-2 cursor-pointer"
            aria-label="Tháng trước"
          >
            <ChevronLeft className="w-5 h-5" />
          </button>
          <div className="min-w-[160px] text-center">
            <h2 className="text-lg font-extrabold text-ink">
              Tháng {month + 1} / {year}
            </h2>
            <p className="text-xs text-ink-muted">
              Đã ghi {monthSummary.recorded} ngày · {monthSummary.rainDays} ngày mưa
            </p>
          </div>
          <button
            onClick={goNextMonth}
            className="btn-paper rounded-xl p-2 cursor-pointer"
            aria-label="Tháng sau"
          >
            <ChevronRight className="w-5 h-5" />
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          <div className="rounded-2xl bg-moss-light border border-moss/25 px-4 py-2 text-center">
            <div className="text-[11px] font-bold text-moss uppercase">Tổng công</div>
            <div className="font-mono text-xl font-extrabold text-moss">{monthSummary.totalDays}</div>
          </div>
          <button
            onClick={exportAttendanceExcel}
            className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-4 py-2.5 text-sm font-bold cursor-pointer"
          >
            <Download className="w-4 h-4" />
            <span>Xuất Excel</span>
          </button>
        </div>
      </div>

      {/* Lịch + Chi tiết ngày */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
        <section className="lg:col-span-8 draft-card rounded-3xl p-4 sm:p-5">
          <div className="grid grid-cols-7 gap-1.5 text-center text-xs font-bold text-ink-muted mb-2">
            {['T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'CN'].map((w) => (
              <div key={w} className="py-1">
                {w}
              </div>
            ))}
          </div>

          <div className="grid grid-cols-7 gap-1.5 sm:gap-2">
            {Array.from({ length: firstWeekday }).map((_, i) => (
              <div key={`empty-${i}`} />
            ))}
            {Array.from({ length: daysInMonth }).map((_, idx) => {
              const day = idx + 1;
              const iso = `${monthPrefix}-${String(day).padStart(2, '0')}`;
              const rec = attendance[iso];
              const isSelected = day === selectedDay;
              return (
                <button
                  key={iso}
                  onClick={() => setSelectedDay(day)}
                  className={`min-h-[64px] sm:min-h-[76px] rounded-2xl border p-1.5 sm:p-2 flex flex-col items-center justify-between transition-all cursor-pointer ${
                    isSelected
                      ? 'border-hydro bg-hydro text-white shadow-[0_3px_0_#0a4250]'
                      : rec
                      ? `${STATUS_META[rec.status].badge}`
                      : 'border-border-line/70 bg-surface-soft text-ink hover:border-hydro/40'
                  }`}
                >
                  <span className="font-mono text-xs sm:text-sm font-bold">{day}</span>
                  {rec ? (
                    <span className="text-[11px] font-bold">
                      {STATUS_META[rec.status].short}
                    </span>
                  ) : (
                    <span className="text-[10px] opacity-40">·</span>
                  )}
                </button>
              );
            })}
          </div>
        </section>

        <aside className="lg:col-span-4 draft-card rounded-3xl p-5 space-y-4">
          <div className="flex items-center justify-between">
            <h3 className="text-base font-bold text-ink">Ngày {formatDateVN(selectedISO)}</h3>
            {attendance[selectedISO] && (
              <button
                onClick={clearRecord}
                className="text-xs font-bold text-brick hover:underline cursor-pointer"
              >
                Xóa ngày này
              </button>
            )}
          </div>

          <div>
            <label className="block text-xs font-semibold text-ink-muted mb-1.5">Chọn trạng thái công</label>
            <div className="grid grid-cols-2 gap-2">
              {(Object.keys(STATUS_META) as AttendanceStatus[]).map((st) => {
                const active = attendance[selectedISO]?.status === st;
                return (
                  <button
                    key={st}
                    onClick={() => saveRecord({ status: st })}
                    className={`rounded-xl border px-3 py-2 text-xs font-bold text-left transition-all cursor-pointer ${
                      active
                        ? 'bg-hydro text-white border-hydro-dark shadow-[0_2px_0_#0a4250]'
                        : 'bg-surface-soft text-ink border-border-line hover:border-hydro/40'
                    }`}
                  >
                    {STATUS_META[st].label}
                  </button>
                );
              })}
            </div>
          </div>

          <div>
            <label className="block text-xs font-semibold text-ink-muted mb-1.5">Thời tiết tại công trường</label>
            <div className="grid grid-cols-3 gap-2">
              {([
                { id: 'Nắng', icon: Sun },
                { id: 'Âm u', icon: Cloud },
                { id: 'Mưa', icon: CloudRain },
              ] as { id: WeatherType; icon: typeof Sun }[]).map((w) => {
                const active = (attendance[selectedISO]?.weather ?? selectedRecord.weather) === w.id;
                return (
                  <button
                    key={w.id}
                    onClick={() => saveRecord({ weather: w.id })}
                    className={`rounded-xl border py-2 text-xs font-bold inline-flex items-center justify-center gap-1 cursor-pointer ${
                      active
                        ? 'bg-amber-light border-amber-brass text-amber-dark'
                        : 'bg-surface-soft border-border-line text-ink-muted'
                    }`}
                  >
                    <w.icon className="w-3.5 h-3.5" />
                    <span>{w.id}</span>
                  </button>
                );
              })}
            </div>
          </div>

          <div>
            <label className="block text-xs font-semibold text-ink-muted mb-1">Công trình</label>
            <input
              type="text"
              value={selectedRecord.site}
              onChange={(e) => saveRecord({ site: e.target.value })}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm text-ink"
            />
          </div>

          <div>
            <label className="block text-xs font-semibold text-ink-muted mb-1">Ghi chú hiện trường</label>
            <textarea
              rows={3}
              value={selectedRecord.note}
              onChange={(e) => saveRecord({ note: e.target.value })}
              placeholder="Ví dụ: Đổ bê tông đoạn kênh K0+200, mưa nhẹ buổi chiều..."
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm text-ink"
            />
          </div>
        </aside>
      </div>
    </div>
  );
}
