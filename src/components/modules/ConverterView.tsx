import { useMemo, useState } from 'react';
import { ArrowRightLeft, Calculator, Copy, Ruler } from 'lucide-react';
import { formatNumberVN } from '../../lib/utils';

type UnitGroupKey = 'length' | 'area' | 'volume' | 'flow' | 'weight' | 'pressure';

interface UnitDef {
  id: string;
  label: string;
  toBase: number;
}

const UNIT_GROUPS: Record<UnitGroupKey, { label: string; units: UnitDef[] }> = {
  area: {
    label: 'Diện tích (có sào/ha)',
    units: [
      { id: 'm2', label: 'm² (mét vuông)', toBase: 1 },
      { id: 'sao_bac', label: 'Sào Bắc Bộ (360 m²)', toBase: 360 },
      { id: 'sao_trung', label: 'Sào Trung Bộ (500 m²)', toBase: 500 },
      { id: 'sao_nam', label: 'Công / Sào Nam Bộ (1.000 m²)', toBase: 1000 },
      { id: 'ha', label: 'Hecta (ha)', toBase: 10000 },
      { id: 'km2', label: 'km²', toBase: 1000000 },
    ],
  },
  length: {
    label: 'Chiều dài',
    units: [
      { id: 'mm', label: 'Milimét (mm)', toBase: 0.001 },
      { id: 'cm', label: 'Centimét (cm)', toBase: 0.01 },
      { id: 'm', label: 'Mét (m)', toBase: 1 },
      { id: 'km', label: 'Kilômét (km)', toBase: 1000 },
    ],
  },
  volume: {
    label: 'Thể tích',
    units: [
      { id: 'l', label: 'Lít (l)', toBase: 0.001 },
      { id: 'm3', label: 'Mét khối (m³)', toBase: 1 },
      { id: 'cm3', label: 'cm³', toBase: 0.000001 },
    ],
  },
  flow: {
    label: 'Lưu lượng nước',
    units: [
      { id: 'ls', label: 'Lít / giây (l/s)', toBase: 0.001 },
      { id: 'm3h', label: 'm³ / giờ (m³/h)', toBase: 1 / 3600 },
      { id: 'm3s', label: 'm³ / giây (m³/s)', toBase: 1 },
      { id: 'm3d', label: 'm³ / ngày (m³/ngày)', toBase: 1 / 86400 },
    ],
  },
  weight: {
    label: 'Khối lượng',
    units: [
      { id: 'kg', label: 'Kilôgam (kg)', toBase: 1 },
      { id: 'yen', label: 'Yến (10 kg)', toBase: 10 },
      { id: 'ta', label: 'Tạ (100 kg)', toBase: 100 },
      { id: 'tan', label: 'Tấn (1.000 kg)', toBase: 1000 },
    ],
  },
  pressure: {
    label: 'Áp suất / Cột nước',
    units: [
      { id: 'pa', label: 'Pascal (Pa)', toBase: 1 },
      { id: 'kpa', label: 'kPa', toBase: 1000 },
      { id: 'bar', label: 'Bar', toBase: 100000 },
      { id: 'mh2o', label: 'Mét cột nước (mH₂O)', toBase: 9806.65 },
    ],
  },
};

export function ConverterView({
  notify,
}: {
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}) {
  const [group, setGroup] = useState<UnitGroupKey>('area');
  const [valueStr, setValueStr] = useState('1');
  const [fromUnit, setFromUnit] = useState('ha');
  const [toUnit, setToUnit] = useState('m2');

  // Tính thể tích hình học cơ bản (chữ nhật / hình thang / ống tròn)
  const [shape, setShape] = useState<'rect' | 'trap' | 'pipe'>('trap');
  const [dimA, setDimA] = useState('1.2'); // đáy nhỏ / rộng / đường kính
  const [dimB, setDimB] = useState('2.4'); // đáy lớn (hình thang)
  const [dimH, setDimH] = useState('1.0'); // chiều cao / sâu
  const [dimL, setDimL] = useState('100'); // chiều dài tuyến

  const currentUnits = UNIT_GROUPS[group].units;

  const handleGroupChange = (next: UnitGroupKey) => {
    setGroup(next);
    const list = UNIT_GROUPS[next].units;
    setFromUnit(list[0].id);
    setToUnit(list[1]?.id ?? list[0].id);
  };

  const swapUnits = () => {
    setFromUnit(toUnit);
    setToUnit(fromUnit);
  };

  const convertedValue = useMemo(() => {
    const val = Number(valueStr.replace(',', '.'));
    if (!Number.isFinite(val)) return 0;
    const fromDef = currentUnits.find((u) => u.id === fromUnit) ?? currentUnits[0];
    const toDef = currentUnits.find((u) => u.id === toUnit) ?? currentUnits[0];
    return (val * fromDef.toBase) / toDef.toBase;
  }, [valueStr, fromUnit, toUnit, currentUnits]);

  const geomResult = useMemo(() => {
    const a = Number(dimA.replace(',', '.')) || 0;
    const b = Number(dimB.replace(',', '.')) || 0;
    const h = Number(dimH.replace(',', '.')) || 0;
    const l = Number(dimL.replace(',', '.')) || 0;

    let area = 0;
    if (shape === 'rect') area = a * h;
    if (shape === 'trap') area = ((a + b) * h) / 2;
    if (shape === 'pipe') area = Math.PI * Math.pow(a / 2, 2);

    return { area, volume: area * l };
  }, [shape, dimA, dimB, dimH, dimL]);

  const copyResult = async (text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      notify(`Đã sao chép: ${text}`, 'success');
    } catch {
      notify('Không thể sao chép tự động.', 'warning');
    }
  };

  return (
    <div className="space-y-5">
      {/* Chuyển đổi đơn vị */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-5">
        <div className="flex items-center gap-2.5">
          <span className="rounded-xl bg-hydro-light p-2 text-hydro">
            <ArrowRightLeft className="w-5 h-5" />
          </span>
          <div>
            <h2 className="text-lg font-bold text-ink">Chuyển đổi đơn vị Xây dựng & Thủy lợi</h2>
            <p className="text-xs text-ink-muted">Hỗ trợ quy đổi sào Bắc/Trung/Nam, hecta, lưu lượng nước l/s ↔ m³/h và cột nước.</p>
          </div>
        </div>

        <div className="flex flex-wrap gap-2">
          {(Object.keys(UNIT_GROUPS) as UnitGroupKey[]).map((key) => (
            <button
              key={key}
              onClick={() => handleGroupChange(key)}
              className={`rounded-xl px-3.5 py-2 text-xs sm:text-sm font-bold cursor-pointer transition-all ${
                group === key
                  ? 'bg-hydro text-white shadow-[0_2px_0_#0a4250]'
                  : 'btn-paper text-ink-muted'
              }`}
            >
              {UNIT_GROUPS[key].label}
            </button>
          ))}
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
          <div className="md:col-span-3">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Giá trị cần đổi</label>
            <input
              type="text"
              inputMode="decimal"
              value={valueStr}
              onChange={(e) => setValueStr(e.target.value)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2.5 font-mono text-base font-bold text-ink"
            />
          </div>

          <div className="md:col-span-4">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Từ đơn vị</label>
            <select
              value={fromUnit}
              onChange={(e) => setFromUnit(e.target.value)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2.5 text-sm font-semibold text-ink"
            >
              {currentUnits.map((u) => (
                <option key={u.id} value={u.id}>
                  {u.label}
                </option>
              ))}
            </select>
          </div>

          <div className="md:col-span-1 flex justify-center">
            <button
              onClick={swapUnits}
              title="Đảo chiều đơn vị"
              className="btn-paper rounded-xl p-2.5 text-hydro cursor-pointer"
            >
              <ArrowRightLeft className="w-4 h-4" />
            </button>
          </div>

          <div className="md:col-span-4">
            <label className="block text-xs font-semibold text-ink-muted mb-1">Sang đơn vị</label>
            <select
              value={toUnit}
              onChange={(e) => setToUnit(e.target.value)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2.5 text-sm font-semibold text-ink"
            >
              {currentUnits.map((u) => (
                <option key={u.id} value={u.id}>
                  {u.label}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div className="rounded-2xl border border-hydro/20 bg-hydro-light/60 p-4 sm:p-5 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <div className="text-xs font-bold uppercase tracking-wide text-hydro">Kết quả quy đổi</div>
            <div className="mt-1 font-mono text-2xl sm:text-3xl font-extrabold text-ink break-all">
              {formatNumberVN(convertedValue, 6)}{' '}
              <span className="text-base font-sans font-bold text-ink-muted">
                {currentUnits.find((u) => u.id === toUnit)?.label}
              </span>
            </div>
          </div>
          <button
            onClick={() => copyResult(formatNumberVN(convertedValue, 6))}
            className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-4 py-2.5 text-xs font-bold cursor-pointer shrink-0"
          >
            <Copy className="w-4 h-4" />
            <span>Sao chép</span>
          </button>
        </div>
      </section>

      {/* Tính nhanh mặt cắt & thể tích */}
      <section className="draft-card rounded-3xl p-5 sm:p-6 space-y-5">
        <div className="flex items-center gap-2.5">
          <span className="rounded-xl bg-amber-light p-2 text-amber-dark">
            <Ruler className="w-5 h-5" />
          </span>
          <div>
            <h2 className="text-lg font-bold text-ink">Tính nhanh diện tích mặt cắt & thể tích (m³)</h2>
            <p className="text-xs text-ink-muted">Dùng tạm để ước lượng nhanh khối lượng hố móng, kênh mương hình thang, cống tròn.</p>
          </div>
        </div>

        <div className="flex flex-wrap gap-2">
          {[
            { id: 'trap', label: 'Hình thang (Kênh mương)' },
            { id: 'rect', label: 'Hình chữ nhật (Hố móng)' },
            { id: 'pipe', label: 'Hình tròn (Ống cống)' },
          ].map((item) => (
            <button
              key={item.id}
              onClick={() => setShape(item.id as typeof shape)}
              className={`rounded-xl px-3.5 py-2 text-xs sm:text-sm font-bold cursor-pointer ${
                shape === item.id
                  ? 'bg-amber-brass text-white shadow-[0_2px_0_#9f6114]'
                  : 'btn-paper text-ink-muted'
              }`}
            >
              {item.label}
            </button>
          ))}
        </div>

        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          <div>
            <label className="block text-xs font-semibold text-ink-muted mb-1">
              {shape === 'pipe' ? 'Đường kính D (m)' : shape === 'trap' ? 'Đáy nhỏ b (m)' : 'Chiều rộng b (m)'}
            </label>
            <input
              type="text"
              inputMode="decimal"
              value={dimA}
              onChange={(e) => setDimA(e.target.value)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2 font-mono text-sm font-bold text-ink"
            />
          </div>

          {shape === 'trap' && (
            <div>
              <label className="block text-xs font-semibold text-ink-muted mb-1">Miệng / Đáy lớn B (m)</label>
              <input
                type="text"
                inputMode="decimal"
                value={dimB}
                onChange={(e) => setDimB(e.target.value)}
                className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2 font-mono text-sm font-bold text-ink"
              />
            </div>
          )}

          {shape !== 'pipe' && (
            <div>
              <label className="block text-xs font-semibold text-ink-muted mb-1">Chiều cao / sâu h (m)</label>
              <input
                type="text"
                inputMode="decimal"
                value={dimH}
                onChange={(e) => setDimH(e.target.value)}
                className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2 font-mono text-sm font-bold text-ink"
              />
            </div>
          )}

          <div>
            <label className="block text-xs font-semibold text-ink-muted mb-1">Chiều dài tuyến L (m)</label>
            <input
              type="text"
              inputMode="decimal"
              value={dimL}
              onChange={(e) => setDimL(e.target.value)}
              className="w-full rounded-xl border border-border-line bg-surface-soft px-3 py-2 font-mono text-sm font-bold text-ink"
            />
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
          <div className="rounded-2xl border border-border-line bg-surface-soft p-4">
            <div className="text-xs font-bold text-ink-muted flex items-center gap-1.5">
              <Calculator className="w-4 h-4 text-hydro" />
              <span>Diện tích mặt cắt (A)</span>
            </div>
            <div className="mt-1 font-mono text-2xl font-extrabold text-hydro">
              {formatNumberVN(geomResult.area, 3)} m²
            </div>
          </div>
          <div className="rounded-2xl border border-amber-brass/30 bg-amber-light/60 p-4">
            <div className="text-xs font-bold text-amber-dark flex items-center gap-1.5">
              <Calculator className="w-4 h-4 text-amber-brass" />
              <span>Thể tích ước tính (V = A × L)</span>
            </div>
            <div className="mt-1 font-mono text-2xl font-extrabold text-ink">
              {formatNumberVN(geomResult.volume, 3)} m³
            </div>
          </div>
        </div>
      </section>
    </div>
  );
}
