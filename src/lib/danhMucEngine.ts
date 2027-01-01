import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

export type ProjectKind = 'de' | 'diem' | 'cong' | 'de_kfv' | 'san_lap' | 'ke';

export interface ParsedWorkItem {
  code: string;
  name: string;
  unit: string;
  volume: number;
  section?: string;
}

export interface ParsedMaterialItem {
  code: string;
  name: string;
  unit: string;
  volume: number;
}

export interface ParsedDtSummary {
  software: 'eta' | 'gxd' | 'unknown';
  projectName: string;
  works: ParsedWorkItem[];
  materials: ParsedMaterialItem[];
  machines: ParsedMaterialItem[];
  skippedZeroCount: number;
}

export interface DanhMucRow {
  stt: number | '';
  tenCongViec: string;
  viTri: string;
  ngayNT: number | '';
  thangNT: number | '';
  namNT: number | '';
  ngayYC: number | '';
  thangYC: number | '';
  namYC: number | '';
  tu: string;
  den: string;
  ngayBatDau: string;
  soNgay: number | '';
  ngayKetThuc: string;
  ngayLayMauDoChat: string;
  viTriLayMauPS: string;
  viTriLayMauPD: string;
  loaiVatLieu: string;
  noiDung: string;
  // Internal metadata for Nhật ký & Lấy mẫu sync
  _startIdx?: number;
  _endIdx?: number;
  _execText?: string;
  _sampleText?: string;
  _sampleMode?: 'start' | 'end';
  _sampleIdx?: number;
  _isGroupHeader?: boolean;
}

export interface NhatKyRow {
  stt: number;
  tenCongViec: string;
  viTri: string;
  ngayNT: number;
  thangNT: number;
  namNT: number;
  ngayYC?: number | '';
  thangYC?: number | '';
  namYC?: number | '';
  tu?: string;
  den?: string;
  noiDung?: string;
  isRain: boolean;
}

export interface LayMauRow {
  stt: number;
  tenCongViec: string;
  viTri: string;
  ngayNT: number;
  thangNT: number;
  namNT: number;
  ngayYC: number | '';
  thangYC: number | '';
  namYC: number | '';
  tu: string;
  den: string;
  noiDung: string;
}

export interface GenerateConfig {
  projectKind: ProjectKind;
  projectName: string;
  locationDefault: string;
  startDate: string; // YYYY-MM-DD
  endDate: string; // YYYY-MM-DD
  rainDates: string[]; // YYYY-MM-DD[]
  earthHeightM: number; // Chiều cao đắp TB (m) cho Đê
  manualLayerCm: number; // Đầm cóc 15cm/lớp
  machineLayerCm: number; // Đầm máy 30cm/lớp
  segmentsText: string; // VD: "CN1A-CN9, CN9-CN17, CN17-CN24, CN24-CN36, CN36-CN44"
  precastBatches?: number; // Số đợt đúc cấu kiện / tấm lát mái (Cống/Đập)
  pileDrivingDays?: number; // Số đợt / ngày ép cọc đại trà (Cống/Đập)
  culvertBackfillHeightM?: number; // Chiều cao đắp mang cống (m)
}

function toNumber(v: unknown): number {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  const s = String(v ?? '').trim().replace(/\s+/g, '');
  if (!s) return 0;
  // Hỗ trợ số kiểu VN (1.234,56) hoặc chuẩn (1234.56)
  const normalized = s.includes(',') && !s.includes('.')
    ? s.replace(',', '.')
    : s.includes(',') && s.includes('.')
      ? s.replace(/\./g, '').replace(',', '.')
      : s;
  const n = Number(normalized);
  return Number.isFinite(n) ? n : 0;
}

function cleanText(v: unknown): string {
  return String(v ?? '').replace(/\s+/g, ' ').trim();
}

export function mergeParsedDtSummaries(summaries: ParsedDtSummary[]): ParsedDtSummary {
  const valid = summaries.filter((s) => s.works.length > 0);
  if (valid.length === 0) {
    return { software: 'unknown', projectName: '', works: [], materials: [], machines: [], skippedZeroCount: 0 };
  }
  if (valid.length === 1) return valid[0];

  const matMap = new Map<string, ParsedMaterialItem>();
  const macMap = new Map<string, ParsedMaterialItem>();
  const addItems = (map: Map<string, ParsedMaterialItem>, items: ParsedMaterialItem[]) => {
    for (const it of items) {
      const key = `${(it.code || '').toLowerCase()}::${it.name.toLowerCase()}::${it.unit.toLowerCase()}`;
      const existing = map.get(key);
      if (existing) {
        existing.volume = Number((existing.volume + it.volume).toFixed(4));
      } else {
        map.set(key, { ...it });
      }
    }
  };

  const works: ParsedWorkItem[] = [];
  let skippedZeroCount = 0;
  let software: ParsedDtSummary['software'] = 'unknown';
  let projectName = '';

  for (const s of valid) {
    if (software === 'unknown' && s.software !== 'unknown') software = s.software;
    if (!projectName && s.projectName) projectName = s.projectName;
    works.push(...s.works);
    skippedZeroCount += s.skippedZeroCount;
    addItems(matMap, s.materials);
    addItems(macMap, s.machines);
  }

  return {
    software,
    projectName,
    works,
    materials: Array.from(matMap.values()),
    machines: Array.from(macMap.values()),
    skippedZeroCount,
  };
}

export function parseDtWorkbook(buffer: ArrayBuffer): ParsedDtSummary {
  const wb = XLSX.read(buffer, { type: 'array' });
  const names = wb.SheetNames;

  const isEta = names.includes('Công trình') && names.includes('Tổng hợp VT');
  const isGxd = names.includes('Du toan XD') || names.includes('TH vat tu XD');

  const works: ParsedWorkItem[] = [];
  const materials: ParsedMaterialItem[] = [];
  const machines: ParsedMaterialItem[] = [];
  let projectName = '';
  let skippedZeroCount = 0;

  if (isEta) {
    // Lấy tên công trình từ Bìa hoặc Công trình
    if (wb.Sheets['Bìa']) {
      const bia = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Bìa'], { header: 1, defval: '' });
      for (const r of bia.slice(0, 25)) {
        const joined = r.map(cleanText).filter(Boolean).join(' ');
        if (/CÔNG TRÌNH:/i.test(joined)) {
          projectName = joined.replace(/^CÔNG TRÌNH:\s*/i, '').trim();
          break;
        }
      }
    }

    const ct = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Công trình'], { header: 1, defval: '' });
    if (!projectName && ct[1]) {
      projectName = cleanText(ct[1][0]);
    }
    let currentSection = '';
    for (let i = 5; i < ct.length; i++) {
      const r = ct[i] || [];
      const stt = cleanText(r[0]);
      const code = cleanText(r[4]) || cleanText(r[2]);
      const name = cleanText(r[5]);
      const unit = cleanText(r[6]);
      const kl = toNumber(r[15]);
      if (!name) continue;
      if (!unit && !stt && /^[A-ZĐ]+\//.test(name)) {
        currentSection = name;
        continue;
      }
      if (!unit && /^(I|II|III|IV|V|VI)\//.test(name)) {
        currentSection = name;
        continue;
      }
      if (/^(Tổng|Tổng cộng)/i.test(name)) continue;
      if (unit) {
        if (kl > 0) {
          works.push({ code, name, unit, volume: kl, section: currentSection });
        } else {
          skippedZeroCount++;
        }
      }
    }

    const vt = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Tổng hợp VT'], { header: 1, defval: '' });
    let vtGroup: 'vl' | 'nc' | 'may' | '' = '';
    for (const r of vt) {
      const col0 = cleanText(r[0]);
      const code = cleanText(r[1]);
      const name = cleanText(r[2]);
      const unit = cleanText(r[3]);
      const kl = toNumber(r[4]);
      if (col0 === 'I' || /^VẬT LIỆU$/i.test(name)) { vtGroup = 'vl'; continue; }
      if (col0 === 'II' || /^NHÂN CÔNG$/i.test(name)) { vtGroup = 'nc'; continue; }
      if (col0 === 'III' || /^MÁY THI CÔNG$/i.test(name)) { vtGroup = 'may'; continue; }
      if (!/^\d+$/.test(col0) || !name || name.startsWith('Tên')) continue;
      if (kl <= 0) { skippedZeroCount++; continue; }
      if (vtGroup === 'vl') materials.push({ code, name, unit, volume: kl });
      if (vtGroup === 'may') machines.push({ code, name, unit, volume: kl });
    }
  } else if (isGxd) {
    const isGxdTypeNoise = (s: string) =>
      /^(\d+\s*)?Công trình\s+(dân dụng|giao thông|thủy lợi|công nghiệp|hạ tầng|tu bổ)/i.test(s) ||
      /^Cấp công trình/i.test(s);
    if (wb.Sheets['Ts']) {
      const ts = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets['Ts'], { header: 1, defval: '' });
      let tsCongTrinh = '';
      let tsHangMuc = '';
      let tsDuAn = '';
      for (const r of ts.slice(0, 20)) {
        const label = cleanText(r[0]);
        const val = cleanText(r[1]);
        if (!val || isGxdTypeNoise(val)) continue;
        if (/^CÔNG TRÌNH:/i.test(label) && !tsCongTrinh) tsCongTrinh = val;
        else if (/^HẠNG MỤC:/i.test(label) && !tsHangMuc) tsHangMuc = val;
        else if (/^DỰ ÁN:/i.test(label) && !tsDuAn) tsDuAn = val;
      }
      projectName = tsCongTrinh || tsHangMuc || tsDuAn;
    }
    for (const sName of ['Du toan XD', 'Du toan LD']) {
      if (!wb.Sheets[sName]) continue;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sName], { header: 1, defval: '' });
      if (!projectName) {
        for (const r of rows.slice(0, 6)) {
          const cand = cleanText(r[1]) || cleanText(r[0]);
          if (cand && !isGxdTypeNoise(cand) && /^(HẠNG MỤC|CÔNG TRÌNH|DỰ ÁN):/i.test(cand)) {
            projectName = cand.replace(/^(HẠNG MỤC|CÔNG TRÌNH|DỰ ÁN):\s*/i, '').trim();
            break;
          }
        }
        if (!projectName && rows[2]) {
          const cand = cleanText(rows[2][1]) || cleanText(rows[2][0]);
          if (cand && !isGxdTypeNoise(cand)) projectName = cand;
        }
      }
      let hdrIdx = -1;
      let cStt = 0;
      let cCode = 3;
      let cName = 5;
      let cUnit = 6;
      let cVol = 7;
      for (let i = 0; i < Math.min(25, rows.length); i++) {
        const lower = (rows[i] || []).map((c) => cleanText(c).toLowerCase());
        const idxName = lower.findIndex((c) => /nội dung công việc|tên công việc|danh mục công/.test(c));
        const idxUnit = lower.findIndex((c) => /^đơn vị|^đvt/.test(c));
        const idxVol = lower.findIndex((c) => /khối lượng/.test(c));
        if (idxName >= 0 && idxUnit >= 0 && idxVol >= 0) {
          hdrIdx = i;
          const idxStt = lower.findIndex((c) => /^stt$/.test(c));
          if (idxStt >= 0) cStt = idxStt;
          const idxCode = lower.findIndex((c) => /mã hiệu/.test(c));
          if (idxCode >= 0) cCode = idxCode;
          cName = idxName;
          cUnit = idxUnit;
          cVol = idxVol;
          break;
        }
      }
      let currentSection = sName === 'Du toan LD' ? 'Lắp đặt thiết bị' : '';
      const startRow = hdrIdx >= 0 ? hdrIdx + 1 : 7;
      for (let i = startRow; i < rows.length; i++) {
        const r = rows[i] || [];
        const stt = cleanText(r[cStt]) || cleanText(r[0]) || cleanText(r[1]);
        const code =
          cleanText(r[cCode]) ||
          (cCode + 1 < cName ? cleanText(r[cCode + 1]) : '') ||
          cleanText(r[3]) ||
          cleanText(r[4]);
        const name = cleanText(r[cName]);
        const unit = cleanText(r[cUnit]);
        const kl = toNumber(r[cVol]);
        if (!name || /^\[?\d+\]?$/.test(name)) continue;
        if (!unit && !code) {
          currentSection = name;
          continue;
        }
        if (/^(Tổng|Cộng)/i.test(name)) continue;
        if (unit) {
          if (!code && !/^\d+$/.test(stt)) continue;
          if (kl > 0) {
            works.push({ code, name, unit, volume: kl, section: currentSection });
          } else {
            skippedZeroCount++;
          }
        }
      }
    }
    for (const vtName of ['TH vat tu XD', 'Gia tri vat tu XD']) {
      if (!wb.Sheets[vtName]) continue;
      const vt = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[vtName], { header: 1, defval: '' });
      for (const r of vt) {
        const stt = cleanText(r[0]) || cleanText(r[1]);
        const code = cleanText(r[2]) || cleanText(r[1]);
        const name = cleanText(r[3]) || cleanText(r[4]);
        const unit = cleanText(r[4]) || cleanText(r[5]);
        const kl = toNumber(r[5]) || toNumber(r[6]);
        if (!/^\d+$/.test(stt) || !name) continue;
        if (kl > 0) {
          if (/^M\d+/i.test(code) || /máy|ô tô|xe/i.test(name)) {
            machines.push({ code, name, unit, volume: kl });
          } else {
            materials.push({ code, name, unit, volume: kl });
          }
        } else {
          skippedZeroCount++;
        }
      }
      break;
    }
  }

  return {
    software: isEta ? 'eta' : isGxd ? 'gxd' : 'unknown',
    projectName: projectName || 'Công trình Thủy lợi',
    works,
    materials,
    machines,
    skippedZeroCount,
  };
}

function buildCalendar(startIso: string, endIso: string, rainSet: Set<string>) {
  const start = new Date(`${startIso}T00:00:00`);
  const end = new Date(`${endIso}T00:00:00`);
  const allDays: { iso: string; dt: Date; isRain: boolean }[] = [];
  const workDays: { iso: string; dt: Date }[] = [];
  if (Number.isNaN(start.getTime()) || Number.isNaN(end.getTime()) || start > end) {
    return { allDays, workDays };
  }
  const cur = new Date(start);
  while (cur <= end) {
    const y = cur.getFullYear();
    const m = String(cur.getMonth() + 1).padStart(2, '0');
    const d = String(cur.getDate()).padStart(2, '0');
    const iso = `${y}-${m}-${d}`;
    const isRain = rainSet.has(iso);
    allDays.push({ iso, dt: new Date(cur), isRain });
    if (!isRain) workDays.push({ iso, dt: new Date(cur) });
    cur.setDate(cur.getDate() + 1);
  }
  return { allDays, workDays };
}

function fmtDateVN(dt: Date): string {
  const d = String(dt.getDate()).padStart(2, '0');
  const m = String(dt.getMonth() + 1).padStart(2, '0');
  return `${d}/${m}/${dt.getFullYear()}`;
}

function hasWork(works: ParsedWorkItem[], pattern: RegExp): boolean {
  return works.some((w) => pattern.test(w.name) || pattern.test(w.code));
}

function hasMat(mats: ParsedMaterialItem[], pattern: RegExp): boolean {
  return mats.some((m) => pattern.test(m.name));
}

export function generateDanhMucAndNhatKy(
  dt: ParsedDtSummary,
  cfg: GenerateConfig
): { listBienBan: DanhMucRow[]; nhatKy: NhatKyRow[]; layMau: LayMauRow[]; workDaysCount: number; rainDaysCount: number } {
  const rainSet = new Set(cfg.rainDates);
  const { workDays } = buildCalendar(cfg.startDate, cfg.endDate, rainSet);
  if (workDays.length < 3) {
    throw new Error('Số ngày làm việc (không mưa) phải tối thiểu 3 ngày để phân bổ danh mục.');
  }

  const maxW = workDays.length - 1;
  const atRatio = (r: number) => Math.min(maxW, Math.max(0, Math.round(r * maxW)));

  const templates: {
    ten: string;
    viTri: string;
    rStart: number;
    rEnd: number;
    hasSample?: boolean;
    sampleText?: string;
    sampleMode?: 'start' | 'end';
    loaiVatLieu?: string;
    noiDung: string;
    execText: string;
    tu?: string;
    den?: string;
    subLayers?: { segment: string; layers: number; rStart: number; rEnd: number }[];
  }[] = [];

  const locMain = cfg.locationDefault.trim() || 'Tại công trình';
  const machinesSummary = dt.machines.length
    ? dt.machines.slice(0, 12).map((m) => `${m.name}: 01`).join('; ')
    : 'Máy đào, ô tô tự đổ, máy đầm, máy trộn bê tông và các thiết bị cần thiết khác';

  if (cfg.projectKind === 'diem') {
    // FORM ĐIẾM / NHÀ (12 CỘT CHUẨN MẪU 1, 4, 5)
    templates.push({
      ten: 'Giao vị trí công trình',
      viTri: 'Tại công trình',
      rStart: 0,
      rEnd: 0,
      noiDung: 'Bàn giao mặt bằng, tim mốc công trình phù hợp yêu cầu thiết kế.',
      execText: 'Giao vị trí công trình. Vận chuyển máy móc, thiết bị, vật liệu về công trường.',
    });
    templates.push({
      ten: 'Nghiệm thu máy, thiết bị phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.02,
      rEnd: 0.04,
      noiDung: `Máy, thiết bị đưa đến công trình phù hợp yêu cầu thiết kế (${machinesSummary}).`,
      execText: 'Tập kết và kiểm tra máy móc, thiết bị phục vụ thi công.',
    });
    templates.push({
      ten: 'Nghiệm thu lán trại phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.04,
      rEnd: 0.06,
      noiDung: 'Lán trại được xây dựng chắc chắn, gọn gàng, phục vụ tốt quá trình thi công.',
      execText: 'Làm lán trại phục vụ thi công.',
    });
    if (hasWork(dt.works, /phá dỡ|tháo dỡ/i)) {
      templates.push({
        ten: 'Nghiệm thu phá dỡ công trình cũ, vận chuyển phế thải ra bãi đổ',
        viTri: 'Tại công trình',
        rStart: 0.06,
        rEnd: 0.1,
        noiDung: 'Công trình cũ được phá dỡ, vận chuyển phế thải ra bãi đổ phù hợp thiết kế.',
        execText: 'Phá dỡ công trình cũ và vận chuyển phế thải ra bãi đổ.',
      });
    }
    const vlList = dt.materials.slice(0, 10).map((m) => m.name).join(', ') || 'Xi măng, cát, đá, gạch, thép';
    templates.push({
      ten: 'Nghiệm thu đất đắp & thép xây dựng (fi6..fi18) trước khi đưa vào sử dụng',
      viTri: 'Tại công trình',
      rStart: 0.06,
      rEnd: 0.09,
      sampleText: 'Lấy mẫu đất đắp & thép xây dựng đầu vào',
      sampleMode: 'start',
      noiDung: 'Đất đắp và cốt thép đưa về công trình có đầy đủ chứng chỉ chất lượng, phù hợp thiết kế.',
      execText: 'Vận chuyển, tập kết đất đắp và thép xây dựng về công trường.',
    });
    templates.push({
      ten: `Nghiệm thu vật liệu đầu vào (${vlList}) trước khi đưa vào sử dụng`,
      viTri: 'Tại công trình',
      rStart: 0.09,
      rEnd: 0.12,
      noiDung: 'Vật liệu xây dựng đưa về công trình có đầy đủ chứng chỉ, phù hợp đồ án thiết kế thi công.',
      execText: 'Tập kết xi măng, cát, đá, gạch và vật tư hoàn thiện về công trường.',
    });
    if (hasWork(dt.works, /đào móng|đào đất/i)) {
      templates.push({
        ten: 'Nghiệm thu hố móng điếm canh đê sau khi đào',
        viTri: locMain,
        rStart: 0.12,
        rEnd: 0.16,
        noiDung: 'Hố móng đào đúng cao độ, kích thước hình học theo thiết kế.',
        execText: 'Đào đất móng công trình.',
      });
    }
    if (hasWork(dt.works, /bê tông lót/i)) {
      templates.push({
        ten: 'Nghiệm thu bê tông lót móng',
        viTri: locMain,
        rStart: 0.16,
        rEnd: 0.19,
        sampleText: 'Lấy mẫu bê tông lót móng',
        noiDung: 'Bê tông lót móng đổ đúng mác, chiều dày và cao độ thiết kế.',
        execText: 'Đổ bê tông lót móng.',
      });
    }
    if (hasWork(dt.works, /ván khuôn.*móng|cốt thép.*móng|bê tông móng|cổ móng/i)) {
      templates.push({
        ten: 'Nghiệm thu ván khuôn + cốt thép móng & cổ móng điếm',
        viTri: locMain,
        rStart: 0.19,
        rEnd: 0.24,
        noiDung: 'Ván khuôn kín khít, cốt thép móng & cổ móng đúng chủng loại, khoảng cách thiết kế.',
        execText: 'Lắp dựng ván khuôn + gia công lắp dựng cốt thép móng, cổ móng.',
      });
      templates.push({
        ten: 'Nghiệm thu bê tông móng & cổ móng điếm',
        viTri: locMain,
        rStart: 0.24,
        rEnd: 0.27,
        sampleText: 'Lấy mẫu bê tông móng & cổ móng điếm',
        noiDung: 'Đổ, đầm và bảo dưỡng bê tông móng, cổ móng đúng quy trình kỹ thuật.',
        execText: 'Đổ bê tông móng, cổ móng điếm.',
      });
      templates.push({
        ten: 'Nghiệm thu ván khuôn + cốt thép giằng móng điếm',
        viTri: locMain,
        rStart: 0.27,
        rEnd: 0.31,
        noiDung: 'Ván khuôn và cốt thép giằng móng đúng kích thước, cao độ thiết kế.',
        execText: 'Lắp dựng ván khuôn + cốt thép giằng móng.',
      });
      templates.push({
        ten: 'Nghiệm thu bê tông giằng móng điếm',
        viTri: locMain,
        rStart: 0.31,
        rEnd: 0.34,
        sampleText: 'Lấy mẫu bê tông giằng móng điếm',
        noiDung: 'Bê tông giằng móng đạt cường độ, độ sụt và bảo dưỡng đúng quy định.',
        execText: 'Đổ bê tông giằng móng điếm.',
      });
    }
    if (hasWork(dt.works, /xây móng|xây tường|xây gạch/i)) {
      templates.push({
        ten: 'Nghiệm thu xây móng gạch điếm canh đê',
        viTri: locMain,
        rStart: 0.34,
        rEnd: 0.39,
        sampleText: 'Lấy mẫu vữa xây móng điếm',
        noiDung: 'Khối xây móng thẳng, phẳng, mạch vữa no đều đúng mác thiết kế.',
        execText: 'Xây móng gạch điếm canh đê.',
      });
    }
    if (hasWork(dt.works, /cát|đắp đất.*nền|nền nhà/i)) {
      templates.push({
        ten: 'Nghiệm thu đắp cát/đất nền nhà điếm đạt độ chặt thiết kế',
        viTri: locMain,
        rStart: 0.39,
        rEnd: 0.43,
        sampleText: 'Lấy mẫu cát nền nhà điếm',
        noiDung: 'Đắp cát/đất nền từng lớp, tưới nước đầm chặt đạt cao độ thiết kế.',
        execText: 'Đắp cát/đất nền nhà điếm.',
      });
    }
    if (hasWork(dt.works, /cột|dầm|sàn mái|lăng tô/i)) {
      templates.push({
        ten: 'Nghiệm thu ván khuôn + cốt thép cột nhà điếm',
        viTri: locMain,
        rStart: 0.43,
        rEnd: 0.48,
        noiDung: 'Ván khuôn, cốt thép cột thẳng đứng, đúng tim trục và kích thước thiết kế.',
        execText: 'Lắp dựng ván khuôn + cốt thép cột nhà điếm.',
      });
      templates.push({
        ten: 'Nghiệm thu bê tông cột nhà điếm',
        viTri: locMain,
        rStart: 0.48,
        rEnd: 0.51,
        sampleText: 'Lấy mẫu bê tông cột nhà điếm',
        noiDung: 'Bê tông cột đầm chắc, không rỗ, đúng mác thiết kế.',
        execText: 'Đổ bê tông cột nhà điếm.',
      });
      if (hasWork(dt.works, /xây tường|xây gạch/i)) {
        templates.push({
          ten: 'Nghiệm thu xây tường thân nhà điếm canh đê',
          viTri: locMain,
          rStart: 0.51,
          rEnd: 0.57,
          sampleText: 'Lấy mẫu vữa xây tường điếm',
          noiDung: 'Tường xây thẳng hàng, đúng chiều dày, mạch vữa đầy đặn.',
          execText: 'Xây tường thân nhà điếm.',
        });
      }
      templates.push({
        ten: 'Nghiệm thu ván khuôn + cốt thép giằng tường, dầm & sàn mái điếm',
        viTri: locMain,
        rStart: 0.57,
        rEnd: 0.63,
        noiDung: 'Ván khuôn, cốt thép giằng tường, dầm và sàn mái đúng kích thước thiết kế.',
        execText: 'Lắp dựng ván khuôn + cốt thép giằng tường, dầm, sàn mái.',
      });
      templates.push({
        ten: 'Nghiệm thu bê tông giằng tường, dầm & sàn mái điếm',
        viTri: locMain,
        rStart: 0.63,
        rEnd: 0.67,
        sampleText: 'Lấy mẫu bê tông dầm, sàn mái điếm canh đê',
        noiDung: 'Bê tông dầm, sàn mái đạt cường độ, độ sụt và bảo dưỡng đúng quy định.',
        execText: 'Đổ bê tông giằng tường, dầm, sàn mái điếm.',
      });
      templates.push({
        ten: 'Nghiệm thu xây tường thu hồi, vỉ ruồi & đổ BT giằng thu hồi mái',
        viTri: locMain,
        rStart: 0.67,
        rEnd: 0.72,
        sampleText: 'Lấy mẫu bê tông giằng tường thu hồi mái nhà',
        noiDung: 'Tường thu hồi và giằng mái thi công đúng độ dốc, kích thước thiết kế.',
        execText: 'Xây tường thu hồi mái và đổ bê tông giằng thu hồi.',
      });
    }
    if (hasWork(dt.works, /trát|láng|lát|ốp/i)) {
      templates.push({
        ten: 'Nghiệm thu trát tường trong nhà điếm',
        viTri: locMain,
        rStart: 0.72,
        rEnd: 0.76,
        noiDung: 'Mặt trát tường trong phẳng mịn, không bong rộp, vuông góc cạnh.',
        execText: 'Trát tường trong nhà điếm.',
      });
      templates.push({
        ten: 'Nghiệm thu trát tường ngoài điếm canh đê',
        viTri: locMain,
        rStart: 0.76,
        rEnd: 0.8,
        sampleText: 'Lấy mẫu vữa trát tường ngoài điếm canh đê',
        noiDung: 'Mặt trát tường ngoài phẳng đều, chống thấm tốt, đúng mác vữa.',
        execText: 'Trát tường ngoài điếm canh đê.',
      });
      templates.push({
        ten: 'Nghiệm thu đổ BT nền, láng nền & ốp lát gạch hoàn thiện',
        viTri: locMain,
        rStart: 0.8,
        rEnd: 0.85,
        sampleText: 'Lấy mẫu bê tông nền nhà điếm',
        noiDung: 'Nền nhà láng phẳng, gạch ốp lát thẳng mạch, đúng độ dốc thoát nước.',
        execText: 'Đổ bê tông nền, láng nền và ốp lát gạch hoàn thiện.',
      });
    }
    if (hasWork(dt.works, /mái tôn|xà gồ|chống sét|điện|nước|cửa|sơn/i)) {
      templates.push({
        ten: 'Nghiệm thu lắp đặt xà gồ, lợp mái tôn & hệ thống chống sét',
        viTri: locMain,
        rStart: 0.83,
        rEnd: 0.88,
        noiDung: 'Hệ xà gồ, mái tôn liên kết chắc chắn, kín dột; kim chống sét đạt điện trở nối đất.',
        execText: 'Lắp đặt xà gồ, lợp mái tôn và thi công hệ thống chống sét.',
      });
      templates.push({
        ten: 'Nghiệm thu lắp đặt hệ thống điện, cấp thoát nước & cửa đi, cửa sổ',
        viTri: locMain,
        rStart: 0.88,
        rEnd: 0.92,
        noiDung: 'Hệ thống điện nước vận hành an toàn; cửa đóng mở êm khít, đúng chủng loại.',
        execText: 'Lắp đặt thiết bị điện nước và lắp dựng hệ thống cửa.',
      });
      templates.push({
        ten: 'Nghiệm thu sơn bả hoàn thiện trong & ngoài nhà điếm',
        viTri: locMain,
        rStart: 0.92,
        rEnd: 0.95,
        noiDung: 'Bề mặt sơn bả đều màu, mịn đẹp, đúng màu sắc thiết kế.',
        execText: 'Bả matit và sơn hoàn thiện trong, ngoài nhà điếm.',
      });
    }
    if (hasWork(dt.works, /đá dăm|cấp phối/i)) {
      templates.push({
        ten: 'Nghiệm thu rải đá dăm lót mái kè & sân nền điếm canh đê',
        viTri: locMain,
        rStart: 0.91,
        rEnd: 0.94,
        noiDung: 'Đá dăm lót rải đều, đúng chiều dày và độ chặt thiết kế.',
        execText: 'Rải đá dăm lót mái kè và sân nền điếm canh đê.',
      });
    }
    if (hasWork(dt.works, /kè đá|đá hộc|bệ/i)) {
      templates.push({
        ten: 'Nghiệm thu xây đá hộc mái kè phía sau điếm & bệ để vật tư',
        viTri: locMain,
        rStart: 0.93,
        rEnd: 0.97,
        sampleText: 'Lấy mẫu vữa xây mái đá kè & bê tông bệ để vật tư',
        noiDung: 'Kè đá phía sau và bệ để vật tư xây/đổ đúng kích thước, chắc chắn.',
        execText: 'Xây đá hộc mái kè phía sau điếm và đổ bê tông bệ để vật tư.',
      });
    }
    templates.push({
      ten: 'Nghiệm thu thu dọn vệ sinh, hoàn trả mặt bằng & bàn giao công trình',
      viTri: 'Tại công trình',
      rStart: 0.96,
      rEnd: 1,
      noiDung: 'Công trình hoàn thành sạch sẽ, đủ điều kiện nghiệm thu bàn giao đưa vào sử dụng.',
      execText: 'Thu dọn vệ sinh, hoàn trả mặt bằng và nghiệm thu bàn giao công trình.',
    });
  } else if (cfg.projectKind === 'cong') {
    // FORM CỐNG / ĐẬP (11 CỘT CHUẨN MẪU 7, 8, 9)
    templates.push({
      ten: 'Giao vị trí công trình',
      viTri: locMain,
      rStart: 0,
      rEnd: 0,
      noiDung: 'Bàn giao mặt bằng, tim mốc công trình phù hợp yêu cầu của đồ án thiết kế thi công.',
      execText: 'Giao vị trí công trình. Vận chuyển máy móc, thiết bị, vật liệu về công trường.',
    });
    templates.push({
      ten: 'Nghiệm thu máy móc, thiết bị trước khi đưa vào sử dụng',
      viTri: 'Tại công trình',
      rStart: 0.02,
      rEnd: 0.03,
      noiDung: `Máy móc, thiết bị đưa đến công trình phù hợp yêu cầu thiết kế (${machinesSummary}).`,
      execText: 'Tập kết và kiểm tra máy móc, thiết bị phục vụ thi công.',
    });
    templates.push({
      ten: 'Nghiệm thu hệ thống an toàn giao thông & lán trại phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.03,
      rEnd: 0.05,
      noiDung: 'Hệ thống biển báo ATGT và lán trại thi công được lắp đặt chắc chắn, đảm bảo an toàn.',
      execText: 'Lắp đặt hệ thống an toàn giao thông và làm lán trại phục vụ thi công.',
    });

    const vlCong = dt.materials.slice(0, 12).map((m) => m.name).join(', ') || 'Xi măng, cát vàng, đá 1x2, đá hộc, thép, đất đắp';
    templates.push({
      ten: `Nghiệm thu vật liệu đầu vào (${vlCong}) trước khi đưa vào sử dụng`,
      viTri: 'Tại công trình',
      rStart: 0.05,
      rEnd: 0.09,
      sampleText: 'Lấy mẫu đất đắp & vật liệu xây dựng đầu vào tại công trình',
      sampleMode: 'start',
      noiDung: 'Vật liệu đưa về công trình có đầy đủ chứng chỉ chất lượng, đúng chủng loại thiết kế.',
      execText: 'Vận chuyển, tập kết vật liệu xây dựng về công trường.',
    });

    if (hasWork(dt.works, /khớp nối|PVC/i) || hasMat(dt.materials, /khớp nối|PVC/i)) {
      templates.push({
        ten: 'Nghiệm thu Khớp nối nhựa PVC trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.08,
        rEnd: 0.1,
        noiDung: 'Khớp nối nhựa PVC đảm bảo kích thước, chất lượng theo thiết kế được duyệt.',
        execText: 'Tập kết và kiểm tra khớp nối nhựa PVC.',
      });
    }

    const nBatches = Math.max(1, Math.min(15, Math.round(cfg.precastBatches ?? 4)));
    const nPileDays = Math.max(1, Math.min(15, Math.round(cfg.pileDrivingDays ?? 3)));
    const hMangCong = Math.max(0.5, cfg.culvertBackfillHeightM ?? 3.0);

    if (hasWork(dt.works, /bãi đúc|tấm lát|cấu kiện/i)) {
      templates.push({
        ten: 'Nghiệm thu đắp cát/đất và láng nền bãi đúc cấu kiện',
        viTri: 'Tại bãi đúc',
        rStart: 0.08,
        rEnd: 0.11,
        noiDung: 'Mặt bằng bãi đúc bằng phẳng, sạch sẽ, đảm bảo điều kiện đúc cấu kiện và cọc.',
        execText: 'Đắp cát lót và láng nền bãi đúc cấu kiện.',
      });
      for (let b = 1; b <= nBatches; b++) {
        const bSpan = 0.08 / nBatches;
        const bStart = 0.11 + (b - 1) * bSpan;
        templates.push({
          ten: `Nghiệm thu ván khuôn, cốt thép & đổ bê tông cấu kiện / tấm lát mái (Đợt ${b}/${nBatches})`,
          viTri: 'Tại bãi đúc',
          rStart: bStart,
          rEnd: bStart + bSpan * 0.9,
          sampleText: `Lấy mẫu bê tông tấm lát mái / cấu kiện đúc sẵn (Đợt ${b})`,
          noiDung: `Cấu kiện đúc sẵn đợt ${b} đảm bảo kích thước hình học, mác bê tông và bảo dưỡng theo thiết kế.`,
          execText: `Lắp dựng ván khuôn, cốt thép và đổ bê tông cấu kiện đúc sẵn đợt ${b}/${nBatches}.`,
        });
      }
    }

    if (hasWork(dt.works, /cừ|larsen|lasen|đê quây|đập tạm/i)) {
      templates.push({
        ten: 'Nghiệm thu đóng cọc cừ thép Larsen, gông cừ I160 & đắp đê quây phía biển',
        viTri: 'Phía biển',
        rStart: 0.1,
        rEnd: 0.14,
        noiDung: 'Cọc cừ phía biển đóng đúng cao độ, gông cừ chắc chắn; đê quây đắp ổn định chống thấm.',
        execText: 'Đóng cọc cừ thép Larsen, gông cừ I160 và đắp đê quây phía biển.',
      });
      templates.push({
        ten: 'Nghiệm thu đóng cọc cừ thép Larsen, gông cừ I160 & đắp đê quây phía đồng',
        viTri: 'Phía đồng',
        rStart: 0.14,
        rEnd: 0.18,
        noiDung: 'Cọc cừ phía đồng đóng đúng cao độ, gông cừ chắc chắn; đê quây đắp ổn định chống thấm.',
        execText: 'Đóng cọc cừ thép Larsen, gông cừ I160 và đắp đê quây phía đồng.',
      });
    }

    if (hasWork(dt.works, /phá dỡ|tháo dỡ/i)) {
      templates.push({
        ten: 'Nghiệm thu bơm hút nước hố móng, phá dỡ kết cấu cũ & vận chuyển phế thải ra bãi đổ',
        viTri: locMain,
        rStart: 0.17,
        rEnd: 0.22,
        noiDung: 'Kết cấu cũ đã được phá dỡ, vận chuyển ra bãi đổ đúng quy định.',
        execText: 'Bơm hút nước hố móng, phá dỡ kết cấu cũ và vận chuyển phế thải ra bãi đổ.',
      });
    }

    templates.push({
      ten: 'Nghiệm thu đào đất hố móng công trình đến cao trình thiết kế',
      viTri: 'Hố móng cống',
      rStart: 0.21,
      rEnd: 0.26,
      noiDung: 'Hố móng đào đúng cao độ, kích thước, mái dốc và thoát nước hố móng đảm bảo kỹ thuật.',
      execText: 'Đào đất hố móng công trình và bơm tiêu nước hố móng.',
    });

    if (hasWork(dt.works, /ép cọc|cọc btct|cọc bê tông|cọc dẫn/i)) {
      templates.push({
        ten: 'Nghiệm thu đúc cọc BTCT thí nghiệm & làm sàn đạo chuẩn bị ép cọc',
        viTri: 'Bãi đúc & Hố móng',
        rStart: 0.25,
        rEnd: 0.29,
        sampleText: 'Lấy mẫu bê tông cọc thí nghiệm xử lý nền',
        noiDung: 'Cọc BTCT thí nghiệm đạt cường độ; sàn đạo chắc chắn đủ điều kiện ép cọc.',
        execText: 'Đúc cọc BTCT thí nghiệm và làm sàn đạo ép cọc.',
      });
      templates.push({
        ten: 'Nghiệm thu ép cọc BTCT thí nghiệm & thử tải nén tĩnh',
        viTri: 'Hố móng cống',
        rStart: 0.29,
        rEnd: 0.33,
        noiDung: 'Kết quả ép thử và nén tĩnh cọc thí nghiệm đạt tải trọng thiết kế.',
        execText: 'Ép cọc thí nghiệm và theo dõi thử tải nén tĩnh cọc.',
      });
      for (let p = 1; p <= nPileDays; p++) {
        const pSpan = 0.09 / nPileDays;
        const pStart = 0.33 + (p - 1) * pSpan;
        templates.push({
          ten: `Nghiệm thu đúc & ép cọc BTCT đại trà xử lý nền (Đợt ${p}/${nPileDays})`,
          viTri: 'Hố móng cống',
          rStart: pStart,
          rEnd: pStart + pSpan * 0.9,
          sampleText: `Lấy mẫu bê tông cọc BTCT đại trà (Đợt ${p})`,
          noiDung: `Cọc đại trà đợt ${p} ép đúng tim, đủ lực ép và độ sâu thiết kế.`,
          execText: `Ép cọc BTCT đại trà xử lý nền đợt ${p}/${nPileDays}.`,
        });
      }
      templates.push({
        ten: 'Nghiệm thu đập đầu cọc BTCT & đệm cát đầu cọc xử lý nền móng',
        viTri: 'Hố móng cống',
        rStart: 0.41,
        rEnd: 0.43,
        noiDung: 'Đầu cọc đập đúng cao trình thiết kế, thép chờ sạch sẽ, đệm cát đầm chặt.',
        execText: 'Đập đầu cọc BTCT và đệm cát đầu cọc.',
      });
    } else if (hasWork(dt.works, /cọc tre/i) || hasMat(dt.materials, /cọc tre/i)) {
      templates.push({
        ten: 'Nghiệm thu đóng cọc tre xử lý nền móng (thân cống, tường cánh, kênh nối tiếp)',
        viTri: 'Móng công trình',
        rStart: 0.27,
        rEnd: 0.35,
        noiDung: 'Cọc tre đóng đúng mật độ, chiều dài và vị trí thiết kế.',
        execText: 'Đóng cọc tre xử lý nền móng.',
      });
      templates.push({
        ten: 'Nghiệm thu đào bùn & đệm cát đầu cọc tre',
        viTri: 'Móng công trình',
        rStart: 0.35,
        rEnd: 0.39,
        noiDung: 'Đào bùn và đệm cát đầu cọc đạt cao độ, độ chặt yêu cầu thiết kế.',
        execText: 'Đào bùn và đệm cát đầu cọc tre.',
      });
    }

    templates.push({
      ten: 'Nghiệm thu bê tông lót móng (thân cống chính & tường cánh thượng hạ lưu)',
      viTri: 'Móng công trình',
      rStart: 0.42,
      rEnd: 0.46,
      sampleText: 'Lấy mẫu bê tông lót móng công trình',
      noiDung: 'Bê tông lót đổ đúng mác, chiều dày và cao độ thiết kế.',
      execText: 'Đổ bê tông lót móng thân cống chính và tường cánh.',
    });
    templates.push({
      ten: 'Nghiệm thu cốp pha, cốt thép bản đáy móng (lắp đặt thép chờ & khớp nối PVC)',
      viTri: 'Thân cống & tường cánh',
      rStart: 0.46,
      rEnd: 0.52,
      noiDung: 'Ván khuôn kín khít, cốt thép và khớp nối PVC lắp đặt đúng vị trí thiết kế.',
      execText: 'Lắp dựng cốp pha, gia công lắp đặt cốt thép bản đáy và khớp nối PVC.',
    });
    templates.push({
      ten: 'Nghiệm thu bê tông bản đáy móng chính công trình',
      viTri: 'Thân cống & tường cánh',
      rStart: 0.52,
      rEnd: 0.56,
      sampleText: 'Lấy mẫu bê tông bản đáy móng chính',
      noiDung: 'Đổ, đầm và bảo dưỡng bê tông bản đáy đạt mác thiết kế.',
      execText: 'Đổ bê tông bản đáy móng chính.',
    });
    templates.push({
      ten: 'Nghiệm thu cốp pha, cốt thép tường thân, trụ pin & tường cánh thượng hạ lưu',
      viTri: 'Thân cống & tường cánh',
      rStart: 0.56,
      rEnd: 0.63,
      noiDung: 'Ván khuôn và cốt thép tường thân, trụ pin, tường cánh đúng kích thước thiết kế.',
      execText: 'Lắp dựng cốp pha, cốt thép tường thân, trụ pin và tường cánh.',
    });
    templates.push({
      ten: 'Nghiệm thu bê tông tường thân, trụ pin & tường cánh thượng hạ lưu',
      viTri: 'Thân cống & tường cánh',
      rStart: 0.63,
      rEnd: 0.67,
      sampleText: 'Lấy mẫu bê tông tường thân, trụ pin & tường cánh',
      noiDung: 'Bê tông tường thân, trụ pin và tường cánh đảm bảo chất lượng thiết kế.',
      execText: 'Đổ bê tông tường thân, trụ pin và tường cánh.',
    });
    templates.push({
      ten: 'Nghiệm thu cốp pha, cốt thép trần cống, dầm cầu, đan cầu & cột thủy chí / hầm chứa phai',
      viTri: 'Cầu công tác & dàn van',
      rStart: 0.67,
      rEnd: 0.72,
      noiDung: 'Ván khuôn, cốt thép trần cống, dầm cầu, đan cầu đúng cao độ và kích thước thiết kế.',
      execText: 'Lắp dựng cốp pha, cốt thép trần cống, dầm cầu, đan cầu, cột thủy chí.',
    });
    templates.push({
      ten: 'Nghiệm thu bê tông trần cống, dầm cầu, đan cầu & cột thủy chí / hầm chứa phai',
      viTri: 'Cầu công tác & dàn van',
      rStart: 0.72,
      rEnd: 0.76,
      sampleText: 'Lấy mẫu bê tông trần cống, dầm cầu, đan cầu & sàn công tác',
      noiDung: 'Bê tông trần cống, cầu công tác và sàn dàn van đạt mác thiết kế.',
      execText: 'Đổ bê tông trần cống, dầm cầu, đan cầu và sàn công tác.',
    });

    if (hasWork(dt.works, /cánh van|hèm phai|khe phai|phai dự phòng|dàn van/i)) {
      templates.push({
        ten: 'Nghiệm thu sản xuất & lắp đặt cánh van, hèm phai, phai dự phòng',
        viTri: 'Dàn van cống',
        rStart: 0.75,
        rEnd: 0.8,
        noiDung: 'Cánh van, hèm phai chế tạo đúng kích thước, gioăng cao su kín nước đạt yêu cầu.',
        execText: 'Sản xuất và lắp đặt cánh van, hèm phai, phai dự phòng.',
      });
    }
    if (hasWork(dt.works, /máy đóng mở|vít me|vít nâng|pa lăng|tời|cơ khí/i)) {
      templates.push({
        ten: 'Nghiệm thu lắp đặt máy đóng mở & thử nghiệm vận hành cơ khí thủy công',
        viTri: 'Dàn van cống',
        rStart: 0.8,
        rEnd: 0.84,
        noiDung: 'Máy đóng mở lắp đặt chắc chắn; thử vận hành đóng mở trơn tru, kín nước.',
        execText: 'Lắp đặt máy đóng mở và thử vận hành thiết bị cơ khí thủy công.',
      });
    }
    if (hasWork(dt.works, /lan can/i)) {
      templates.push({
        ten: 'Nghiệm thu sản xuất & lắp đặt lan can cầu công tác',
        viTri: 'Cầu công tác',
        rStart: 0.8,
        rEnd: 0.84,
        noiDung: 'Lan can cầu công tác gia công lắp đặt chắc chắn, đúng kích thước và sơn bảo vệ.',
        execText: 'Gia công, lắp đặt và sơn lan can cầu công tác.',
      });
    }

    if (hasWork(dt.works, /đắp đất/i)) {
      const nBackfillBatches = Math.max(2, Math.min(8, Math.ceil((hMangCong * 100) / Math.max(15, cfg.machineLayerCm * 2))));
      for (let k = 1; k <= nBackfillBatches; k++) {
        const kSpan = 0.08 / nBackfillBatches;
        const kStart = 0.82 + (k - 1) * kSpan;
        templates.push({
          ten: `Nghiệm thu đắp đất mang cống, mang tường cánh đạt độ chặt thiết kế (Đợt ${k}/${nBackfillBatches})`,
          viTri: 'Mang cống hai bên',
          rStart: kStart,
          rEnd: kStart + kSpan * 0.9,
          hasSample: true,
          sampleText: `Lấy mẫu kiểm tra độ chặt đất đắp mang cống (Đợt ${k}/${nBackfillBatches})`,
          noiDung: `Đắp đất mang cống đợt ${k} từng lớp, đầm nén đạt độ chặt thiết kế.`,
          execText: `Đắp đất mang cống, mang tường cánh đợt ${k}/${nBackfillBatches}.`,
        });
      }
    }

    if (hasWork(dt.works, /đá hộc|tấm lát|vải địa|kênh nối tiếp/i)) {
      templates.push({
        ten: 'Nghiệm thu trải vải địa kỹ thuật, rải đá dăm & xếp đá hộc kênh nối tiếp thượng hạ lưu',
        viTri: 'Kênh nối tiếp thượng hạ lưu',
        rStart: 0.88,
        rEnd: 0.92,
        noiDung: 'Vải địa kỹ thuật, lớp lọc đá dăm và đá hộc thi công đúng kích thước, cao độ thiết kế.',
        execText: 'Trải vải địa kỹ thuật, rải đá dăm và xếp đá hộc kênh nối tiếp.',
      });
      templates.push({
        ten: 'Nghiệm thu lát tấm bê tông mái kênh, đường bờ kênh & gờ chắn bánh',
        viTri: 'Kênh nối tiếp & mặt đê',
        rStart: 0.91,
        rEnd: 0.95,
        sampleText: 'Lấy mẫu bê tông mái kênh, đường bờ kênh & gờ chắn bánh',
        noiDung: 'Tấm lát mái, đường bờ kênh và gờ chắn bánh đảm bảo mỹ quan và chất lượng thiết kế.',
        execText: 'Lát tấm bê tông mái kênh, đổ bê tông đường bờ kênh và gờ chắn bánh.',
      });
    }

    if (hasWork(dt.works, /cừ|đê quây|đập tạm/i)) {
      templates.push({
        ten: 'Nghiệm thu phá dỡ đê quây (đập tạm), nhổ cừ Larsen & thanh thải dòng chảy',
        viTri: 'Phía đồng & phía biển',
        rStart: 0.94,
        rEnd: 0.98,
        noiDung: 'Đê quây và cừ thép đã thu dọn sạch sẽ, khơi thông dòng chảy thượng hạ lưu.',
        execText: 'Phá dỡ đê quây, nhổ cừ Larsen và thanh thải dòng chảy.',
      });
    }
    if (hasWork(dt.works, /sơn\s*(tường|cửa|nước|bả|dầu)|quét\s*vôi/i)) {
      templates.push({
        ten: 'Nghiệm thu sơn tường, kết cấu & hoàn thiện công trình',
        viTri: 'Thân cống & nhà quản lý',
        rStart: 0.92,
        rEnd: 0.96,
        noiDung: 'Bề mặt sơn đều màu, bám dính tốt, đúng chủng loại thiết kế.',
        execText: 'Sơn tường và hoàn thiện bề mặt kết cấu công trình.',
      });
    }
    if (hasWork(dt.works, /láng\s*(mặt đường\s*)?nhựa|tưới\s*nhựa|bê tông nhựa|btnc/i)) {
      templates.push({
        ten: 'Nghiệm thu tưới nhựa & láng nhựa mặt đường qua cống',
        viTri: 'Mặt đường qua cống',
        rStart: 0.93,
        rEnd: 0.97,
        noiDung: 'Mặt đường láng nhựa đúng hàm lượng nhựa, đá dăm, phẳng đều và êm thuận.',
        execText: 'Tưới nhựa và láng nhựa mặt đường qua cống.',
      });
    }

    templates.push({
      ten: 'Nghiệm thu hoàn thiện, thu dọn vệ sinh & bàn giao công trình đưa vào sử dụng',
      viTri: 'Tại công trình',
      rStart: 0.98,
      rEnd: 1,
      noiDung: 'Công trình hoàn thành đúng hồ sơ thiết kế, đủ điều kiện nghiệm thu bàn giao đưa vào sử dụng.',
      execText: 'Thu dọn vệ sinh, hoàn trả mặt bằng và nghiệm thu bàn giao công trình.',
    });
  } else if (cfg.projectKind === 'de_kfv') {
    // FORM ĐÊ KFV / NÂNG CẤP ĐÊ & GIA CỐ MÁI (12 CỘT LIST, 5 CỘT NHẬT KÝ & MẪU - CHUẨN MẪU 10 ĐÊ KFV)
    const segsKfv = cfg.segmentsText
      .split(/[,;\n]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    const effectiveSegs = segsKfv.length > 0 ? segsKfv : [locMain];

    templates.push({
      ten: 'Giao vị trí công trình',
      viTri: 'Tại công trình',
      rStart: 0,
      rEnd: 0,
      noiDung: 'Bàn giao mặt bằng, tim tuyến, cọc mốc công trình phù hợp yêu cầu của đồ án thiết kế thi công.',
      execText: 'Giao vị trí công trình. Vận chuyển máy móc, vật liệu tập kết về công trình.',
    });
    templates.push({
      ten: 'Nghiệm thu máy, thiết bị phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.02,
      rEnd: 0.03,
      sampleText: 'Lấy mẫu thép D6; D8; D10; D12',
      noiDung: `Máy, thiết bị đưa đến công trình phù hợp yêu cầu thiết kế (${machinesSummary}).`,
      execText: 'Tập kết máy móc, thiết bị phục vụ thi công.',
    });
    templates.push({
      ten: 'Kiểm tra hiện trạng trước khi thi công',
      viTri: locMain,
      rStart: 0.03,
      rEnd: 0.04,
      noiDung: 'Hiện trạng phù hợp đồ án thiết kế thi công đã được phê duyệt.',
      execText: 'Kiểm tra hiện trạng trước khi thi công.',
    });
    if (hasWork(dt.works, /sikadur|keo/i) || hasMat(dt.materials, /sikadur|keo/i)) {
      templates.push({
        ten: 'Nghiệm thu keo Sikadur trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.03,
        rEnd: 0.05,
        noiDung: 'Keo Sikadur đưa vào sử dụng đúng chủng loại, đảm bảo yêu cầu đồ án thiết kế thi công.',
        execText: 'Tập kết và kiểm tra keo Sikadur trước khi đưa vào sử dụng.',
      });
    }
    templates.push({
      ten: 'Nghiệm thu lắp đặt biển báo công trình, dự án & lán trại phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.04,
      rEnd: 0.06,
      noiDung: 'Biển báo và lán trại được xây dựng chắc chắn, gọn gàng, phục vụ tốt quá trình thi công.',
      execText: 'Lắp đặt biển báo công trình và làm lán trại phục vụ thi công.',
    });
    templates.push({
      ten: 'Nghiệm thu thép D6; D8; D10; D12 và vật liệu xây dựng (xi măng, cát vàng, đá 1x2, vải địa, giấy dầu) trước khi đưa vào sử dụng',
      viTri: 'Tại công trình',
      rStart: 0.06,
      rEnd: 0.1,
      sampleText: 'Lấy mẫu thép D6; D10; D12 & vật liệu xây dựng đầu vào',
      sampleMode: 'start',
      noiDung: 'Vật liệu đưa về công trình có đầy đủ chứng chỉ chất lượng, đạt yêu cầu thiết kế.',
      execText: 'Vận chuyển, tập kết thép và vật liệu xây dựng về công trình.',
    });

    if (hasWork(dt.works, /phá dỡ|bóc|đào/i)) {
      effectiveSegs.forEach((seg, idx) => {
        const span = 0.25 / effectiveSegs.length;
        const base = 0.1 + idx * span;
        templates.push({
          ten: `Nghiệm thu phá dỡ gờ chắn bánh, bóc bê tông cũ, đào đất vai đê vận chuyển bãi đổ (${seg})`,
          viTri: seg,
          rStart: base,
          rEnd: base + span * 0.9,
          noiDung: 'Thi công phá dỡ, đào đất đúng cao độ, kích thước hình học theo thiết kế.',
          execText: `Phá dỡ gờ chắn bánh, bóc bê tông cũ và đào đất vai đê (${seg}).`,
        });
      });
    }
    effectiveSegs.forEach((seg, idx) => {
      const span = 0.55 / effectiveSegs.length;
      const base = 0.28 + idx * span;
      if (hasWork(dt.works, /khoan|sikadur|cắm thép/i)) {
        templates.push({
          ten: `Nghiệm thu khoan lỗ + cắm thép + keo Sikadur 731 (${seg})`,
          viTri: seg,
          rStart: base,
          rEnd: base + span * 0.3,
          noiDung: 'Khoan lỗ đúng chiều sâu, vệ sinh sạch, bơm keo Sikadur và cắm thép đảm bảo lực nhổ thiết kế.',
          execText: `Khoan lỗ + cắm thép + bơm keo Sikadur 731 (${seg}).`,
        });
      }
      if (hasWork(dt.works, /bê tông|ván khuôn|gờ chắn|vai đê|dầm/i)) {
        templates.push({
          ten: `Nghiệm thu lắp dựng ván khuôn móng + thép chờ vai đê, dầm đê & gờ chắn bánh (${seg})`,
          viTri: seg,
          rStart: base + span * 0.28,
          rEnd: base + span * 0.65,
          noiDung: 'Ván khuôn kín khít, cốt thép đặt đúng vị trí, khoảng cách theo thiết kế.',
          execText: `Lắp dựng ván khuôn + cốt thép móng dầm, vai đê, gờ chắn bánh (${seg}).`,
        });
        templates.push({
          ten: `Nghiệm thu bê tông móng dầm, vai lề đường đê & gờ chắn bánh (${seg})`,
          viTri: seg,
          rStart: base + span * 0.65,
          rEnd: base + span * 0.95,
          sampleText: `Lấy mẫu bê tông dầm đê, vai đê & gờ chắn bánh (${seg})`,
          noiDung: 'Bê tông đổ, đầm, bảo dưỡng đúng quy trình, đạt mác thiết kế.',
          execText: `Đổ bê tông móng dầm, vai lề đường đê & gờ chắn bánh (${seg}).`,
        });
      }
    });

    if (hasWork(dt.works, /đá dăm|cấp phối/i)) {
      templates.push({
        ten: 'Nghiệm thu vật liệu đá dăm cấp phối lớp dưới, lớp trên & đá dăm nước trước khi đưa vào sử dụng',
        viTri: locMain,
        rStart: 0.78,
        rEnd: 0.82,
        sampleText: 'Lấy mẫu vật liệu CPĐD & đá dăm nước đầu vào',
        sampleMode: 'start',
        noiDung: 'Đá dăm cấp phối và đá dăm nước đảm bảo thành phần hạt theo thiết kế.',
        execText: 'Tập kết đá dăm cấp phối và đá dăm nước mặt đường.',
      });
      templates.push({
        ten: 'Nghiệm thu lớp cấp phối đá dăm bù vênh & lớp CPĐD mặt đê, các dốc',
        viTri: locMain,
        rStart: 0.82,
        rEnd: 0.93,
        hasSample: true,
        sampleText: 'Lấy mẫu kiểm tra độ chặt CPĐD mặt đê & các dốc',
        noiDung: 'Thi công rải, lu lèn đạt độ chặt và cao độ thiết kế.',
        execText: 'Rải, lu lèn cấp phối đá dăm mặt đê và các dốc.',
      });
    }
    if (hasWork(dt.works, /vải địa|đá hộc|mái đê|tấm lát/i)) {
      templates.push({
        ten: 'Nghiệm thu trải vải địa kỹ thuật & gia cố mái đê phía sông',
        viTri: locMain,
        rStart: 0.86,
        rEnd: 0.95,
        noiDung: 'Vải địa kỹ thuật và lớp gia cố mái đê thi công đúng thiết kế.',
        execText: 'Trải vải địa kỹ thuật và gia cố mái đê phía sông.',
      });
    }
    templates.push({
      ten: 'Nghiệm thu thu dọn vệ sinh, hoàn trả mặt bằng & bàn giao công trình',
      viTri: locMain,
      rStart: 0.96,
      rEnd: 1,
      noiDung: 'Mặt bằng sạch sẽ, công trình đạt yêu cầu kỹ thuật, đủ điều kiện bàn giao.',
      execText: 'Thu dọn vệ sinh, hoàn trả mặt bằng và bàn giao công trình.',
    });
  } else if (cfg.projectKind === 'san_lap') {
    // FORM SAN LẤP AO ĐẦM / CỌC TRE + PHÊN NỨA THEO CAO TRÌNH (12 CỘT LIST, 6 CỘT NHẬT KÝ SAN CÁT & MẪU - CHUẨN MẪU 10)
    const segsSan = cfg.segmentsText
      .split(/[,;\n]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    const effectiveSegs = segsSan.length > 0 ? segsSan : [locMain];

    templates.push({
      ten: 'Giao vị trí công trình',
      viTri: 'Tại công trình',
      rStart: 0,
      rEnd: 0,
      noiDung: 'Bàn giao mặt bằng, tim tuyến, cọc mốc công trình phù hợp yêu cầu thiết kế.',
      execText: 'Giao vị trí công trình.',
    });
    templates.push({
      ten: 'Nghiệm thu máy, thiết bị phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.02,
      rEnd: 0.04,
      noiDung: `Máy, thiết bị đưa đến công trình phù hợp yêu cầu thiết kế (${machinesSummary}).`,
      execText: 'Tập kết máy móc, thiết bị phục vụ thi công.',
    });
    templates.push({
      ten: 'Kiểm tra hiện trạng trước khi thi công',
      viTri: locMain,
      rStart: 0.04,
      rEnd: 0.06,
      noiDung: 'Hiện trạng công trình phù hợp đồ án thiết kế thi công đã được phê duyệt.',
      execText: 'Kiểm tra hiện trạng trước khi thi công.',
    });
    templates.push({
      ten: 'Nghiệm thu lán trại phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.06,
      rEnd: 0.08,
      noiDung: 'Lán trại xây dựng chắc chắn, gọn gàng, phục vụ tốt quá trình thi công.',
      execText: 'Làm lán trại phục vụ thi công.',
    });
    if (hasWork(dt.works, /cọc tre|phên nứa|vải địa/i) || hasMat(dt.materials, /cọc tre|phên nứa|vải địa/i)) {
      templates.push({
        ten: 'Nghiệm thu cọc tre, phên nứa, vải địa kỹ thuật & vật liệu xây dựng trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.08,
        rEnd: 0.12,
        noiDung: 'Cọc tre, phên nứa, vải địa đảm bảo quy cách, chất lượng theo thiết kế.',
        execText: 'Vận chuyển cọc tre, phên nứa, vải địa về công trình.',
      });
    }
    if (hasWork(dt.works, /đắp|san lấp|cát/i) || hasMat(dt.materials, /đất|cát/i)) {
      templates.push({
        ten: 'Nghiệm thu đất đắp, cát san lấp trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.12,
        rEnd: 0.16,
        sampleText: 'Lấy mẫu đất đắp, cát đầu vào tại công trình',
        sampleMode: 'start',
        noiDung: 'Đất đắp và cát san lấp tập kết đảm bảo chỉ tiêu cơ lý, dung trọng và độ chặt thiết kế.',
        execText: 'Vận chuyển đất, cát san lấp về công trình.',
      });
    }

    if (hasWork(dt.works, /đào\s*(đất|móng|hố|khuôn|rãnh|bùn)/i)) {
      templates.push({
        ten: 'Nghiệm thu đào đất nền, đào khuôn đường & hố móng công trình',
        viTri: locMain,
        rStart: 0.14,
        rEnd: 0.2,
        noiDung: 'Đào đất nền, khuôn đường và hố móng đúng cao độ, kích thước thiết kế.',
        execText: 'Đào đất nền, đào khuôn đường và hố móng công trình.',
      });
    }

    const elevations = ['+0,85', '+1,05', '+1,30', '+1,60'];
    effectiveSegs.forEach((seg, segIdx) => {
      const segSpan = 0.56 / effectiveSegs.length;
      const segBase = 0.18 + segIdx * segSpan;
      if (hasWork(dt.works, /cọc tre|phên nứa/i) || hasMat(dt.materials, /cọc tre|phên nứa/i)) {
        templates.push({
          ten: `Nghiệm thu đóng cọc tre, lắp dựng phên nứa (${seg})`,
          viTri: seg,
          rStart: segBase,
          rEnd: segBase + segSpan * 0.24,
          noiDung: 'Cọc tre đóng đúng mật độ, chiều dài; phên nứa lắp buộc chắc chắn đúng thiết kế.',
          execText: `Đóng cọc tre, lắp đặt phên nứa (${seg}).`,
        });
      }
      elevations.forEach((elev, eIdx) => {
        const eSpan = (segSpan * 0.72) / elevations.length;
        const eStart = segBase + segSpan * 0.25 + eIdx * eSpan;
        templates.push({
          ten: `Nghiệm thu đắp đất, cát san lấp đến cao trình ${elev} (${seg})`,
          viTri: seg,
          rStart: eStart,
          rEnd: eStart + eSpan * 0.92,
          hasSample: true,
          sampleText: `Lấy mẫu đất, cát đến cao trình ${elev} (${seg})`,
          noiDung: `San lấp và lu lèn đất, cát đạt cao trình ${elev}, đảm bảo độ chặt K >= 0,85 / dung trọng thiết kế.`,
          execText: `Vận chuyển, san đầm lèn đất, cát đến cao trình ${elev} (${seg}).`,
        });
      });
    });

    if (hasWork(dt.works, /cốt thép|ván khuôn|cốp pha/i)) {
      templates.push({
        ten: 'Nghiệm thu lắp dựng, tháo dỡ ván khuôn & cốt thép các hạng mục công trình',
        viTri: locMain,
        rStart: 0.72,
        rEnd: 0.78,
        noiDung: 'Ván khuôn kín khít, cốt thép gia công lắp dựng đúng chủng loại và thiết kế.',
        execText: 'Gia công lắp dựng cốt thép và ván khuôn các hạng mục.',
      });
    }
    if (hasWork(dt.works, /bê tông(?!\s*nhựa)|bt\s*m|btct/i)) {
      templates.push({
        ten: 'Nghiệm thu đổ bê tông các hạng mục kết cấu công trình',
        viTri: locMain,
        rStart: 0.76,
        rEnd: 0.83,
        sampleText: 'Lấy mẫu bê tông kết cấu công trình',
        noiDung: 'Bê tông đổ, đầm, bảo dưỡng đúng quy trình, đạt mác thiết kế.',
        execText: 'Đổ bê tông các hạng mục kết cấu công trình.',
      });
    }
    if (hasWork(dt.works, /đúc\s*sẵn|tấm\s*lát|tấm\s*đan|bó vỉa|ống cống/i)) {
      templates.push({
        ten: 'Nghiệm thu sản xuất & lắp đặt cấu kiện bê tông đúc sẵn, tấm đan',
        viTri: locMain,
        rStart: 0.78,
        rEnd: 0.85,
        sampleText: 'Lấy mẫu bê tông cấu kiện đúc sẵn, tấm đan',
        noiDung: 'Cấu kiện tấm đan đúc sẵn đạt cường độ và lắp đặt đúng vị trí thiết kế.',
        execText: 'Sản xuất và lắp đặt cấu kiện đúc sẵn, tấm đan.',
      });
    }
    if (hasWork(dt.works, /cấp phối|đá dăm|đệm\s*(cát|đá)/i)) {
      templates.push({
        ten: 'Nghiệm thu rải, lu lèn lớp móng cấp phối đá dăm đạt độ chặt thiết kế',
        viTri: locMain,
        rStart: 0.82,
        rEnd: 0.89,
        hasSample: true,
        sampleText: 'Lấy mẫu kiểm tra độ chặt cấp phối đá dăm',
        noiDung: 'Cấp phối đá dăm rải, lu lèn đạt độ chặt và cao độ thiết kế.',
        execText: 'Rải, lu lèn lớp móng cấp phối đá dăm.',
      });
    }
    if (hasWork(dt.works, /láng\s*(mặt đường\s*)?nhựa|tưới\s*nhựa|bê tông nhựa|btnc/i)) {
      templates.push({
        ten: 'Nghiệm thu tưới nhựa & láng nhựa mặt đường hoàn thiện',
        viTri: locMain,
        rStart: 0.88,
        rEnd: 0.94,
        noiDung: 'Mặt đường láng nhựa thi công đúng quy trình, hàm lượng nhựa và độ phẳng đạt yêu cầu.',
        execText: 'Tưới nhựa và láng nhựa mặt đường.',
      });
    }
    if (hasWork(dt.works, /mái tôn|vì kèo|xà gồ|cửa\s*(đi|sổ)|quét\s*vôi|sơn\s*(tường|cửa|nước)|điện|chiếu sáng/i)) {
      templates.push({
        ten: 'Nghiệm thu lắp đặt mái tôn, cửa, hệ thống điện & hoàn thiện',
        viTri: locMain,
        rStart: 0.91,
        rEnd: 0.96,
        noiDung: 'Cửa, mái tôn, hệ thống điện lắp đặt an toàn, đúng chủng loại thiết kế.',
        execText: 'Lắp đặt mái tôn, cửa và hệ thống điện hoàn thiện.',
      });
    }

    templates.push({
      ten: 'Nghiệm thu thu dọn vệ sinh, hoàn trả mặt bằng công trình',
      viTri: locMain,
      rStart: 0.96,
      rEnd: 1,
      noiDung: 'Mặt bằng hoàn thiện sạch sẽ, đạt cao độ thiết kế, đủ điều kiện bàn giao.',
      execText: 'Thu dọn vệ sinh, hoàn trả mặt bằng công trình.',
    });
  } else if (cfg.projectKind === 'de') {
    // FORM ĐÊ / ĐƯỜNG (19 CỘT CHUẨN MẪU 2, 3, 6)
    templates.push({
      ten: 'Giao vị trí công trình',
      viTri: locMain,
      rStart: 0,
      rEnd: 0,
      noiDung: 'Bàn giao mặt bằng, tim tuyến, cọc mốc công trình phù hợp yêu cầu của đồ án thiết kế thi công.',
      execText: 'Giao vị trí công trình. Tập kết máy móc, thiết bị, vật liệu về công trình.',
    });
    templates.push({
      ten: 'Nghiệm thu máy, thiết bị phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.02,
      rEnd: 0.03,
      noiDung: `Máy, thiết bị đưa đến công trình phù hợp yêu cầu thiết kế (${machinesSummary}).`,
      execText: 'Tập kết máy móc, thiết bị phục vụ thi công.',
    });
    templates.push({
      ten: `Kiểm tra hiện trạng công trình (${locMain})`,
      viTri: locMain,
      rStart: 0.02,
      rEnd: 0.03,
      noiDung: 'Hiện trạng công trình trước khi thi công phù hợp đồ án thiết kế thi công đã được phê duyệt.',
      execText: `Kiểm tra hiện trạng công trình (${locMain}).`,
    });
    templates.push({
      ten: 'Nghiệm thu lán trại phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.04,
      rEnd: 0.05,
      noiDung: 'Lán trại được xây dựng chắc chắn, gọn gàng, phục vụ tốt trong quá trình thi công.',
      execText: 'Làm lán trại phục vụ thi công.',
    });
    if (hasWork(dt.works, /cột km|cột điện|hàng rào|biển báo|khung/i)) {
      templates.push({
        ten: 'Nghiệm thu đào và di chuyển cột Km đê, cột điện, hàng rào hiện hữu',
        viTri: locMain,
        rStart: 0.04,
        rEnd: 0.08,
        noiDung: 'Các hạng mục hạ tầng, cột Km, cột điện, hàng rào được tháo dỡ/di chuyển an toàn đúng quy định.',
        execText: 'Đào và di chuyển cột Km đê, cột điện, hàng rào hiện hữu.',
      });
    }
    if (hasWork(dt.works, /phá dỡ/i)) {
      templates.push({
        ten: 'Nghiệm thu phá dỡ kết cấu bê tông cũ bằng máy đào gắn đầu búa thủy lực',
        viTri: 'Tại các dốc lên đê',
        rStart: 0.08,
        rEnd: 0.11,
        noiDung: 'Kết cấu bê tông cũ đã được phá dỡ, thu gom đảm bảo yêu cầu kỹ thuật.',
        execText: 'Phá dỡ kết cấu bê tông cũ tại các dốc lên đê.',
      });
    }
    if (hasWork(dt.works, /đào bạt|đào san|đào xúc|dẫy cỏ/i)) {
      templates.push({
        ten: 'Nghiệm thu đào bạt thảo, dẫy cỏ lề đường, đào san và đào hạ cấp mái đê, dốc đê',
        viTri: locMain,
        rStart: 0.1,
        rEnd: 0.2,
        noiDung: 'Thi công đào bạt, hạ cấp đúng cao độ và kích thước hình học theo thiết kế.',
        execText: 'Đào bạt thảo, dẫy cỏ lề đường, đào san và đào hạ cấp mái đê, dốc đê.',
      });
    }
    if (hasWork(dt.works, /mua đất|đắp đất/i) || hasMat(dt.materials, /đất/i)) {
      templates.push({
        ten: 'Nghiệm thu vật liệu đất đắp trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.17,
        rEnd: 0.2,
        sampleText: 'Lấy mẫu đất đắp đầu vào',
        sampleMode: 'start',
        loaiVatLieu: 'Đất mua',
        noiDung: 'Vật liệu đất đắp tập kết đảm bảo chỉ tiêu cơ lý và độ ẩm đầm nén theo thiết kế.',
        execText: 'Tập kết vật liệu đất đắp tại công trình.',
      });

      const segs = cfg.segmentsText
        .split(/[,;\n]+/)
        .map((s) => s.trim())
        .filter(Boolean);
      const effectiveSegs = segs.length > 0 ? segs : [locMain];
      const nLayers = Math.max(1, Math.ceil((cfg.earthHeightM * 100) / Math.max(10, cfg.manualLayerCm)));
      const subLayers = effectiveSegs.map((seg, i) => {
        const span = 0.24 / effectiveSegs.length;
        return {
          segment: seg,
          layers: nLayers,
          rStart: 0.21 + i * span * 0.85,
          rEnd: 0.21 + (i + 1) * span * 0.95,
        };
      });
      templates.push({
        ten: `Nghiệm thu Đắp đất áp trúc mái đê, dốc đê độ chặt K=0,95 (${nLayers} lớp, dày ${cfg.manualLayerCm}cm/lớp)`,
        viTri: locMain,
        rStart: 0.21,
        rEnd: 0.45,
        loaiVatLieu: 'Đất đắp K=0,95',
        noiDung: '',
        execText: `Đắp đất bằng đầm cóc (${cfg.manualLayerCm}cm/lớp), kiểm tra độ chặt K=0,95.`,
        subLayers,
      });
    }
    if (hasWork(dt.works, /khuôn đường|nền đường/i)) {
      templates.push({
        ten: 'Nghiệm thu đào, đắp hoàn thiện khuôn đường',
        viTri: locMain,
        rStart: 0.46,
        rEnd: 0.49,
        noiDung: 'Khuôn đường hoàn thiện đúng hình dạng, kích thước, độ dốc thiết kế.',
        execText: 'Đào, đắp hoàn thiện khuôn đường.',
      });
    }
    if (hasWork(dt.works, /cấp phối đá dăm.*dưới|AD\.11212/i)) {
      templates.push({
        ten: 'Nghiệm thu vật liệu cấp phối đá dăm lớp dưới trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.48,
        rEnd: 0.5,
        sampleText: 'Lấy mẫu CPĐD đầu vào lớp dưới',
        sampleMode: 'start',
        loaiVatLieu: 'CPĐD lớp dưới',
        noiDung: 'CPĐD lớp dưới đảm bảo thành phần hạt, chỉ tiêu kỹ thuật theo thiết kế.',
        execText: 'Vận chuyển, tập kết vật liệu CPĐD lớp dưới.',
      });
      templates.push({
        ten: `Nghiệm thu thi công móng cấp phối đá dăm lớp dưới (đầm máy <=${cfg.machineLayerCm}cm/lớp), K >= 0,95`,
        viTri: locMain,
        rStart: 0.51,
        rEnd: 0.59,
        hasSample: true,
        sampleText: 'Lấy mẫu kiểm tra độ chặt K >= 0,95 CPĐD lớp dưới',
        loaiVatLieu: 'CPĐD lớp dưới',
        noiDung: 'Thi công rải, lu lèn đạt độ chặt K >= 0,95, đúng cao độ và chiều dày thiết kế.',
        execText: 'Rải, lu lèn móng cấp phối đá dăm lớp dưới.',
      });
    }
    if (hasWork(dt.works, /cấp phối đá dăm.*trên|AD\.11222/i)) {
      templates.push({
        ten: 'Nghiệm thu vật liệu cấp phối đá dăm lớp trên trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.58,
        rEnd: 0.6,
        sampleText: 'Lấy mẫu CPĐD đầu vào lớp trên',
        sampleMode: 'start',
        loaiVatLieu: 'CPĐD lớp trên',
        noiDung: 'CPĐD lớp trên đảm bảo thành phần hạt, chỉ tiêu kỹ thuật theo thiết kế.',
        execText: 'Vận chuyển, tập kết vật liệu CPĐD lớp trên.',
      });
      templates.push({
        ten: `Nghiệm thu thi công móng cấp phối đá dăm lớp trên + bù vênh (đầm máy <=${cfg.machineLayerCm}cm/lớp), K >= 0,95`,
        viTri: locMain,
        rStart: 0.61,
        rEnd: 0.7,
        hasSample: true,
        sampleText: 'Lấy mẫu kiểm tra độ chặt K >= 0,95 CPĐD lớp trên',
        loaiVatLieu: 'CPĐD lớp trên',
        noiDung: 'Thi công rải, bù vênh, lu lèn đạt độ chặt K >= 0,95 đúng cao độ thiết kế.',
        execText: 'Rải, bù vênh và lu lèn móng cấp phối đá dăm lớp trên.',
      });
    }
    if (hasWork(dt.works, /nhũ tương|bê tông nhựa|BTNC/i)) {
      templates.push({
        ten: 'Nghiệm thu vật liệu nhũ tương gốc axít & bê tông nhựa chặt BTNC16 trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.7,
        rEnd: 0.72,
        sampleText: 'Lấy mẫu nhũ tương & bê tông nhựa BTNC16 đầu vào',
        sampleMode: 'start',
        loaiVatLieu: 'Nhũ tương & BTNC16',
        noiDung: 'Nhũ tương và hỗn hợp bê tông nhựa đảm bảo nhiệt độ, chỉ tiêu kỹ thuật.',
        execText: 'Tập kết vật liệu nhũ tương và thổi bụi mặt đường.',
      });
      templates.push({
        ten: 'Nghiệm thu tưới thấm bám nhũ tương & rải thảm thử 100m BTNC16',
        viTri: 'Đoạn rải thử 100m',
        rStart: 0.73,
        rEnd: 0.74,
        hasSample: true,
        sampleText: 'Lấy mẫu bê tông nhựa chặt BTNC16 (rải thử 100m)',
        loaiVatLieu: 'BTNC16',
        noiDung: 'Thi công rải thử đạt định lượng tưới, nhiệt độ, chiều dày và độ chặt thiết kế.',
        execText: 'Tưới nhũ tương thấm bám và rải thảm thử 100m BTNC16.',
      });
      templates.push({
        ten: 'Nghiệm thu tưới lớp dính bám/thấm bám nhũ tương đại trà',
        viTri: locMain,
        rStart: 0.75,
        rEnd: 0.8,
        loaiVatLieu: 'Nhũ tương 60%',
        noiDung: 'Tưới nhũ tương đều mặt, đúng định lượng theo thiết kế.',
        execText: 'Tưới lớp dính bám, thấm bám bằng nhũ tương đại trà.',
      });
      templates.push({
        ten: 'Nghiệm thu rải thảm mặt đường bê tông nhựa chặt BTNC16 đại trà',
        viTri: locMain,
        rStart: 0.77,
        rEnd: 0.85,
        hasSample: true,
        sampleText: 'Lấy mẫu bê tông nhựa chặt BTNC16 đại trà',
        loaiVatLieu: 'BTNC16',
        noiDung: 'Mặt đường BTNC16 bằng phẳng, đúng cao độ, chiều dày và độ chặt thiết kế.',
        execText: 'Rải thảm mặt đường bê tông nhựa chặt BTNC16 đại trà.',
      });
    }
    if (hasWork(dt.works, /ván khuôn|HDPE|nilong/i)) {
      templates.push({
        ten: 'Nghiệm thu lắp đặt ván khuôn thép và rải màng HDPE (nilong lót) lớp cách ly dốc lên đê',
        viTri: 'Tại các dốc lên đê',
        rStart: 0.86,
        rEnd: 0.88,
        loaiVatLieu: 'Màng HDPE',
        noiDung: 'Ván khuôn thép chắc chắn, kín khít; màng HDPE trải phẳng đúng vị trí thiết kế.',
        execText: 'Lắp đặt ván khuôn thép mặt đường và rải màng HDPE (nilong lót) lớp cách ly dốc lên đê.',
      });
    }
    if (hasWork(dt.works, /đổ bê tông.*mặt đường|mác 250|AF\.15/i)) {
      templates.push({
        ten: 'Nghiệm thu đổ bê tông mặt đường dốc lên đê',
        viTri: 'Tại các dốc lên đê',
        rStart: 0.89,
        rEnd: 0.93,
        hasSample: true,
        sampleText: 'Lấy mẫu bê tông mặt đường dốc lên đê',
        loaiVatLieu: 'Bê tông M250',
        noiDung: 'Đổ, đầm và bảo dưỡng bê tông mặt dốc đúng cấp phối, chiều dày thiết kế.',
        execText: 'Đổ bê tông mặt đường dốc lên đê.',
      });
    }
    if (hasWork(dt.works, /cắt khe/i)) {
      templates.push({
        ten: 'Nghiệm thu cắt khe co dãn đường bê tông và chèn khe',
        viTri: 'Tại các dốc lên đê',
        rStart: 0.94,
        rEnd: 0.94,
        noiDung: 'Khe co dãn cắt thẳng, đúng kích thước và chèn khe đảm bảo kỹ thuật.',
        execText: 'Cắt khe co dãn đường bê tông và chèn khe.',
      });
    }
    if (hasWork(dt.works, /trồng cỏ/i)) {
      templates.push({
        ten: 'Nghiệm thu trồng cỏ mái đê, mái taluy nền đường',
        viTri: locMain,
        rStart: 0.94,
        rEnd: 0.97,
        loaiVatLieu: 'Cỏ trồng mái',
        noiDung: 'Trồng cỏ đúng quy cách, phủ đều mái đê và mái dốc.',
        execText: 'Vận chuyển cỏ và trồng cỏ mái đê, mái taluy.',
      });
    }
    templates.push({
      ten: 'Nghiệm thu vận chuyển đất thải ra bãi đổ, thu dọn vệ sinh & hoàn trả mặt bằng công trình',
      viTri: locMain,
      rStart: 0.98,
      rEnd: 1,
      noiDung: 'Đất thải đã chuyển ra bãi đổ; mặt bằng sạch sẽ, đủ điều kiện nghiệm thu bàn giao.',
      execText: 'Vận chuyển đất thải ra bãi đổ, thu dọn vệ sinh và hoàn trả mặt bằng.',
    });
  } else if (cfg.projectKind === 'ke') {
    // FORM KÈ (12 CỘT LIST | 6 CỘT NHẬT KÝ & LẤY MẪU — CHUẨN KÈ ĐÔNG PHÚ, THÁI HẠC, HỮU LỘC)
    const segsKe = cfg.segmentsText
      .split(/[,;\n]+/)
      .map((s) => s.trim())
      .filter(Boolean);
    const effectiveSegs = segsKe.length > 0 ? segsKe : [locMain];
    const nSlabBatches = Math.max(1, Math.min(12, Math.round(cfg.precastBatches ?? 3)));

    templates.push({
      ten: 'Bàn giao vị trí công trình',
      viTri: 'Tại công trình',
      rStart: 0,
      rEnd: 0,
      noiDung: 'Bàn giao mặt bằng, tim tuyến, cọc mốc công trình phù hợp yêu cầu thiết kế.',
      execText: 'Bàn giao vị trí công trình.',
    });
    templates.push({
      ten: 'Nghiệm thu máy, thiết bị phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.02,
      rEnd: 0.03,
      noiDung: `Máy móc, thiết bị đưa đến công trình phù hợp yêu cầu thiết kế (${machinesSummary}).`,
      execText: 'Tập kết máy móc, thiết bị phục vụ thi công.',
    });
    templates.push({
      ten: 'Nghiệm thu lắp đặt cột báo hiệu, phao cảnh báo phục vụ an toàn giao thông đường sông',
      viTri: locMain,
      rStart: 0.03,
      rEnd: 0.04,
      noiDung: 'Hệ thống báo hiệu, phao cảnh báo đường thủy lắp đặt đúng vị trí, đảm bảo an toàn.',
      execText: 'Lắp đặt cột báo hiệu, phao cảnh báo ATGT đường sông.',
    });
    templates.push({
      ten: 'Kiểm tra địa hình, hiện trạng lòng sông & mái kè trước khi thi công',
      viTri: locMain,
      rStart: 0.04,
      rEnd: 0.06,
      noiDung: 'Hiện trạng lòng sông, mái kè phù hợp hồ sơ thiết kế thi công đã được phê duyệt.',
      execText: 'Kiểm tra địa hình, hiện trạng lòng sông và phát quang mái kè.',
    });
    templates.push({
      ten: 'Nghiệm thu lán trại phục vụ thi công',
      viTri: 'Tại công trình',
      rStart: 0.05,
      rEnd: 0.07,
      noiDung: 'Lán trại xây dựng chắc chắn, gọn gàng, phục vụ tốt quá trình thi công.',
      execText: 'Làm lán trại phục vụ thi công.',
    });
    if (hasWork(dt.works, /tấm lát|bãi đúc|cấu kiện/i)) {
      templates.push({
        ten: 'Nghiệm thu làm móng CPĐD & láng nền bãi đúc cấu kiện bê tông',
        viTri: 'Tại bãi đúc',
        rStart: 0.06,
        rEnd: 0.09,
        noiDung: 'Bãi đúc cấu kiện bê tông bằng phẳng, sạch sẽ, phục vụ tốt thi công.',
        execText: 'San đắp móng CPĐD và láng nền bãi đúc cấu kiện bê tông.',
      });
    }
    if (hasWork(dt.works, /đá hộc|rồng|rọ đá/i) || hasMat(dt.materials, /đá hộc|rồng|rọ đá/i)) {
      templates.push({
        ten: 'Nghiệm thu đá hộc, phên rồng lưới thép mạ kẽm / rọ đá trước khi đưa vào sử dụng',
        viTri: 'Tại công trình',
        rStart: 0.08,
        rEnd: 0.12,
        sampleText: 'Lấy mẫu đá hộc & phên rồng lưới thép mạ kẽm đầu vào',
        sampleMode: 'start',
        noiDung: 'Đá hộc đúng kích cỡ, cường độ; phên rồng, rọ đá đảm bảo quy cách và chứng chỉ chất lượng.',
        execText: 'Tập kết đá hộc, phên rồng lưới thép mạ kẽm về công trình.',
      });
    }
    templates.push({
      ten: 'Nghiệm thu vật liệu xây dựng (xi măng, cát, đá, thép, vải địa kỹ thuật) trước khi đưa vào sử dụng',
      viTri: 'Tại công trình',
      rStart: 0.1,
      rEnd: 0.15,
      sampleText: 'Lấy mẫu thép, xi măng, cát, đá & vải địa kỹ thuật đầu vào',
      sampleMode: 'start',
      noiDung: 'Vật liệu xây dựng đưa về công trình có đầy đủ chứng chỉ chất lượng theo thiết kế.',
      execText: 'Tập kết vật liệu xây dựng về công trình.',
    });

    // Chân kè: Đá gieo tạo mái + Thả rồng thép lõi đá + Đá phủ đầu rồng theo từng đoạn (chỉ thêm mục có trong DT)
    effectiveSegs.forEach((seg, idx) => {
      const span = 0.24 / effectiveSegs.length;
      const base = 0.15 + idx * span;
      if (hasWork(dt.works, /đá gieo|thả đá/i)) {
        templates.push({
          ten: `Nghiệm thu hoàn thành giai đoạn đá gieo tạo mái (${seg})`,
          viTri: seg,
          rStart: base,
          rEnd: base + span * 0.35,
          noiDung: 'Đá gieo tạo mái đúng cao độ, mái dốc và khối lượng theo thiết kế.',
          execText: `Thi công đá gieo tạo mái (${seg}).`,
        });
      }
      if (hasWork(dt.works, /rồng|rọ đá/i)) {
        templates.push({
          ten: `Nghiệm thu hoàn thành giai đoạn thả rồng thép lõi đá (${seg})`,
          viTri: seg,
          rStart: base + span * 0.35,
          rEnd: base + span * 0.72,
          noiDung: 'Rồng thép lõi đá đóng buộc chắc chắn, thả đúng vị trí và cao độ chân kè.',
          execText: `Làm và thả rồng thép lõi đá hộc (${seg}).`,
        });
        templates.push({
          ten: `Nghiệm thu đá phủ đầu rồng & đá chèn khe rồng (${seg})`,
          viTri: seg,
          rStart: base + span * 0.72,
          rEnd: base + span * 0.96,
          noiDung: 'Đá phủ đầu rồng và đá chèn khe rồng xếp kín khít, ổn định chân kè.',
          execText: `Thi công đá phủ đầu rồng và chèn khe rồng (${seg}).`,
        });
      }
    });

    // Đúc tấm lát mái song song tại bãi đúc (chỉ khi DT có tấm lát/cấu kiện)
    if (hasWork(dt.works, /tấm lát|cấu kiện/i)) {
      for (let b = 1; b <= nSlabBatches; b++) {
        const bSpan = 0.2 / nSlabBatches;
        const bStart = 0.18 + (b - 1) * bSpan;
        templates.push({
          ten: `Nghiệm thu SXLD ván khuôn, thép móc & đổ bê tông tấm lát mái (Đợt ${b}/${nSlabBatches})`,
          viTri: 'Tại bãi đúc',
          rStart: bStart,
          rEnd: bStart + bSpan * 0.9,
          sampleText: `Lấy mẫu bê tông tấm lát mái kè (Đợt ${b}/${nSlabBatches})`,
          noiDung: `Tấm bê tông lát mái đợt ${b} đúng kích thước hình học, mác bê tông và bảo dưỡng theo thiết kế.`,
          execText: `SXLD ván khuôn, thép móc và đổ bê tông tấm lát mái đợt ${b}/${nSlabBatches}.`,
        });
      }
    }

    // Tường khóa cuối kè & Khung dầm mái kè (đơn lẻ 1,3,5... / đơn chẵn 2,4,6...)
    if (hasWork(dt.works, /cọc tre|đóng cọc/i)) {
      templates.push({
        ten: 'Nghiệm thu đóng cọc tre gia cố nền móng kè',
        viTri: locMain,
        rStart: 0.34,
        rEnd: 0.38,
        noiDung: 'Cọc tre đóng đúng mật độ, chiều dài và vị trí thiết kế.',
        execText: 'Đóng cọc tre gia cố nền móng kè.',
      });
    }
    if (hasWork(dt.works, /đào\s*(đất|móng|hố|khuôn|rãnh|bùn)/i)) {
      templates.push({
        ten: 'Nghiệm thu đào đất, đào móng công trình kè',
        viTri: locMain,
        rStart: 0.36,
        rEnd: 0.42,
        noiDung: 'Hố móng đào đúng cao độ, kích thước, mái dốc và thoát nước hố móng theo thiết kế.',
        execText: 'Đào đất, đào móng công trình kè.',
      });
    }
    if (hasWork(dt.works, /bạt|đào|đắp|vải địa|đá dăm/i)) {
      templates.push({
        ten: 'Nghiệm thu đào, đắp, bạt đất mái kè, cơ kè + trải vải địa kỹ thuật + rải đá dăm lót (chân dầm + cơ kè)',
        viTri: locMain,
        rStart: 0.4,
        rEnd: 0.48,
        noiDung: 'Mái kè, cơ kè tạo phẳng đúng độ dốc; vải địa kỹ thuật và đá dăm lót đúng chiều dày thiết kế.',
        execText: 'Đào đắp bạt mái kè, cơ kè, trải vải địa kỹ thuật và rải đá dăm lót.',
      });
    }
    if (hasWork(dt.works, /khóa|tường khóa/i)) {
      templates.push({
        ten: 'Nghiệm thu đào móng, bê tông lót, ván khuôn & bê tông tường khóa cuối kè',
        viTri: 'Tại công trình',
        rStart: 0.47,
        rEnd: 0.55,
        sampleText: 'Lấy mẫu bê tông tường khóa cuối kè',
        noiDung: 'Tường khóa cuối kè thi công đúng kích thước, mác bê tông thiết kế.',
        execText: 'Đào móng, lắp ván khuôn và đổ bê tông tường khóa cuối kè.',
      });
    }
    if (hasWork(dt.works, /khung dầm|dầm/i)) {
      templates.push({
        ten: 'Nghiệm thu bê tông lót đáy khung dầm mái kè',
        viTri: locMain,
        rStart: 0.54,
        rEnd: 0.58,
        sampleText: 'Lấy mẫu bê tông lót đáy khung dầm',
        noiDung: 'Bê tông lót đáy khung dầm đổ đúng chiều dày và cao độ thiết kế.',
        execText: 'Đổ bê tông lót đáy khung dầm mái kè.',
      });
      templates.push({
        ten: 'Nghiệm thu ván khuôn, cốt thép khung dầm theo đơn lẻ (1, 3, 5, 7...)',
        viTri: locMain,
        rStart: 0.58,
        rEnd: 0.63,
        noiDung: 'Ván khuôn, cốt thép khung dầm đơn lẻ lắp đặt đúng kích thước, khoảng cách thiết kế.',
        execText: 'Lắp dựng ván khuôn, cốt thép khung dầm theo đơn lẻ (1, 3, 5...).',
      });
      templates.push({
        ten: 'Nghiệm thu ván khuôn, cốt thép khung dầm + dán giấy dầu, quét nhựa bitum theo đơn chẵn (2, 4, 6, 8...)',
        viTri: locMain,
        rStart: 0.63,
        rEnd: 0.68,
        noiDung: 'Ván khuôn, cốt thép đơn chẵn, giấy dầu và nhựa bitum khe co dãn thi công đúng thiết kế.',
        execText: 'Lắp dựng ván khuôn, cốt thép khung dầm đơn chẵn và dán giấy dầu, quét nhựa bitum.',
      });
      templates.push({
        ten: 'Nghiệm thu bê tông khung dầm mái kè',
        viTri: locMain,
        rStart: 0.68,
        rEnd: 0.74,
        sampleText: 'Lấy mẫu bê tông khung dầm mái kè',
        noiDung: 'Bê tông khung dầm đạt mác thiết kế, đầm chắc và bảo dưỡng đúng quy định.',
        execText: 'Đổ bê tông khung dầm mái kè.',
      });
    }

    // Đường đỉnh kè & Hoàn thiện mái kè
    if (hasWork(dt.works, /đỉnh kè|đường đỉnh/i)) {
      templates.push({
        ten: 'Nghiệm thu bê tông lót & cốp pha đường đỉnh kè theo đơn lẻ (1, 3, 5...) và đơn chẵn (2, 4, 6...) + dán giấy dầu, quét nhựa bitum',
        viTri: locMain,
        rStart: 0.74,
        rEnd: 0.81,
        noiDung: 'Đường đỉnh kè lắp dựng cốp pha xen kẽ, khe co dãn dán giấy dầu, quét nhựa bitum đúng kỹ thuật.',
        execText: 'Đổ bê tông lót và lắp dựng cốp pha đường đỉnh kè đơn lẻ/đơn chẵn.',
      });
      templates.push({
        ten: 'Nghiệm thu bê tông đường đỉnh kè',
        viTri: locMain,
        rStart: 0.81,
        rEnd: 0.86,
        sampleText: 'Lấy mẫu bê tông đường đỉnh kè',
        noiDung: 'Bê tông đường đỉnh kè phẳng, đúng cao độ, chiều dày và mác thiết kế.',
        execText: 'Đổ bê tông đường đỉnh kè.',
      });
    }
    if (hasWork(dt.works, /bậc lên xuống|xây trát|xây\s*(tường|gạch)/i)) {
      templates.push({
        ten: 'Nghiệm thu xây gạch, xây trát hoàn thiện bậc lên xuống & tường chắn mái kè',
        viTri: locMain,
        rStart: 0.85,
        rEnd: 0.89,
        sampleText: 'Lấy mẫu vữa xây trát bậc lên xuống & tường chắn kè',
        noiDung: 'Bậc lên xuống và tường chắn mái kè xây trát phẳng đẹp, chắc chắn, đúng vị trí thiết kế.',
        execText: 'Xây gạch, xây trát hoàn thiện bậc lên xuống và tường chắn mái kè.',
      });
    }
    if (hasWork(dt.works, /cày xới|bê tông nhựa|btnc|láng\s*(mặt đường\s*)?nhựa/i)) {
      templates.push({
        ten: 'Nghiệm thu xử lý mặt đường & hoàn trả mặt đường bê tông nhựa đỉnh kè',
        viTri: locMain,
        rStart: 0.89,
        rEnd: 0.94,
        noiDung: 'Mặt đường bê tông nhựa hoàn trả phẳng đều, đạt độ chặt và cao độ thiết kế.',
        execText: 'Cày xới, xử lý và thảm hoàn trả mặt đường bê tông nhựa đỉnh kè.',
      });
    }
    if (hasWork(dt.works, /sơn\s*(tường|cửa|nước|bả|dầu)|quét\s*vôi/i)) {
      templates.push({
        ten: 'Nghiệm thu sơn tường & hoàn thiện hạng mục phụ trợ kè',
        viTri: locMain,
        rStart: 0.92,
        rEnd: 0.96,
        noiDung: 'Bề mặt sơn tường đều màu, bám dính tốt, đúng chủng loại thiết kế.',
        execText: 'Sơn tường và hoàn thiện hạng mục phụ trợ kè.',
      });
    }
    templates.push({
      ten: 'Nghiệm thu vận chuyển, lắp đặt tấm lát bê tông + bê tông chèn tấm lát & đá lát khan cơ kè hoàn thiện mái kè',
      viTri: locMain,
      rStart: 0.89,
      rEnd: 0.96,
      noiDung: 'Tấm lát bê tông lắp đặt khít phẳng, chèn mạch chắc chắn; đá lát khan cơ kè đúng thiết kế.',
      execText: 'Vận chuyển, lắp đặt tấm lát bê tông, chèn bê tông và lát đá khan cơ kè.',
    });
    templates.push({
      ten: 'Nghiệm thu phá dỡ bãi đúc cấu kiện, đắp đất hoàn thiện đỉnh kè, vận chuyển đất thải ra bãi đổ & bàn giao',
      viTri: locMain,
      rStart: 0.96,
      rEnd: 1,
      noiDung: 'Bãi đúc đã thu dọn, đỉnh kè hoàn thiện, mặt bằng sạch sẽ đủ điều kiện bàn giao.',
      execText: 'Phá dỡ bãi đúc, đắp đất hoàn thiện đỉnh kè và vận chuyển đất thải ra bãi đổ.',
    });
  }

  // Convert templates into DanhMucRow[]
  const listBienBan: DanhMucRow[] = [];
  let sttCounter = 1;

  for (const tpl of templates) {
    if (tpl.subLayers && tpl.subLayers.length > 0) {
      for (const segInfo of tpl.subLayers) {
        const sIdx = atRatio(segInfo.rStart);
        const eIdx = Math.max(sIdx, atRatio(segInfo.rEnd));
        const dtS = workDays[sIdx].dt;
        const dtE = workDays[eIdx].dt;
        const ycIdx = eIdx > sIdx ? Math.max(sIdx, eIdx - 1) : eIdx;
        const dtYC = workDays[ycIdx].dt;

        listBienBan.push({
          stt: sttCounter++,
          tenCongViec: `Nghiệm thu Đắp đất áp trúc mái đê, dốc đê độ chặt K=0,95 (${segInfo.segment}, ${segInfo.layers} lớp dày ${cfg.manualLayerCm}cm/lớp)`,
          viTri: segInfo.segment,
          ngayNT: dtE.getDate(),
          thangNT: dtE.getMonth() + 1,
          namNT: dtE.getFullYear(),
          ngayYC: dtYC.getDate(),
          thangYC: dtYC.getMonth() + 1,
          namYC: dtYC.getFullYear(),
          tu: '',
          den: '',
          ngayBatDau: fmtDateVN(dtS),
          soNgay: eIdx - sIdx + 1,
          ngayKetThuc: fmtDateVN(dtE),
          ngayLayMauDoChat: '',
          viTriLayMauPS: '',
          viTriLayMauPD: '',
          loaiVatLieu: '',
          noiDung: '',
          _startIdx: sIdx,
          _endIdx: eIdx,
          _execText: `Vận chuyển, rải san, đầm đất áp trúc độ chặt K=0,95 (${segInfo.segment}).`,
          _isGroupHeader: true,
        });

        const span = eIdx - sIdx + 1;
        for (let l = 1; l <= segInfo.layers; l++) {
          const dIdx = sIdx + Math.floor(((l - 1) * span) / segInfo.layers);
          const dtL = workDays[Math.min(maxW, dIdx)].dt;
          const layerStr = String(l).padStart(2, '0');
          listBienBan.push({
            stt: '',
            tenCongViec: `Đắp đất độ chặt K=0,95 ${segInfo.segment} - lớp ${layerStr} (dày ${cfg.manualLayerCm}cm)`,
            viTri: segInfo.segment,
            ngayNT: dtL.getDate(),
            thangNT: dtL.getMonth() + 1,
            namNT: dtL.getFullYear(),
            ngayYC: dtL.getDate(),
            thangYC: dtL.getMonth() + 1,
            namYC: dtL.getFullYear(),
            tu: '15h00',
            den: '16h00',
            ngayBatDau: fmtDateVN(dtL),
            soNgay: 1,
            ngayKetThuc: fmtDateVN(dtL),
            ngayLayMauDoChat: fmtDateVN(dtL),
            viTriLayMauPS: '',
            viTriLayMauPD: '',
            loaiVatLieu: 'Đất mua',
            noiDung: `Thi công đắp đất bằng đầm cóc (${cfg.manualLayerCm}cm/lớp), đạt độ chặt K=0,95 theo yêu cầu thiết kế.`,
            _startIdx: dIdx,
            _endIdx: dIdx,
            _execText: `Đắp đất độ chặt K=0,95 ${segInfo.segment} - lớp ${layerStr}.`,
            _sampleText: `Lấy mẫu kiểm tra độ chặt K=0,95 đất áp trúc lớp ${layerStr} đoạn ${segInfo.segment}`,
          });
        }
      }
      continue;
    }

    let sIdx = atRatio(tpl.rStart);
    let eIdx = Math.max(sIdx, atRatio(tpl.rEnd));
    // Khóa các mốc ngày chuẩn theo thống kê thực tế từ 10 bộ mẫu (không bị trôi khi tổng số ngày dài/ngắn)
    if (tpl.rStart === 0 && tpl.rEnd === 0) {
      sIdx = 0;
      eIdx = 0;
    } else if (/máy.*thiết bị|kiểm tra.*(hiện trạng|địa hình)|cắm tim/i.test(tpl.ten) && tpl.rStart <= 0.05) {
      sIdx = 0;
      eIdx = Math.min(maxW, 1);
    } else if (/lán trại|biển báo|an toàn giao thông/i.test(tpl.ten) && tpl.rStart <= 0.07) {
      sIdx = Math.min(maxW, 1);
      eIdx = Math.min(maxW, 2);
    } else if (/trước khi đưa vào sử dụng/i.test(tpl.ten) && tpl.rStart <= 0.16) {
      sIdx = Math.min(maxW, 2);
      eIdx = Math.min(maxW, 4);
    } else if (tpl.rEnd === 1) {
      sIdx = Math.max(0, maxW - 1);
      eIdx = maxW;
    }
    const dtS = workDays[sIdx].dt;
    const dtE = workDays[eIdx].dt;
    const ycIdx = eIdx > sIdx ? Math.max(sIdx, eIdx - 1) : eIdx;
    const dtYC = workDays[ycIdx].dt;

    listBienBan.push({
      stt: sttCounter++,
      tenCongViec: tpl.ten,
      viTri: tpl.viTri,
      ngayNT: dtE.getDate(),
      thangNT: dtE.getMonth() + 1,
      namNT: dtE.getFullYear(),
      ngayYC: dtYC.getDate(),
      thangYC: dtYC.getMonth() + 1,
      namYC: dtYC.getFullYear(),
      tu: tpl.tu || '14h30',
      den: tpl.den || '15h30',
      ngayBatDau: fmtDateVN(dtS),
      soNgay: eIdx - sIdx + 1,
      ngayKetThuc: fmtDateVN(dtE),
      ngayLayMauDoChat: tpl.hasSample ? fmtDateVN(dtE) : '',
      viTriLayMauPS: '',
      viTriLayMauPD: '',
      loaiVatLieu: tpl.loaiVatLieu || '',
      noiDung: tpl.noiDung,
      _startIdx: sIdx,
      _endIdx: eIdx,
      _execText: tpl.execText,
      _sampleText: tpl.sampleText,
      _sampleMode: tpl.sampleMode,
    });
  }
  return syncNhatKyAndLayMauFromList(listBienBan, cfg.startDate, cfg.endDate, cfg.rainDates, locMain);
}

function parseVnDateStr(s: string): Date | null {
  const m = String(s || '').trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!m) return null;
  const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return Number.isNaN(d.getTime()) ? null : d;
}

export function syncNhatKyAndLayMauFromList(
  listBienBan: DanhMucRow[],
  startDate: string,
  endDate: string,
  rainDates: string[],
  locationDefault: string
): { listBienBan: DanhMucRow[]; nhatKy: NhatKyRow[]; layMau: LayMauRow[]; workDaysCount: number; rainDaysCount: number } {
  const rainSet = new Set(rainDates);
  const { allDays, workDays } = buildCalendar(startDate, endDate, rainSet);
  const locMain = locationDefault.trim() || 'Tại công trình';
  if (workDays.length === 0) {
    return { listBienBan, nhatKy: [], layMau: [], workDaysCount: 0, rainDaysCount: allDays.length };
  }

  const findWorkIdxOnOrAfter = (dt: Date): number => {
    const t = dt.getTime();
    for (let i = 0; i < workDays.length; i++) {
      if (workDays[i].dt.getTime() >= t) return i;
    }
    return workDays.length - 1;
  };
  const findWorkIdxOnOrBefore = (dt: Date): number => {
    const t = dt.getTime();
    for (let i = workDays.length - 1; i >= 0; i--) {
      if (workDays[i].dt.getTime() <= t) return i;
    }
    return 0;
  };

  const syncedList = listBienBan.map((row) => {
    const copy = { ...row };
    const dtS = parseVnDateStr(copy.ngayBatDau);
    const dtE = parseVnDateStr(copy.ngayKetThuc);
    if (dtS && dtE) {
      const sIdx = findWorkIdxOnOrAfter(dtS);
      const eIdx = Math.max(sIdx, findWorkIdxOnOrBefore(dtE));
      copy._startIdx = sIdx;
      copy._endIdx = eIdx;
      const realE = workDays[eIdx].dt;
      const ycIdx = eIdx > sIdx ? Math.max(sIdx, eIdx - 1) : eIdx;
      const dtYC = workDays[ycIdx].dt;
      copy.ngayNT = realE.getDate();
      copy.thangNT = realE.getMonth() + 1;
      copy.namNT = realE.getFullYear();
      copy.ngayYC = dtYC.getDate();
      copy.thangYC = dtYC.getMonth() + 1;
      copy.namYC = dtYC.getFullYear();
      copy.soNgay = eIdx - sIdx + 1;
      if (copy.ngayLayMauDoChat) {
        copy.ngayLayMauDoChat = fmtDateVN(realE);
      }
    }
    return copy;
  });

  // Pre-compute ngày lấy mẫu: bê tông/vữa/cấu kiện lấy trước ngày NT ~7 ngày (R7); độ chặt K/cao trình lấy đúng ngày thi công
  for (const row of syncedList) {
    if (!row._sampleText || row._startIdx === undefined || row._endIdx === undefined) continue;
    if (/độ chặt|cao trình/i.test(row._sampleText)) {
      row._sampleIdx = row._endIdx;
    } else if (row._sampleMode === 'start') {
      row._sampleIdx = row._startIdx;
    } else {
      const targetTime = workDays[row._endIdx].dt.getTime() - 7 * 86400000;
      let bestIdx = 0;
      for (let wi = 0; wi <= row._endIdx; wi++) {
        if (workDays[wi].dt.getTime() <= targetTime) {
          bestIdx = wi;
        }
      }
      if (row._endIdx > 0 && bestIdx >= row._endIdx) {
        bestIdx = Math.max(0, row._endIdx - 1);
      }
      row._sampleIdx = bestIdx;
    }
  }

  // Build Nhật ký & Lấy mẫu synced 1-1 with List bien ban
  const nhatKy: NhatKyRow[] = [];
  const layMau: LayMauRow[] = [];
  let wCursor = 0;
  allDays.forEach((d, idx) => {
    if (d.isRain) {
      nhatKy.push({
        stt: idx + 1,
        tenCongViec: 'Trời mưa nghỉ',
        viTri: 'Tại công trình',
        ngayNT: d.dt.getDate(),
        thangNT: d.dt.getMonth() + 1,
        namNT: d.dt.getFullYear(),
        ngayYC: '',
        thangYC: '',
        namYC: '',
        tu: '',
        den: '',
        noiDung: 'Trời mưa, tạm nghỉ thi công tại hiện trường.',
        isRain: true,
      });
    } else {
      const lines: string[] = [];
      const locs: string[] = [];
      const daySamples: { text: string; row: DanhMucRow }[] = [];
      let dayNoiDung = '';
      let dayTu = '';
      let dayDen = '';
      for (const row of syncedList) {
        if (row._startIdx === undefined || row._endIdx === undefined) continue;
        if (wCursor >= row._startIdx && wCursor <= row._endIdx) {
          const fallbackExec = row.tenCongViec.replace(/^nghiệm thu\s+/i, '');
          const execLine = row._execText || `Thi công ${fallbackExec.charAt(0).toLowerCase()}${fallbackExec.slice(1)}`;
          if (!row._isGroupHeader && execLine && !lines.includes(execLine)) {
            lines.push(execLine);
          }
          if (row.viTri && !locs.includes(row.viTri)) locs.push(row.viTri);
          if (!dayNoiDung && row.noiDung) dayNoiDung = row.noiDung;
          if (!dayTu && row.tu) dayTu = row.tu;
          if (!dayDen && row.den) dayDen = row.den;
        }
        if (row._sampleText && row._sampleIdx === wCursor) {
          daySamples.push({ text: row._sampleText, row });
        }
      }
      for (const s of daySamples) {
        if (!lines.includes(s.text)) lines.push(s.text);
        const dtYC = workDays[Math.max(0, wCursor - 1)].dt;
        layMau.push({
          stt: layMau.length + 1,
          tenCongViec: s.text,
          viTri: s.row.viTri || locMain,
          ngayNT: d.dt.getDate(),
          thangNT: d.dt.getMonth() + 1,
          namNT: d.dt.getFullYear(),
          ngayYC: dtYC.getDate(),
          thangYC: dtYC.getMonth() + 1,
          namYC: dtYC.getFullYear(),
          tu: s.row.tu || '14h30',
          den: s.row.den || '15h30',
          noiDung: s.row.noiDung || 'Lấy mẫu kiểm tra chất lượng theo quy định hiện hành.',
        });
      }
      for (const row of syncedList) {
        if (row.stt !== '' && row._endIdx === wCursor && /^nghiệm thu/i.test(row.tenCongViec)) {
          if (!lines.includes(row.tenCongViec)) lines.push(row.tenCongViec);
          if (row.viTri && !locs.includes(row.viTri)) locs.push(row.viTri);
          if (row.noiDung) dayNoiDung = row.noiDung;
          if (row.tu) dayTu = row.tu;
          if (row.den) dayDen = row.den;
        }
      }
      const dtYcNk = workDays[Math.max(0, wCursor - 1)].dt;
      nhatKy.push({
        stt: idx + 1,
        tenCongViec: lines.join('\n') || 'Thi công hoàn thiện các hạng mục theo tiến độ.',
        viTri: locs[0] || locMain,
        ngayNT: d.dt.getDate(),
        thangNT: d.dt.getMonth() + 1,
        namNT: d.dt.getFullYear(),
        ngayYC: dtYcNk.getDate(),
        thangYC: dtYcNk.getMonth() + 1,
        namYC: dtYcNk.getFullYear(),
        tu: dayTu || '07h30',
        den: dayDen || '17h00',
        noiDung: dayNoiDung || 'Thi công đảm bảo yêu cầu kỹ thuật của thiết kế thi công đã được phê duyệt.',
        isRain: false,
      });
      wCursor++;
    }
  });

  return {
    listBienBan: syncedList,
    nhatKy,
    layMau,
    workDaysCount: workDays.length,
    rainDaysCount: allDays.length - workDays.length,
  };
}

export async function exportDanhMucWorkbook(
  projectKind: ProjectKind,
  projectName: string,
  listBienBan: DanhMucRow[],
  nhatKy: NhatKyRow[],
  dt: ParsedDtSummary,
  layMau: LayMauRow[] = []
): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'ThủyLợi Desk';

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  };
  const headerFill: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E4E79' } };
  const groupFill: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F1FA' } };
  const zebraFill: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
  const rainFill: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF2F2' } };

  // Sheet 1: List bien ban (tách chuẩn: Cống 11 cột | Điếm 12 cột | Đê 19 cột)
  const ws1 = wb.addWorksheet('List bien ban', {
    views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });

  const toExcelUtcDate = (s: string): Date | string => {
    const dt = parseVnDateStr(s);
    if (!dt) return s;
    return new Date(Date.UTC(dt.getFullYear(), dt.getMonth(), dt.getDate()));
  };

  if (projectKind === 'cong') {
    const headers = ['STT', 'Tên công việc', 'Ngày NT', 'Tháng NT', 'Năm\nNT', 'Ngày YC', 'Tháng YC', 'Năm YC', 'Từ', 'Đến', 'Nội dung công việc', 'Ngày bắt đầu', 'Ngày kết thúc'];
    const widths = [6, 54, 9, 9, 8, 9, 9, 8, 8, 8, 54, 13, 13];
    ws1.columns = headers.map((h, i) => ({ header: h, width: widths[i] }));
    listBienBan.forEach((r, idx) => {
      const rowNum = idx + 2;
      const dStart = toExcelUtcDate(r.ngayBatDau);
      const dEnd = toExcelUtcDate(r.ngayKetThuc);
      const row = ws1.addRow([
        r.stt,
        r.tenCongViec,
        dEnd instanceof Date ? { formula: `DAY(M${rowNum})`, result: Number(r.ngayNT) || undefined } : r.ngayNT,
        dEnd instanceof Date ? { formula: `MONTH(M${rowNum})`, result: Number(r.thangNT) || undefined } : r.thangNT,
        dEnd instanceof Date ? { formula: `YEAR(M${rowNum})`, result: Number(r.namNT) || undefined } : r.namNT,
        dEnd instanceof Date ? { formula: `DAY(IF(M${rowNum}>L${rowNum},M${rowNum}-1,M${rowNum}))`, result: Number(r.ngayYC) || undefined } : r.ngayYC,
        dEnd instanceof Date ? { formula: `MONTH(IF(M${rowNum}>L${rowNum},M${rowNum}-1,M${rowNum}))`, result: Number(r.thangYC) || undefined } : r.thangYC,
        dEnd instanceof Date ? { formula: `YEAR(IF(M${rowNum}>L${rowNum},M${rowNum}-1,M${rowNum}))`, result: Number(r.namYC) || undefined } : r.namYC,
        r.tu,
        r.den,
        r.noiDung,
        dStart,
        dEnd,
      ]);
      if (dStart instanceof Date) row.getCell(12).numFmt = 'dd/mm/yyyy';
      if (dEnd instanceof Date) row.getCell(13).numFmt = 'dd/mm/yyyy';
    });
  } else if (projectKind === 'diem' || projectKind === 'de_kfv' || projectKind === 'san_lap' || projectKind === 'ke') {
    const headers = ['STT', 'Tên công việc', 'Vị trí ( Lý trình )', 'Ngày NT', 'Tháng NT', 'Năm\nNT', 'Ngày YC', 'Tháng YC', 'Năm YC', 'Từ', 'Đến', 'Nội dung công việc', 'Ngày bắt đầu', 'Ngày kết thúc'];
    const widths = [6, 48, 28, 9, 9, 8, 9, 9, 8, 8, 8, 52, 13, 13];
    ws1.columns = headers.map((h, i) => ({ header: h, width: widths[i] }));
    listBienBan.forEach((r, idx) => {
      const rowNum = idx + 2;
      const dStart = toExcelUtcDate(r.ngayBatDau);
      const dEnd = toExcelUtcDate(r.ngayKetThuc);
      const row = ws1.addRow([
        r.stt,
        r.tenCongViec,
        r.viTri,
        dEnd instanceof Date ? { formula: `DAY(N${rowNum})`, result: Number(r.ngayNT) || undefined } : r.ngayNT,
        dEnd instanceof Date ? { formula: `MONTH(N${rowNum})`, result: Number(r.thangNT) || undefined } : r.thangNT,
        dEnd instanceof Date ? { formula: `YEAR(N${rowNum})`, result: Number(r.namNT) || undefined } : r.namNT,
        dEnd instanceof Date ? { formula: `DAY(IF(N${rowNum}>M${rowNum},N${rowNum}-1,N${rowNum}))`, result: Number(r.ngayYC) || undefined } : r.ngayYC,
        dEnd instanceof Date ? { formula: `MONTH(IF(N${rowNum}>M${rowNum},N${rowNum}-1,N${rowNum}))`, result: Number(r.thangYC) || undefined } : r.thangYC,
        dEnd instanceof Date ? { formula: `YEAR(IF(N${rowNum}>M${rowNum},N${rowNum}-1,N${rowNum}))`, result: Number(r.namYC) || undefined } : r.namYC,
        r.tu,
        r.den,
        r.noiDung,
        dStart,
        dEnd,
      ]);
      if (dStart instanceof Date) row.getCell(13).numFmt = 'dd/mm/yyyy';
      if (dEnd instanceof Date) row.getCell(14).numFmt = 'dd/mm/yyyy';
    });
  } else {
    const headers = [
      'STT', 'Tên công việc', 'Vị trí ( Lý trình )',
      'Ngày NT', 'Tháng NT', 'Năm\nNT',
      'Ngày YC', 'Tháng YC', 'Năm YC',
      'Từ', 'Đến',
      'Ngày bắt đầu', 'Số ngày \nthực hiện', 'Ngày kết thúc',
      'Ngày lấy mẫu \nđộ chặt', 'Vị trí lấy mẫu PS', 'Vị trí lấy mẫu PĐ',
      'Loại vật liệu', 'Nội dung công việc',
    ];
    const widths = [6, 50, 28, 9, 9, 8, 9, 9, 8, 8, 8, 13, 11, 13, 14, 16, 16, 16, 50];
    ws1.columns = headers.map((h, i) => ({ header: h, width: widths[i] }));
    listBienBan.forEach((r, idx) => {
      const rowNum = idx + 2;
      const dStart = toExcelUtcDate(r.ngayBatDau);
      const dEnd = toExcelUtcDate(r.ngayKetThuc);
      const row = ws1.addRow([
        r.stt,
        r.tenCongViec,
        r.viTri,
        dEnd instanceof Date ? { formula: `DAY(N${rowNum})`, result: Number(r.ngayNT) || undefined } : r.ngayNT,
        dEnd instanceof Date ? { formula: `MONTH(N${rowNum})`, result: Number(r.thangNT) || undefined } : r.thangNT,
        dEnd instanceof Date ? { formula: `YEAR(N${rowNum})`, result: Number(r.namNT) || undefined } : r.namNT,
        dEnd instanceof Date ? { formula: `DAY(IF(N${rowNum}>L${rowNum},N${rowNum}-1,N${rowNum}))`, result: Number(r.ngayYC) || undefined } : r.ngayYC,
        dEnd instanceof Date ? { formula: `MONTH(IF(N${rowNum}>L${rowNum},N${rowNum}-1,N${rowNum}))`, result: Number(r.thangYC) || undefined } : r.thangYC,
        dEnd instanceof Date ? { formula: `YEAR(IF(N${rowNum}>L${rowNum},N${rowNum}-1,N${rowNum}))`, result: Number(r.namYC) || undefined } : r.namYC,
        r.tu,
        r.den,
        dStart,
        dStart instanceof Date && dEnd instanceof Date ? { formula: `N${rowNum}-L${rowNum}+1`, result: Number(r.soNgay) || 1 } : r.soNgay,
        dEnd,
        r.ngayLayMauDoChat,
        r.viTriLayMauPS,
        r.viTriLayMauPD,
        r.loaiVatLieu,
        r.noiDung,
      ]);
      if (dStart instanceof Date) row.getCell(12).numFmt = 'dd/mm/yyyy';
      if (dEnd instanceof Date) row.getCell(14).numFmt = 'dd/mm/yyyy';
    });
  }

  ws1.eachRow((row, rowNumber) => {
    if (rowNumber === 1) {
      row.height = 34;
      row.eachCell((cell) => {
        cell.font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = headerFill;
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = thinBorder;
      });
    } else {
      const meta = listBienBan[rowNumber - 2];
      const isGroup = Boolean(meta?._isGroupHeader);
      const maxLen = Math.max(meta?.tenCongViec?.length || 0, meta?.noiDung?.length || 0);
      row.height = maxLen > 120 ? 44 : maxLen > 65 ? 32 : 24;
      row.eachCell((cell, colNumber) => {
        cell.font = { name: 'Times New Roman', size: 11, bold: isGroup, color: { argb: 'FF0F172A' } };
        cell.border = thinBorder;
        if (isGroup) cell.fill = groupFill;
        else if (rowNumber % 2 === 1) cell.fill = zebraFill;
        const isCenter =
          projectKind === 'cong'
            ? colNumber === 1 || (colNumber >= 3 && colNumber <= 10)
            : colNumber === 1 || (colNumber >= 4 && colNumber <= 15);
        cell.alignment = { horizontal: isCenter ? 'center' : 'left', vertical: 'middle', wrapText: true };
      });
    }
  });

  // Sheet 2: Nhật ký (Cống/Đập 11 cột | Đê KFV 5 cột | Điếm/Đê/San lấp 6 cột)
  const ws2 = wb.addWorksheet('Nhật ký', {
    views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  if (projectKind === 'cong') {
    const nkHeaders = ['STT', 'Tên công việc', 'Ngày NT', 'Tháng NT', 'Năm\nNT', 'Ngày YC', 'Tháng YC', 'Năm YC', 'Từ', 'Đến', 'Nội dung công việc'];
    const nkWidths = [6, 54, 9, 9, 8, 9, 9, 8, 8, 8, 52];
    ws2.columns = nkHeaders.map((h, i) => ({ header: h, width: nkWidths[i] }));
    nhatKy.forEach((r) => {
      ws2.addRow([
        r.stt, r.tenCongViec, r.ngayNT, r.thangNT, r.namNT,
        r.ngayYC ?? '', r.thangYC ?? '', r.namYC ?? '', r.tu ?? '', r.den ?? '', r.noiDung ?? '',
      ]);
    });
  } else if (projectKind === 'de_kfv') {
    ws2.columns = [
      { header: 'STT', width: 6 },
      { header: 'Tên công việc', width: 64 },
      { header: 'Ngày NT', width: 9 },
      { header: 'Tháng NT', width: 9 },
      { header: 'Năm\nNT', width: 8 },
    ];
    nhatKy.forEach((r) => {
      ws2.addRow([r.stt, r.tenCongViec, r.ngayNT, r.thangNT, r.namNT]);
    });
  } else {
    ws2.columns = [
      { header: 'STT', width: 6 },
      { header: 'Tên công việc', width: 58 },
      { header: 'Vị trí ( Lý trình )', width: 30 },
      { header: 'Ngày NT', width: 9 },
      { header: 'Tháng NT', width: 9 },
      { header: 'Năm\nNT', width: 8 },
    ];
    nhatKy.forEach((r) => {
      ws2.addRow([r.stt, r.tenCongViec, r.viTri, r.ngayNT, r.thangNT, r.namNT]);
    });
  }
  ws2.eachRow((row, rowNumber) => {
    if (rowNumber === 1) {
      row.height = 30;
      row.eachCell((cell) => {
        cell.font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = headerFill;
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = thinBorder;
      });
    } else {
      const item = nhatKy[rowNumber - 2];
      const lineCount = (item?.tenCongViec || '').split('\n').length;
      row.height = item?.isRain ? 24 : Math.max(28, lineCount * 16 + 10);
      row.eachCell((cell, colNumber) => {
        cell.border = thinBorder;
        if (item?.isRain) {
          cell.font = { name: 'Times New Roman', size: 11, italic: true, color: { argb: 'FF991B1B' } };
          cell.fill = rainFill;
        } else {
          cell.font = { name: 'Times New Roman', size: 11, color: { argb: 'FF0F172A' } };
          if (rowNumber % 2 === 1) cell.fill = zebraFill;
        }
        const isCenter =
          projectKind === 'cong'
            ? colNumber === 1 || (colNumber >= 3 && colNumber <= 10)
            : projectKind === 'de_kfv'
              ? colNumber === 1 || colNumber >= 3
              : colNumber === 1 || colNumber >= 4;
        cell.alignment = { horizontal: isCenter ? 'center' : 'left', vertical: 'middle', wrapText: true };
      });
    }
  });

  // Sheet 3: Lấy mẫu (Cống/Đập 11 cột | Đê KFV 5 cột | Điếm/Đê/San lấp 6 cột)
  const wsSample = wb.addWorksheet('Lấy mẫu', {
    views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  if (projectKind === 'cong') {
    const sHeaders = ['STT', 'Tên công việc', 'Ngày NT', 'Tháng NT', 'Năm\nNT', 'Ngày YC', 'Tháng YC', 'Năm YC', 'Từ', 'Đến', 'Nội dung công việc'];
    const sWidths = [6, 54, 9, 9, 8, 9, 9, 8, 8, 8, 52];
    wsSample.columns = sHeaders.map((h, i) => ({ header: h, width: sWidths[i] }));
    layMau.forEach((r) => {
      wsSample.addRow([
        r.stt, r.tenCongViec, r.ngayNT, r.thangNT, r.namNT,
        r.ngayYC, r.thangYC, r.namYC, r.tu, r.den, r.noiDung,
      ]);
    });
  } else if (projectKind === 'de_kfv') {
    wsSample.columns = [
      { header: 'STT', width: 6 },
      { header: 'Tên công việc', width: 64 },
      { header: 'Ngày NT', width: 9 },
      { header: 'Tháng NT', width: 9 },
      { header: 'Năm\nNT', width: 8 },
    ];
    layMau.forEach((r) => {
      wsSample.addRow([r.stt, r.tenCongViec, r.ngayNT, r.thangNT, r.namNT]);
    });
  } else {
    wsSample.columns = [
      { header: 'STT', width: 6 },
      { header: 'Tên công việc', width: 58 },
      { header: 'Vị trí ( Lý trình )', width: 30 },
      { header: 'Ngày NT', width: 9 },
      { header: 'Tháng NT', width: 9 },
      { header: 'Năm\nNT', width: 8 },
    ];
    layMau.forEach((r) => {
      wsSample.addRow([r.stt, r.tenCongViec, r.viTri, r.ngayNT, r.thangNT, r.namNT]);
    });
  }
  wsSample.eachRow((row, rowNumber) => {
    if (rowNumber === 1) {
      row.height = 30;
      row.eachCell((cell) => {
        cell.font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = headerFill;
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.border = thinBorder;
      });
    } else {
      const item = layMau[rowNumber - 2];
      const maxLen = Math.max(item?.tenCongViec?.length || 0, item?.noiDung?.length || 0);
      row.height = maxLen > 100 ? 36 : 24;
      row.eachCell((cell, colNumber) => {
        cell.font = { name: 'Times New Roman', size: 11, color: { argb: 'FF0F172A' } };
        cell.border = thinBorder;
        if (rowNumber % 2 === 1) cell.fill = zebraFill;
        const isCenter =
          projectKind === 'cong'
            ? colNumber === 1 || (colNumber >= 3 && colNumber <= 10)
            : projectKind === 'de_kfv'
              ? colNumber === 1 || colNumber >= 3
              : colNumber === 1 || colNumber >= 4;
        cell.alignment = { horizontal: isCenter ? 'center' : 'left', vertical: 'middle', wrapText: true };
      });
    }
  });

  // Sheet 4: Tổng hợp VT & Máy (DT)
  const ws3 = wb.addWorksheet('Tổng hợp VT & Máy (DT)', {
    pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws3.columns = [
    { header: '', width: 12 },
    { header: '', width: 14 },
    { header: '', width: 52 },
    { header: '', width: 12 },
    { header: '', width: 18 },
  ];
  ws3.getRow(1).values = [`BẢNG ĐỐI CHIẾU VẬT TƯ & MÁY THI CÔNG — ${projectName}`];
  ws3.mergeCells('A1:E1');
  ws3.getRow(1).height = 28;
  ws3.getCell('A1').font = { name: 'Times New Roman', size: 12, bold: true, color: { argb: 'FF1E4E79' } };
  ws3.getCell('A1').alignment = { horizontal: 'left', vertical: 'middle' };

  const headerRow3 = ws3.addRow(['Nhóm', 'Mã hiệu', 'Tên vật tư / Máy', 'Đơn vị', 'Khối lượng trong DT']);
  headerRow3.height = 26;
  headerRow3.eachCell((cell) => {
    cell.font = { name: 'Times New Roman', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = headerFill;
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = thinBorder;
  });

  const vtAll = [
    ...dt.materials.map((m) => ['Vật liệu', m.code, m.name, m.unit, m.volume]),
    ...dt.machines.map((m) => ['Máy TC', m.code, m.name, m.unit, m.volume]),
  ];
  vtAll.forEach((vals, i) => {
    const r = ws3.addRow(vals);
    r.height = 22;
    r.eachCell((cell, colNumber) => {
      cell.font = { name: 'Times New Roman', size: 11, color: { argb: 'FF0F172A' } };
      cell.border = thinBorder;
      if (i % 2 === 1) cell.fill = zebraFill;
      if (colNumber === 5) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
        cell.numFmt = '#,##0.00';
      } else if (colNumber === 1 || colNumber === 2 || colNumber === 4) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      }
    });
  });

  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export interface DrawingExtractedInfo {
  stations: string[];
  cnStations: string[];
  cStations: string[];
  kmMarkers: string[];
  suggestedLocation: string;
  suggestedSegments: string;
  estimatedEarthHeightM: number | null;
  textCount: number;
}

function buildSegmentsFromList(list: string[]): string {
  if (list.length < 4) return list.length >= 2 ? `${list[0]}-${list[list.length - 1]}` : '';
  const bucketCount = Math.min(5, Math.max(3, Math.floor(list.length / 8)));
  const segs: string[] = [];
  for (let i = 0; i < bucketCount; i++) {
    const sIdx = Math.floor((i * (list.length - 1)) / bucketCount);
    const eIdx = Math.floor(((i + 1) * (list.length - 1)) / bucketCount);
    if (eIdx > sIdx) segs.push(`${list[sIdx]}-${list[eIdx]}`);
  }
  return segs.join(', ');
}

export function extractDrawingMetadata(
  texts: string[],
  fileName = '',
  projectKind?: ProjectKind
): DrawingExtractedInfo {
  const joined = `${fileName} ${texts.join(' ')}`;

  // 1a. Tách riêng cọc CN (CN0, CN1A, ..., CN44)
  const cnMatches = joined.match(/\bCN\d+[A-Z]?\b/gi) || [];
  const cnMap = new Map<string, number>();
  for (const raw of cnMatches) {
    const up = raw.toUpperCase();
    const numMatch = up.match(/^CN(\d+)/);
    const num = numMatch ? Number(numMatch[1]) : 9999;
    if (!cnMap.has(up)) cnMap.set(up, num);
  }
  const cnStations = Array.from(cnMap.entries())
    .sort((a, b) => a[1] - b[1] || a[0].localeCompare(b[0]))
    .map(([name]) => name);

  // 1b. Tách riêng cọc C (C14, C82, ..., C340) — tránh nhầm mác bê tông C15/C20/C25 nếu chỉ có 1-2 ký hiệu lẻ
  const cMatches = joined.match(/\bC\d{1,4}[A-Z]?\b/gi) || [];
  const cMap = new Map<string, number>();
  for (const raw of cMatches) {
    const up = raw.toUpperCase();
    const numMatch = up.match(/^C(\d+)/);
    const num = numMatch ? Number(numMatch[1]) : 9999;
    if (!cMap.has(up)) cMap.set(up, num);
  }
  const cStationsRaw = Array.from(cMap.entries())
    .sort((a, b) => a[1] - b[1] || a[0].localeCompare(b[0]))
    .map(([name]) => name);
  const cStations = cStationsRaw.length >= 3 ? cStationsRaw : [];

  // 2. Tìm lý trình Km (K2+300, K26+650, K27+700...)
  const kmMatches = joined.match(/\bK{1,2}\d+\+\d+(?:\.\d+)?\b/gi) || [];
  const kmMarkers = Array.from(new Set(kmMatches.map((k) => k.toUpperCase().replace(/^KK/, 'K'))));

  // 3. Chọn đúng hệ lý trình theo loại công trình (không ép CN cho mọi loại)
  let stations: string[] = [];
  let suggestedLocation = '';
  let suggestedSegments = '';

  if (projectKind === 'diem') {
    // Điếm: chỉ dùng mốc Km (tuyệt đối không lấy cọc CN/C)
    if (kmMarkers.length >= 1) suggestedLocation = `Tại lý trình ${kmMarkers[0]}`;
  } else if (projectKind === 'cong') {
    // Cống: không dùng cột Vị trí riêng, chỉ tham khảo mốc Km nếu có
    if (kmMarkers.length >= 1) suggestedLocation = `Tại ${kmMarkers[0]}`;
  } else if (projectKind === 'de_kfv') {
    // Cứng hóa mặt đê: ưu tiên cọc C, sau đó mới đến Km hoặc CN
    if (cStations.length >= 2) {
      stations = cStations;
      suggestedLocation = `Đoạn từ ${cStations[0]} đến ${cStations[cStations.length - 1]}`;
      suggestedSegments = buildSegmentsFromList(cStations);
    } else if (kmMarkers.length >= 2) {
      suggestedLocation = `Đoạn ${kmMarkers[0]} - ${kmMarkers[kmMarkers.length - 1]}`;
    } else if (cnStations.length >= 2) {
      stations = cnStations;
      suggestedLocation = `Từ ${cnStations[0]} đến ${cnStations[cnStations.length - 1]}`;
      suggestedSegments = buildSegmentsFromList(cnStations);
    }
  } else if (projectKind === 'san_lap' || projectKind === 'ke') {
    // San lấp & Kè: chọn hệ nào có nhiều cọc thực tế hơn (C hoặc CN), fallback Km
    if (cStations.length >= cnStations.length && cStations.length >= 2) {
      stations = cStations;
      suggestedLocation = `Từ ${cStations[0]} đến ${cStations[cStations.length - 1]}`;
      suggestedSegments = buildSegmentsFromList(cStations);
    } else if (cnStations.length >= 2) {
      stations = cnStations;
      suggestedLocation = `Từ ${cnStations[0]} đến ${cnStations[cnStations.length - 1]}`;
      suggestedSegments = buildSegmentsFromList(cnStations);
    } else if (kmMarkers.length >= 2) {
      suggestedLocation = `Đoạn ${kmMarkers[0]} - ${kmMarkers[kmMarkers.length - 1]}`;
    } else if (kmMarkers.length === 1) {
      suggestedLocation = `Tại ${kmMarkers[0]}`;
    }
  } else {
    // Đê đắp áp trúc (hoặc chưa chọn): ưu tiên CN, rồi C, rồi Km
    if (cnStations.length >= 2) {
      stations = cnStations;
      suggestedLocation = `Từ ${cnStations[0]} đến ${cnStations[cnStations.length - 1]}`;
      suggestedSegments = buildSegmentsFromList(cnStations);
    } else if (cStations.length >= 2) {
      stations = cStations;
      suggestedLocation = `Đoạn từ ${cStations[0]} đến ${cStations[cStations.length - 1]}`;
      suggestedSegments = buildSegmentsFromList(cStations);
    } else if (kmMarkers.length >= 2) {
      suggestedLocation = `Đoạn ${kmMarkers[0]} - ${kmMarkers[kmMarkers.length - 1]}`;
    } else if (kmMarkers.length === 1) {
      suggestedLocation = `Tại lý trình ${kmMarkers[0]}`;
    }
  }

  // 4. Ước tính chiều cao đắp từ cao độ (+3.40 .. +6.20)
  const elevMatches = joined.match(/(?:\(\s*\+|\+)\s*(\d{1,2}\.\d{2})\b/g) || [];
  const elevs = elevMatches
    .map((m) => Number(m.replace(/[^\d.]/g, '')))
    .filter((n) => Number.isFinite(n) && n >= 0.5 && n <= 15);
  let estimatedEarthHeightM: number | null = null;
  if (elevs.length >= 2) {
    const sorted = Array.from(new Set(elevs)).sort((a, b) => a - b);
    const diff = sorted[sorted.length - 1] - sorted[0];
    if (diff >= 0.6 && diff <= 8.0) {
      estimatedEarthHeightM = Number(diff.toFixed(2));
    }
  }

  return {
    stations,
    cnStations,
    cStations,
    kmMarkers,
    suggestedLocation,
    suggestedSegments,
    estimatedEarthHeightM,
    textCount: texts.length,
  };
}

export function parseDxfTextInBrowser(raw: string): string[] {
  const lines = raw.split(/\r?\n/);
  const texts: string[] = [];
  let inTextEntity = false;
  for (let i = 0; i + 1 < lines.length; i += 2) {
    const code = lines[i].trim();
    const val = lines[i + 1].trim();
    if (code === '0') {
      inTextEntity = val === 'TEXT' || val === 'MTEXT' || val === 'ATTRIB';
    } else if (inTextEntity && (code === '1' || code === '3')) {
      const cleaned = val
        .replace(/\\[A-Za-z][^;]*;/g, ' ')
        .replace(/\\P/g, ' ')
        .replace(/[{}]/g, '')
        .replace(/\s+/g, ' ')
        .trim();
      if (cleaned) texts.push(cleaned);
    }
  }
  return texts;
}

export async function parsePdfDrawingText(buffer: ArrayBuffer): Promise<string[]> {
  const pdfjs = await import('pdfjs-dist');
  const doc = await pdfjs.getDocument({ data: buffer }).promise;
  const maxPages = Math.min(doc.numPages, 15);
  const texts: string[] = [];
  for (let p = 1; p <= maxPages; p++) {
    const page = await doc.getPage(p);
    const content = await page.getTextContent();
    const pageStr = content.items
      .map((it) => ('str' in it ? String(it.str) : ''))
      .join(' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (pageStr) texts.push(pageStr);
  }
  return texts;
}
