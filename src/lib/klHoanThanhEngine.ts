import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import { parseDtWorkbook } from './danhMucEngine';

export interface KlBreakdownRow {
  label: string;
  d?: number;
  r?: number;
  c?: number;
  f?: number;
  sl?: number;
}

export interface KlItemRow {
  name: string;
  unit: string;
  contractVol: number;
  actualVol: number;
  note?: string;
  breakdowns?: KlBreakdownRow[];
}

export interface KlSubSection {
  title: string;
  items: KlItemRow[];
}

export interface KlHangMuc {
  id: string;
  title: string;
  sourceFiles: string[];
  subSections: KlSubSection[];
  enabled?: boolean;
}

export interface KlHatMember {
  unitName: string;
  leaderName: string;
  inspectorName: string;
}

export interface KlMetaInfo {
  reportName: string;
  packageName: string;
  contractorUnit: string;
  acceptanceDateText: string;
  decisionRef: string;
  contractRef: string;
  startDateText: string;
  endDateText: string;
  investorUnit: string;
  investorMembersText: string;
  qldaUnit: string;
  qldaPerson1: string;
  qldaRole1: string;
  qldaPerson2: string;
  qldaRole2: string;
  tvgsUnit: string;
  tvgsPerson1: string;
  tvgsRole1: string;
  tvgsPerson2: string;
  tvgsRole2: string;
  tvgsPerson3: string;
  tvgsRole3: string;
  contractorSigner1: string;
  contractorRole1: string;
  contractorSigner2: string;
  contractorRole2: string;
  designUnit: string;
  designPerson1: string;
  designRole1: string;
  hatList: KlHatMember[];
}

export const DEFAULT_KL_META: KlMetaInfo = {
  reportName: 'Duy tu bảo dưỡng đê điều năm 2026, tỉnh Hưng Yên',
  packageName: 'Thi công xây dựng công trình thuộc Báo cáo kinh tế - kỹ thuật Duy tu bảo dưỡng đê điều năm 2026, tỉnh Hưng Yên',
  contractorUnit: 'Công ty Cổ phần Xây dựng Hải Phong',
  acceptanceDateText: 'ngày …… tháng …… năm 2026',
  decisionRef: 'Căn cứ Quyết định số .../QĐ-ĐĐ-QLĐĐ ngày .../.../2026 về việc phê duyệt Báo cáo kinh tế - kỹ thuật công trình',
  contractRef: 'Căn cứ Hợp đồng số .../HĐTC ngày .../.../2026 và các Phụ lục điều chỉnh hợp đồng (nếu có)',
  startDateText: 'ngày …. tháng …. năm 2026',
  endDateText: 'ngày …. tháng …. năm 2026',
  investorUnit: 'Chi cục Thủy lợi tỉnh Hưng Yên',
  investorMembersText: 'Ông: ..................... - Phó Chi cục trưởng\nÔng: ..................... - Trưởng phòng Quản lý đê điều',
  qldaUnit: 'Công ty TNHH Đầu tư xây dựng Trường Sơn 269',
  qldaPerson1: '',
  qldaRole1: 'Giám đốc',
  qldaPerson2: '',
  qldaRole2: 'Giám đốc QLDA',
  tvgsUnit: 'Công ty TNHH Tư vấn và Xây dựng Thái Hưng',
  tvgsPerson1: '',
  tvgsRole1: 'Giám đốc - Giám sát trưởng',
  tvgsPerson2: '',
  tvgsRole2: 'Giám sát viên',
  tvgsPerson3: '',
  tvgsRole3: 'Giám sát viên',
  contractorSigner1: '',
  contractorRole1: 'Giám đốc',
  contractorSigner2: '',
  contractorRole2: 'Cán bộ kỹ thuật',
  designUnit: '',
  designPerson1: '',
  designRole1: 'Giám đốc',
  hatList: [
    { unitName: 'Hạt Quản lý đê điều khu vực ...', leaderName: '', inspectorName: '' },
  ],
};

function cleanStr(v: unknown): string {
  return String(v ?? '').replace(/\s+/g, ' ').trim();
}

function round4(n: number): number {
  return Number.isFinite(n) ? Number(n.toFixed(4)) : 0;
}

function toNum(v: unknown): number {
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  let s = String(v ?? '').trim();
  if (!s) return 0;
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else {
    s = s.replace(/,/g, '.').replace(/\s+/g, '');
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}

function parseKlFallbackSheet(buffer: ArrayBuffer): { title: string; subSections: KlSubSection[] } {
  const wb = XLSX.read(buffer, { type: 'array' });
  const preferred =
    wb.SheetNames.find((n) => /cap\s*khoi\s*luong|tong\s*hop|xay\s*lap|tien\s*luong/i.test(n)) ||
    wb.SheetNames[0];
  const ws = wb.Sheets[preferred];
  if (!ws) return { title: '', subSections: [] };

  const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  let title = '';
  for (let i = 0; i < Math.min(8, rows.length); i++) {
    const line = (rows[i] || []).map((c) => cleanStr(c)).filter(Boolean).join(' ');
    if (/hạng mục|đoạn từ|công trình|điếm|đê\s+(tả|hữu)/i.test(line) && line.length > title.length) {
      title = line.replace(/^hạng mục\s*:\s*/i, '').trim();
    }
  }

  let hdrIdx = -1;
  let cStt = 0;
  let cName = 1;
  let cUnit = 2;
  let cVol = 3;
  for (let i = 0; i < Math.min(20, rows.length); i++) {
    const row = (rows[i] || []).map((c) => cleanStr(c).toLowerCase());
    const idxName = row.findIndex((c) => /hạng mục|mô tả|tên công việc|nội dung/.test(c));
    const idxUnit = row.findIndex((c) => /đơn vị|đvt/.test(c));
    const idxVol = row.findIndex((c) => /khối lượng|kl/.test(c));
    if (idxName >= 0 && (idxUnit >= 0 || idxVol >= 0)) {
      hdrIdx = i;
      cStt = Math.max(0, row.findIndex((c) => /^stt$/.test(c)));
      cName = idxName;
      if (idxUnit >= 0) cUnit = idxUnit;
      if (idxVol >= 0) cVol = idxVol;
      break;
    }
  }
  if (hdrIdx < 0) return { title, subSections: [] };

  const subSections: KlSubSection[] = [];
  let currentSub: KlSubSection = { title: '', items: [] };

  for (let i = hdrIdx + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const stt = cleanStr(r[cStt]);
    const name = cleanStr(r[cName]);
    const unit = cleanStr(r[cUnit]);
    const vol = toNum(r[cVol]);
    if (!name) continue;
    if (/^=/.test(name)) continue;

    // Tiêu đề nhóm lớn (A, B, I, II) không có đơn vị
    if (!unit && vol === 0 && (/^[A-Z]$/i.test(stt) || /^[IVX]+$/i.test(stt))) {
      if (currentSub.items.length > 0) subSections.push(currentSub);
      currentSub = { title: name.toUpperCase(), items: [] };
      continue;
    }
    if (vol > 0 && unit) {
      currentSub.items.push({
        name,
        unit,
        contractVol: vol,
        actualVol: vol,
      });
    }
  }
  if (currentSub.items.length > 0) subSections.push(currentSub);
  return { title, subSections };
}

function isMajorSectionHeader(raw: string): string | null {
  const s = raw.replace(/\s+/g, ' ').trim();
  if (!s) return null;
  if (/^(cộng|tổng cộng|tầng\s*\d+|đào đắp đất|cứng ho[aá] mặt đê)/i.test(s)) return null;
  const cleaned = s.replace(/^[A-Z]\s*[\/.]\s*/i, '').replace(/^[IVX]+\s*[\/.]\s*/i, '').trim();
  if (!cleaned) return null;
  // Các nhóm tiểu mục chuẩn trong KL hoàn thành 2026
  if (/^(A|B|C|D)\s*[\/.]\s*\S/i.test(s) && !/đào đắp|cứng ho[aá]/i.test(cleaned)) {
    return cleaned.toUpperCase();
  }
  if (
    /^(PHẦN ĐÊ|DỐC LÊN ĐÊ|PHÁ DỠ CÔNG TRÌNH CŨ|MÓNG|XÂY LẮP|MÁI|HOÀN THIỆN|CỬA|THOÁT NƯỚC MÁI|MÁI TÔN.*|BẬC LÊN XUỐNG|SÂN|MÁI ĐÁ XÂY|ĐIỆN|KHỐI LƯỢNG PHỤC VỤ THI CÔNG|BIỂN BÁO.*)$/i.test(
      cleaned
    )
  ) {
    return cleaned.toUpperCase();
  }
  return null;
}

function parseDtWithSections(buffer: ArrayBuffer): { title: string; subSections: KlSubSection[] } {
  const wb = XLSX.read(buffer, { type: 'array' });
  const candidates = [
    ...wb.SheetNames.filter((n) => /^(du\s*toan\s*xd|dự\s*toán\s*xd|công\s*trình|cong\s*trinh)$/i.test(n.trim())),
    ...wb.SheetNames.filter((n) => /^(du\s*toan|dự\s*toán|tien\s*luong|tiên\s*lượng)$/i.test(n.trim())),
    ...wb.SheetNames.filter((n) => /du\s*toan|dự\s*toán|tien\s*luong|tiên\s*lượng|công\s*trình/i.test(n) && !/bia|bìa|th\s|tong\s*hop|tl/i.test(n)),
  ];

  let sheetName = '';
  let rows: unknown[][] = [];
  let title = '';
  let hdrIdx = -1;
  let cStt = 1;
  let cCode = 3;
  let cName = 5;
  let cUnit = 6;
  let cVol = 7;

  for (const cand of candidates) {
    const ws = wb.Sheets[cand];
    if (!ws) continue;
    const candRows = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    for (let i = 0; i < Math.min(25, candRows.length); i++) {
      const lower = (candRows[i] || []).map((c) => cleanStr(c).toLowerCase());
      const idxName = lower.findIndex((c) => /nội dung công việc|tên công việc|danh mục công/.test(c));
      const idxUnit = lower.findIndex((c) => /^đơn vị|^đvt/.test(c));
      const idxVol = lower.findIndex((c) => /khối lượng/.test(c));
      if (idxName >= 0 && idxUnit >= 0 && idxVol >= 0) {
        sheetName = cand;
        rows = candRows;
        hdrIdx = i;
        cStt = Math.max(0, lower.findIndex((c) => /^stt$/.test(c)));
        cCode = Math.max(0, lower.findIndex((c) => /mã hiệu/.test(c)));
        cName = idxName;
        cUnit = idxUnit;
        cVol = idxVol;
        break;
      }
    }
    if (hdrIdx >= 0) break;
  }

  if (sheetName && hdrIdx >= 0) {
    for (let i = 0; i < Math.min(hdrIdx, 6); i++) {
      const line = (rows[i] || []).map((c) => cleanStr(c)).filter(Boolean).join(' ');
      if (/cấp công trình|công trình dân dụng/i.test(line)) continue;
      if (/hạng mục|đoạn từ|điếm|đê\s+(tả|hữu)|đường hành lang|phát quang|biển ranh/i.test(line)) {
        const cleanedLine = line.replace(/^hạng mục\s*:\s*/i, '').replace(/\s*\d+\s*công trình.*$/i, '').trim();
        if (cleanedLine.length > title.length) title = cleanedLine;
      }
    }
  }

  if (hdrIdx < 0) {
    const dt = parseDtWorkbook(buffer);
    return {
      title: dt.projectName,
      subSections:
        dt.works.length > 0
          ? [
              {
                title: 'PHẦN CHÍNH',
                items: dt.works.map((w) => ({
                  name: w.name,
                  unit: w.unit,
                  contractVol: w.volume,
                  actualVol: w.volume,
                })),
              },
            ]
          : [],
    };
  }

  const subSections: KlSubSection[] = [];
  let currentSub: KlSubSection = { title: 'PHẦN CHÍNH', items: [] };

  for (let i = hdrIdx + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const stt = cleanStr(r[cStt]);
    const code = cleanStr(r[cCode]);
    const name = cleanStr(r[cName]);
    const unit = cleanStr(r[cUnit]);
    const vol = toNum(r[cVol]);
    if (!name) continue;
    if (/^\[?\d+\]?$/.test(name)) continue;

    if (!code && !stt && !unit && vol === 0) {
      const major = isMajorSectionHeader(name);
      if (major) {
        // "MÁI" nằm dưới IV/ HOÀN THIỆN (Điếm) vẫn thuộc nhóm HOÀN THIỆN, không tách thành MÁI của phần xây lắp
        if (major === 'MÁI' && currentSub.title === 'HOÀN THIỆN') continue;
        if (currentSub.items.length > 0) subSections.push(currentSub);
        currentSub = { title: major, items: [] };
      }
      continue;
    }

    if (vol > 0 && unit && (code || /^\d+$/.test(stt))) {
      currentSub.items.push({
        name,
        unit,
        contractVol: vol,
        actualVol: vol,
      });
    }
  }
  if (currentSub.items.length > 0) subSections.push(currentSub);

  return { title, subSections };
}

function parseFormulaFactors(expr: string, fallbackTotal: number): KlBreakdownRow[] {
  const s = expr.replace(/^=/, '').trim();
  if (!s || !/[\d]/.test(s)) {
    return fallbackTotal ? [{ label: '  - Theo bảng khối lượng bản vẽ', d: fallbackTotal }] : [];
  }
  // Tách các số hạng cộng (không nằm trong ngoặc)
  const terms: string[] = [];
  let depth = 0;
  let cur = '';
  for (const ch of s) {
    if (ch === '(') depth++;
    if (ch === ')') depth = Math.max(0, depth - 1);
    if (ch === '+' && depth === 0) {
      if (cur.trim()) terms.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  if (cur.trim()) terms.push(cur.trim());

  const out: KlBreakdownRow[] = [];
  for (const term of terms) {
    const parts = term.split('*').map((p) => p.trim()).filter(Boolean);
    const nums: number[] = [];
    for (const p of parts) {
      const divM = p.match(/^([^/]+)\/(\d+(?:[.,]\d+)?)$/);
      if (divM) {
        const numPart = divM[1].replace(/[()]/g, '').trim();
        const den = Number(divM[2].replace(',', '.'));
        if (numPart.includes('+')) {
          const sumVal = numPart.split('+').reduce((a, b) => a + (Number(b.trim().replace(',', '.')) || 0), 0);
          if (den) nums.push(Number((sumVal / den).toFixed(4)));
        } else {
          const v = Number(numPart.replace(',', '.'));
          if (Number.isFinite(v) && den) {
            nums.push(round4(v));
            nums.push(round4(1 / den));
          }
        }
      } else {
        const v = Number(p.replace(/[()]/g, '').replace(',', '.'));
        if (Number.isFinite(v)) nums.push(round4(v));
      }
    }
    if (nums.length > 0) {
      if (nums.some((n) => n === 0)) continue;
      // Nếu là dạng F * L * 0.5 (như =0,68*5/2) thì xếp vào Dài=5, F=0.68, SL=0.5 cho đúng chuẩn cột
      if (nums.length === 3 && Math.abs(nums[2] - 0.5) < 0.001 && nums[1] > nums[0]) {
        out.push({
          label: '  - Theo kích thước bản vẽ',
          d: nums[1],
          f: nums[0],
          sl: nums[2],
        });
      } else {
        out.push({
          label: '  - Theo kích thước bản vẽ',
          d: nums[0] !== undefined ? round4(nums[0]) : undefined,
          r: nums[1] !== undefined ? round4(nums[1]) : undefined,
          c: nums[2] !== undefined ? round4(nums[2]) : undefined,
          f: nums[3] !== undefined ? round4(nums[3]) : undefined,
          sl: nums[4] !== undefined ? round4(nums[4]) : undefined,
        });
      }
    }
  }
  if (out.length === 0 && fallbackTotal) {
    out.push({ label: '  - Theo bảng khối lượng bản vẽ', d: fallbackTotal });
  }
  return out;
}

interface KlBreakdownEntry {
  title: string;
  total: number;
  rows: KlBreakdownRow[];
}

function extractKlBreakdowns(buffer: ArrayBuffer): KlBreakdownEntry[] {
  const wb = XLSX.read(buffer, { type: 'array' });
  const entries: KlBreakdownEntry[] = [];

  // 1. Đọc phần TỔNG HỢP KHỐI LƯỢNG trong sheet KL BV (nếu có)
  const klBvName = wb.SheetNames.find((n) => /kl\s*bv/i.test(n));
  if (klBvName && wb.Sheets[klBvName]) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[klBvName], { header: 1, defval: '' });
    const startIdx = rows.findIndex((r) => r.some((c) => /tổng hợp khối lượng/i.test(cleanStr(c))));
    if (startIdx >= 0) {
      let current: KlBreakdownEntry | null = null;
      for (let i = startIdx + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        const c1 = cleanStr(r[1]);
        const c2 = cleanStr(r[2]);
        const vol = toNum(r[6]);
        const expr = cleanStr(r[8]);
        if (!c2) continue;
        if (/^\d+$/.test(c1)) {
          if (current && current.rows.length > 0) entries.push(current);
          current = { title: c2, total: vol, rows: [] };
        } else if (c1 === '-' && current) {
          if (vol === 0 && !expr) continue;
          if (expr && expr.startsWith('=')) {
            const parsed = parseFormulaFactors(expr, vol);
            parsed.forEach((p, idx) => {
              current!.rows.push({
                ...p,
                label: idx === 0 ? `  - ${c2}` : `  - ${c2} (tiếp)`,
              });
            });
          } else {
            current.rows.push({ label: `  - ${c2}`, d: round4(vol) });
          }
        }
      }
      if (current && current.rows.length > 0) entries.push(current);
    }
  }

  // 2. Đọc các dòng công thức =... ngay dưới đầu việc ở sheet Cap khoi luong
  const capName = wb.SheetNames.find((n) => /cap\s*khoi\s*luong/i.test(n));
  if (capName && wb.Sheets[capName]) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[capName], { header: 1, defval: '' });
    for (let i = 0; i < rows.length - 1; i++) {
      const r = rows[i] || [];
      const stt = cleanStr(r[0]);
      const name = cleanStr(r[1]);
      const vol = toNum(r[3]);
      const nextR = rows[i + 1] || [];
      const nextExpr = cleanStr(nextR[1]);
      if ((/^\d+$/.test(stt) || stt === '*') && name && nextExpr.startsWith('=')) {
        const parsed = parseFormulaFactors(nextExpr, vol);
        if (parsed.length > 0) {
          entries.push({ title: name, total: vol, rows: parsed });
        }
      }
    }
  }

  // 3. Đọc bảng BẢNG KHỐI LƯỢNG DỐC trong sheet doc (nếu có)
  const docName = wb.SheetNames.find((n) => /^doc$/i.test(n.trim()));
  if (docName && wb.Sheets[docName]) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[docName], { header: 1, defval: '' });
    const batThaoRows: KlBreakdownRow[] = [];
    const dapDatRows: KlBreakdownRow[] = [];
    const trongCoRows: KlBreakdownRow[] = [];
    let batThaoSum = 0;
    let dapDatSum = 0;
    let trongCoSum = 0;
    let curSlope = '';

    for (let i = 6; i < rows.length; i++) {
      const r = rows[i] || [];
      const stt = cleanStr(r[0]);
      const name = cleanStr(r[1]);
      if (/^tổng/i.test(stt) || /tổng hợp khối lượng/i.test(name)) break;
      if (/^\d+$/.test(stt) && name) curSlope = name;
      const kc = toNum(r[2]);
      const fBt = toNum(r[3]);
      const wBt = toNum(r[4]);
      const fDap = toNum(r[5]);
      const wDap = toNum(r[6]);
      const fCo = toNum(r[7]);
      const wCo = toNum(r[8]);
      if (kc > 0) {
        const lbl = curSlope ? `  - ${curSlope}${name && name !== curSlope ? ` (${name})` : ''}` : `  - ${name || 'Theo chiều dài dốc'}`;
        if (fBt > 0 && wBt > 0) {
          batThaoRows.push({ label: lbl, d: round4(kc), f: round4(fBt), sl: 1 });
          batThaoSum += wBt;
        }
        if (fDap > 0 && wDap > 0) {
          dapDatRows.push({ label: lbl, d: round4(kc), f: round4(fDap), sl: 1 });
          dapDatSum += wDap;
        }
        if (fCo > 0 && wCo > 0) {
          trongCoRows.push({ label: lbl, d: round4(kc), f: round4(fCo), sl: 1 });
          trongCoSum += wCo;
        }
      }
    }
    if (batThaoRows.length > 0) entries.push({ title: 'Đào bạt thảo mái dốc', total: round4(batThaoSum), rows: batThaoRows });
    if (dapDatRows.length > 0) entries.push({ title: 'Đắp đất mái dốc', total: round4(dapDatSum), rows: dapDatRows });
    if (trongCoRows.length > 0) entries.push({ title: 'Trồng cỏ mái dốc', total: round4(trongCoSum), rows: trongCoRows });
  }

  return entries;
}

function normWorkMatch(s: string): string {
  return s
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function attachKlBreakdowns(subSections: KlSubSection[], entries: KlBreakdownEntry[]) {
  if (entries.length === 0) return;
  for (const sub of subSections) {
    for (const item of sub.items) {
      if (item.breakdowns && item.breakdowns.length > 0) continue;
      const factor = item.unit.toLowerCase().startsWith('100') ? 100 : item.unit.toLowerCase().startsWith('10') ? 10 : 1;
      const targetVol = item.contractVol * factor;
      const nItem = normWorkMatch(item.name);

      let best: KlBreakdownEntry | null = null;
      let bestScore = 0;
      for (const e of entries) {
        if (e.total <= 0) continue;
        const diffRatio = Math.abs(e.total - targetVol) / Math.max(targetVol, 0.001);
        if (diffRatio > 0.03) continue; // phải khớp khối lượng (sai số < 3%)
        const nE = normWorkMatch(e.title);
        const words = nE.split(' ').filter((w) => w.length >= 2);
        const hit = words.filter((w) => nItem.includes(w)).length;
        const score = hit / Math.max(words.length, 1);
        if (score > bestScore && score >= 0.35) {
          bestScore = score;
          best = e;
        }
      }
      if (best) {
        const bdSum = best.rows.reduce(
          (acc, bd) => acc + (bd.d ?? 1) * (bd.r ?? 1) * (bd.c ?? 1) * (bd.f ?? 1) * (bd.sl ?? 1),
          0
        );
        if (Math.abs(bdSum - targetVol) / Math.max(targetVol, 0.001) <= 0.03) {
          item.breakdowns = best.rows;
        }
      }
    }
  }
}

function enrichCrossItemBreakdowns(subSections: KlSubSection[]) {
  const unitFactor = (u: string) => {
    const s = u.toLowerCase().replace(/\s+/g, '');
    return s.startsWith('100') ? 100 : s.startsWith('10') ? 10 : 1;
  };
  for (const sub of subSections) {
    const items = sub.items;
    const findVol = (re: RegExp) => {
      const it = items.find((x) => re.test(x.name));
      return it ? round4(it.contractVol * unitFactor(it.unit)) : 0;
    };
    const vBatThao = findVol(/đào bạt thảo|đào san đất/i);
    const vHaCap = findVol(/đào hạ cấp|đào xúc đất.*cấp ii/i);
    const vKhuon = findVol(/đào khuôn|đào nền đường/i);
    const vDap = findVol(/đắp.*đất|đắp áp trúc/i);
    const vKhaiThacCo = findVol(/khai thác cỏ|dẫy cỏ/i);
    const btncItem = items.find((x) => /rải thảm.*bê tông nhựa|btnc/i.test(x.name));

    for (const item of items) {
      if (item.breakdowns && item.breakdowns.length > 0) continue;
      const target = round4(item.contractVol * unitFactor(item.unit));
      if (target <= 0) continue;

      if (/^mua đất/i.test(item.name) && vDap > 0) {
        const rows: KlBreakdownRow[] = [{ label: '  - Khối lượng đắp đất (×1,13)', d: vDap, f: 1.13 }];
        if (vHaCap > 0) rows.push({ label: '  - Trừ tận dụng 90% đất đào hạ cấp', d: vHaCap, f: 1.017, sl: -1 });
        if (vKhuon > 0) rows.push({ label: '  - Trừ tận dụng 90% đất đào khuôn', d: vKhuon, f: 1.017, sl: -1 });
        const calc = rows.reduce((s, r) => s + (r.d ?? 1) * (r.r ?? 1) * (r.c ?? 1) * (r.f ?? 1) * (r.sl ?? 1), 0);
        if (Math.abs(calc - target) / target <= 0.02) {
          item.breakdowns = rows;
          continue;
        }
      }

      if (/vận chuyển đất.*cấp\s*i\b/i.test(item.name) && vBatThao > 0 && Math.abs(vBatThao - target) / target <= 0.02) {
        item.breakdowns = [{ label: '  - Đất đào bạt thảo mái đê', d: vBatThao, sl: 1 }];
        continue;
      }

      if (/vận chuyển đất.*cấp\s*ii\b/i.test(item.name) && (vHaCap > 0 || vKhuon > 0)) {
        const rows: KlBreakdownRow[] = [];
        if (vHaCap > 0) rows.push({ label: '  - 10% đất đào hạ cấp không tận dụng', d: vHaCap, f: 0.1 });
        if (vKhuon > 0) rows.push({ label: '  - 10% đất đào khuôn không tận dụng', d: vKhuon, f: 0.1 });
        const calc = rows.reduce((s, r) => s + (r.d ?? 1) * (r.f ?? 1), 0);
        if (rows.length > 0 && Math.abs(calc - target) / target <= 0.03) {
          item.breakdowns = rows;
          continue;
        }
      }

      if (/vận chuyển cỏ/i.test(item.name) && vKhaiThacCo > 0 && Math.abs(vKhaiThacCo * 0.03 - target) / target <= 0.05) {
        item.breakdowns = [{ label: '  - Diện tích khai thác cỏ × dày 3cm', d: vKhaiThacCo, c: 0.03, sl: 1 }];
        continue;
      }

      if (/tưới.*dính bám|nhũ tương/i.test(item.name) && btncItem) {
        const btncTarget = round4(btncItem.contractVol * unitFactor(btncItem.unit));
        if (Math.abs(btncTarget - target) / target <= 0.02) {
          if (btncItem.breakdowns && btncItem.breakdowns.length > 0) {
            item.breakdowns = btncItem.breakdowns.map((b) => ({ ...b }));
          } else {
            item.breakdowns = [{ label: '  - Theo diện tích mặt đường BTNC', d: btncTarget, sl: 1 }];
          }
          continue;
        }
      }

      const thickM = item.name.match(/dày\s*(\d+(?:[.,]\d+)?)\s*cm/i);
      if (/cấp phối đá dăm/i.test(item.name) && thickM && btncItem) {
        const thick = Number(thickM[1].replace(',', '.')) / 100;
        const btncArea = round4(btncItem.contractVol * unitFactor(btncItem.unit));
        if (thick > 0 && Math.abs(btncArea * thick - target) / target <= 0.02) {
          item.breakdowns = [{ label: `  - Theo diện tích mặt đường × dày ${thickM[1]}cm`, d: btncArea, c: thick, sl: 1 }];
          continue;
        }
      }
    }
  }
}

export function parseFilesToHangMuc(files: { name: string; buffer: ArrayBuffer }[]): KlHangMuc {
  const mergedSubs: KlSubSection[] = [];
  const allBreakdowns: KlBreakdownEntry[] = [];
  let bestTitle = '';

  const cleanTitle = (raw: string, fallbackName: string): string => {
    const t = raw.replace(/^hạng mục\s*:\s*/i, '').trim();
    if (t && !/^báo cáo (kinh tế|kt-kt)/i.test(t)) return t;
    return fallbackName.replace(/\.[^.]+$/, '').replace(/^(dtvc|dt|kl)\s*[\d.]*\s*/i, '').trim();
  };

  for (const f of files) {
    const isKlFile = /(^|\b|\s|\.)kl\b/i.test(f.name) && !/^dt/i.test(f.name);
    if (!isKlFile) {
      const parsed = parseDtWithSections(f.buffer);
      if (parsed.title && parsed.title.length > bestTitle.length) bestTitle = parsed.title;
      for (const sub of parsed.subSections) {
        const existing = mergedSubs.find((s) => s.title === sub.title);
        if (existing) {
          existing.items.push(...sub.items);
        } else {
          mergedSubs.push({ title: sub.title, items: [...sub.items] });
        }
      }
      continue;
    }
    allBreakdowns.push(...extractKlBreakdowns(f.buffer));
    const klParsed = parseKlFallbackSheet(f.buffer);
    if (klParsed.title && (!bestTitle || klParsed.title.length > bestTitle.length)) {
      bestTitle = klParsed.title;
    }
    if (mergedSubs.length === 0 && klParsed.subSections.length > 0) {
      mergedSubs.push(...klParsed.subSections);
    }
  }

  attachKlBreakdowns(mergedSubs, allBreakdowns);
  enrichCrossItemBreakdowns(mergedSubs);

  const finalTitle = cleanTitle(bestTitle, files[0]?.name || 'Hạng mục mới');
  return {
    id: `hm_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    title: finalTitle.toUpperCase(),
    sourceFiles: files.map((f) => f.name),
    subSections: mergedSubs,
    enabled: true,
  };
}

export function parseFolderToHangMucs(
  files: { name: string; relativePath: string; buffer: ArrayBuffer }[]
): KlHangMuc[] {
  const excelFiles = files.filter(
    (f) =>
      /\.(xlsx|xlsm|xls)$/i.test(f.name) &&
      !/^~\$/.test(f.name) &&
      !/^(tmđt|tmdt|kl hoàn thành|kl hoan thanh)/i.test(f.name)
  );

  // Gom file theo thư mục con hạng mục
  const folderMap = new Map<string, { name: string; relativePath: string; buffer: ArrayBuffer }[]>();
  for (const f of excelFiles) {
    const parts = f.relativePath.replace(/\\/g, '/').split('/').filter(Boolean);
    const folderKey = parts.length >= 2 ? parts[parts.length - 2] : '__root__';
    const arr = folderMap.get(folderKey) || [];
    arr.push(f);
    folderMap.set(folderKey, arr);
  }

  const sortedFolders = Array.from(folderMap.entries()).sort((a, b) => {
    const na = Number(a[0].match(/^(\d+)/)?.[1] ?? 999);
    const nb = Number(b[0].match(/^(\d+)/)?.[1] ?? 999);
    return na !== nb ? na - nb : a[0].localeCompare(b[0], 'vi');
  });

  const result: KlHangMuc[] = [];
  for (const [folderName, list] of sortedFolders) {
    if (folderName === '__root__' && sortedFolders.length > 1) continue;

    // Phân loại DT chính, DTVC đất, và KL
    const dtVcs = list.filter((f) => /dtvc|vc\s*dat|vc\s*đất/i.test(f.name));
    const dtMains = list.filter(
      (f) => !dtVcs.includes(f) && (/^(\d+\.)*\s*dt/i.test(f.name) || /^\d+\.\d+\.dt/i.test(f.name) || /khái toán/i.test(f.name))
    );
    const klFiles = list.filter((f) => /(^|\b|\s|\.)kl\b/i.test(f.name) && !dtMains.includes(f) && !dtVcs.includes(f));

    if (dtMains.length > 0) {
      dtMains.sort((a, b) => a.name.localeCompare(b.name, 'vi'));
      dtMains.forEach((dtFile) => {
        const tagMatch = dtFile.name.match(/(\d+\.\d+)/);
        let matchingKl = tagMatch
          ? klFiles.filter((k) => k.name.includes(tagMatch[1]))
          : [];
        if (matchingKl.length === 0 && dtMains.length === 1 && klFiles.length > 0) {
          matchingKl = klFiles;
        }
        // Không gộp DTVC đất vào bảng KL hoàn thành vì trong KL hoàn thành 2026.xlsx chỉ lấy đầu việc từ DT chính
        const bundle = [dtFile, ...matchingKl];
        const hm = parseFilesToHangMuc(bundle.map((x) => ({ name: x.name, buffer: x.buffer })));
        if (hm.subSections.some((s) => s.items.length > 0)) {
          result.push(hm);
        }
      });
    } else if (klFiles.length > 0) {
      for (const kf of klFiles) {
        const hm = parseFilesToHangMuc([{ name: kf.name, buffer: kf.buffer }]);
        if (hm.subSections.some((s) => s.items.length > 0)) {
          result.push(hm);
        }
      }
    }
  }

  return result;
}

export async function exportKlHoanThanhWorkbook(
  hangMucs: KlHangMuc[],
  meta: KlMetaInfo
): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'ThủyLợi Desk';

  const thinBorder: Partial<ExcelJS.Borders> = {
    top: { style: 'thin', color: { argb: 'FF000000' } },
    left: { style: 'thin', color: { argb: 'FF000000' } },
    bottom: { style: 'thin', color: { argb: 'FF000000' } },
    right: { style: 'thin', color: { argb: 'FF000000' } },
  };
  const fontBase: Partial<ExcelJS.Font> = { name: 'Times New Roman', size: 11 };
  const fontBold: Partial<ExcelJS.Font> = { name: 'Times New Roman', size: 11, bold: true };
  const fontItalic: Partial<ExcelJS.Font> = { name: 'Times New Roman', size: 11, italic: true };
  const headerFill: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEEEEE' } };

  const mergeCenter = (ws: ExcelJS.Worksheet, row: number, text: string, bold = false, size = 11, italic = false) => {
    ws.mergeCells(row, 1, row, 6);
    const cell = ws.getCell(row, 1);
    cell.value = text;
    cell.font = { name: 'Times New Roman', size, bold, italic };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  };

  const mergeLeft = (ws: ExcelJS.Worksheet, row: number, text: string, bold = false, italic = false) => {
    ws.mergeCells(row, 1, row, 6);
    const cell = ws.getCell(row, 1);
    cell.value = text;
    cell.font = { name: 'Times New Roman', size: 11, bold, italic };
    cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
  };

  const addPersonPair = (ws: ExcelJS.Worksheet, row: number, name: string, role: string) => {
    ws.mergeCells(row, 1, row, 2);
    ws.mergeCells(row, 3, row, 6);
    const c1 = ws.getCell(row, 1);
    const c2 = ws.getCell(row, 3);
    c1.value = ` - Ông: ${name || '……………………………'}`;
    c2.value = `Chức vụ: ${role || '……………………………'}`;
    c1.font = fontBase;
    c2.font = fontBase;
  };

  const addSignatureBlock = (ws: ExcelJS.Worksheet, startRow: number, pairs: [string, string][]): number => {
    let r = startRow;
    for (const [left, right] of pairs) {
      if (left) {
        const cL = ws.getCell(r, 2);
        cL.value = left;
        cL.font = fontBold;
        cL.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      }
      if (right) {
        ws.mergeCells(r, 3, r, 6);
        const cR = ws.getCell(r, 3);
        cR.value = right;
        cR.font = fontBold;
        cR.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      }
      ws.getRow(r).height = 30;
      r += 7;
    }
    return r;
  };

  // ==================== SHEET 1: KL công trình hoàn thành ====================
  const ws1 = wb.addWorksheet('KL công trình hoàn thành', {
    pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws1.columns = [
    { width: 9 },
    { width: 48 },
    { width: 11 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
  ];

  let r1 = 1;
  mergeCenter(ws1, r1++, 'CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM', true, 12);
  mergeCenter(ws1, r1++, 'Độc lập - Tự do - Hạnh phúc', true, 11);
  r1++;
  mergeCenter(ws1, r1++, 'BIÊN BẢN', true, 13);
  mergeCenter(ws1, r1++, 'NGHIỆM THU KHỐI LƯỢNG XÂY LẮP HOÀN THÀNH', true, 13);
  r1++;
  mergeCenter(ws1, r1++, `Báo cáo kinh tế - kỹ thuật: ${meta.reportName}`, true, 11);
  mergeCenter(ws1, r1++, `Gói thầu: ${meta.packageName}`, true, 11);
  if (meta.contractorUnit) {
    mergeCenter(ws1, r1++, `(Phần việc do ${meta.contractorUnit} thực hiện)`, false, 11, true);
  }
  r1++;
  mergeLeft(ws1, r1++, `Hôm nay, ${meta.acceptanceDateText}, tại hiện trường công trình, thành phần tham gia nghiệm thu gồm:`);
  mergeLeft(ws1, r1++, 'I. Thành phần tham gia nghiệm thu:', true);

  let sttParty = 1;
  mergeLeft(ws1, r1++, `${sttParty++}. Đại diện đơn vị tư vấn quản lý dự án: ${meta.qldaUnit}`, true);
  addPersonPair(ws1, r1++, meta.qldaPerson1, meta.qldaRole1);
  if (meta.qldaPerson2 || meta.qldaRole2) addPersonPair(ws1, r1++, meta.qldaPerson2, meta.qldaRole2);

  mergeLeft(ws1, r1++, `${sttParty++}. Đại diện đơn vị giám sát thi công: ${meta.tvgsUnit}`, true);
  addPersonPair(ws1, r1++, meta.tvgsPerson1, meta.tvgsRole1);
  if (meta.tvgsPerson2 || meta.tvgsRole2) addPersonPair(ws1, r1++, meta.tvgsPerson2, meta.tvgsRole2);
  if (meta.tvgsPerson3 || meta.tvgsRole3) addPersonPair(ws1, r1++, meta.tvgsPerson3, meta.tvgsRole3);

  mergeLeft(ws1, r1++, `${sttParty++}. Đại diện đơn vị thi công: ${meta.contractorUnit}`, true);
  addPersonPair(ws1, r1++, meta.contractorSigner1, meta.contractorRole1);
  if (meta.contractorSigner2 || meta.contractorRole2) addPersonPair(ws1, r1++, meta.contractorSigner2, meta.contractorRole2);

  for (const hat of meta.hatList) {
    if (!hat.unitName.trim()) continue;
    mergeLeft(ws1, r1++, `${sttParty++}. Đại diện ${hat.unitName}`, true);
    addPersonPair(ws1, r1++, hat.leaderName, 'Hạt trưởng');
    addPersonPair(ws1, r1++, hat.inspectorName, 'Kiểm soát viên đê điều');
  }

  mergeLeft(ws1, r1++, 'II. Nội dung:', true);
  mergeLeft(ws1, r1++, '1. Các căn cứ:', true);
  mergeLeft(ws1, r1++, '- Căn cứ Luật Xây dựng hiện hành và các văn bản hướng dẫn thi hành;');
  if (meta.decisionRef) mergeLeft(ws1, r1++, `- ${meta.decisionRef};`);
  if (meta.contractRef) mergeLeft(ws1, r1++, `- ${meta.contractRef};`);
  mergeLeft(ws1, r1++, '- Căn cứ Hồ sơ thiết kế được phê duyệt, các biên bản nghiệm thu công việc xây dựng, nhật ký thi công và kết quả thi công thực tế tại hiện trường.');
  r1++;
  mergeLeft(ws1, r1++, '2. Khối lượng thi công hoàn thành được nghiệm thu:', true);

  // Tạo sẵn map vị trí dòng trên sheet 'Diễn toán ' để sheet 1 liên kết E = 'Diễn toán '!I{row} và F = MIN(D, E)
  const unitFactorOf = (u: string): number => {
    const s = u.toLowerCase().replace(/\s+/g, '');
    if (s.startsWith('100')) return 100;
    if (s.startsWith('10')) return 10;
    return 1;
  };
  const dienToanRowMap = new Map<string, number>();
  let dtSimRow = 7;
  const activeHangMucs = hangMucs.filter((hm) => hm.enabled !== false);
  activeHangMucs.forEach((hm, hmIdx) => {
    dtSimRow++; // Hạng mục row
    hm.subSections.forEach((sub, subIdx) => {
      const showSubHeader = hm.subSections.length > 1 || (sub.title && sub.title !== 'PHẦN CHÍNH');
      if (showSubHeader) dtSimRow++;
      sub.items.forEach((item, itIdx) => {
        dienToanRowMap.set(`${hmIdx}-${subIdx}-${itIdx}`, dtSimRow);
        const bdCount = item.breakdowns && item.breakdowns.length > 0 ? item.breakdowns.length : 1;
        dtSimRow += 1 + bdCount; // 1 dòng đầu việc + N dòng diễn giải D..H
      });
    });
  });

  const calcRowHeight = (text: string, colWidth: number, minH = 20): number =>
    Math.max(minH, Math.ceil(Math.max(1, text.length) / Math.max(20, colWidth - 4)) * 16 + 4);

  const writeVolumeTable = (ws: ExcelJS.Worksheet, startRow: number): number => {
    const col2Width = Number(ws.getColumn(2).width) || 42;
    let r = startRow;
    ws.mergeCells(r, 1, r + 1, 1);
    ws.mergeCells(r, 2, r + 1, 2);
    ws.mergeCells(r, 3, r + 1, 3);
    ws.mergeCells(r, 4, r, 6);

    ws.getCell(r, 1).value = 'STT';
    ws.getCell(r, 2).value = 'Mô tả công việc';
    ws.getCell(r, 3).value = 'Đơn vị tính';
    ws.getCell(r, 4).value = 'Khối lượng';
    ws.getCell(r + 1, 4).value = 'Hợp đồng đã ký';
    ws.getCell(r + 1, 5).value = 'Thi công thực tế';
    ws.getCell(r + 1, 6).value = 'Chấp nhận nghiệm thu';

    for (let rr = r; rr <= r + 1; rr++) {
      ws.getRow(rr).height = 24;
      for (let cc = 1; cc <= 6; cc++) {
        const cell = ws.getCell(rr, cc);
        cell.font = fontBold;
        cell.fill = headerFill;
        cell.border = thinBorder;
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      }
    }
    r += 2;

    activeHangMucs.forEach((hm, hmIdx) => {
      const hmNo = hmIdx + 1;
      const hmTitle = `HẠNG MỤC: ${hm.title}`;
      ws.getCell(r, 1).value = hmNo;
      ws.getCell(r, 2).value = hmTitle;
      ws.getRow(r).height = calcRowHeight(hmTitle, col2Width, 22);
      for (let cc = 1; cc <= 6; cc++) {
        const cell = ws.getCell(r, cc);
        cell.font = fontBold;
        cell.border = thinBorder;
        cell.alignment = { horizontal: cc === 1 ? 'center' : 'left', vertical: 'middle', wrapText: true };
      }
      r++;

      hm.subSections.forEach((sub, subIdx) => {
        const showSubHeader = hm.subSections.length > 1 || (sub.title && sub.title !== 'PHẦN CHÍNH');
        if (showSubHeader) {
          ws.getCell(r, 1).value = `${hmNo}.${subIdx + 1}`;
          ws.getCell(r, 2).value = sub.title;
          ws.getRow(r).height = calcRowHeight(sub.title, col2Width, 20);
          for (let cc = 1; cc <= 6; cc++) {
            const cell = ws.getCell(r, cc);
            cell.font = fontBold;
            cell.border = thinBorder;
            cell.alignment = { horizontal: cc === 1 ? 'center' : 'left', vertical: 'middle', wrapText: true };
          }
          r++;
        }

        sub.items.forEach((item, itIdx) => {
          const sttStr = showSubHeader ? `${hmNo}.${subIdx + 1}.${itIdx + 1}` : `${hmNo}.${itIdx + 1}`;
          const dtRow = dienToanRowMap.get(`${hmIdx}-${subIdx}-${itIdx}`);
          const cVol = round4(item.contractVol);
          const aVol = round4(item.actualVol);
          ws.getCell(r, 1).value = sttStr;
          ws.getCell(r, 2).value = item.name;
          ws.getCell(r, 3).value = item.unit;
          ws.getCell(r, 4).value = cVol;
          ws.getCell(r, 5).value = dtRow
            ? { formula: `'Diễn toán '!I${dtRow}`, result: aVol }
            : { formula: `D${r}`, result: cVol };
          ws.getCell(r, 6).value = { formula: `MIN(D${r}:E${r})`, result: round4(Math.min(cVol, aVol)) };
          ws.getRow(r).height = calcRowHeight(item.name, col2Width, 20);
          dienToanRowMap.set(`sheet1-${hmIdx}-${subIdx}-${itIdx}`, r);

          for (let cc = 1; cc <= 6; cc++) {
            const cell = ws.getCell(r, cc);
            cell.font = fontBase;
            cell.border = thinBorder;
            if (cc >= 4) {
              cell.numFmt = '#,##0.000';
              cell.alignment = { horizontal: 'right', vertical: 'middle' };
            } else if (cc === 1 || cc === 3) {
              cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
            } else {
              cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
            }
          }
          r++;
        });
      });
    });

    return r;
  };

  r1 = writeVolumeTable(ws1, r1);
  r1++;
  mergeLeft(ws1, r1++, '3. Chất lượng thi công:', true);
  mergeLeft(ws1, r1++, '- Đảm bảo chất lượng theo hồ sơ thiết kế được duyệt và yêu cầu kỹ thuật công trình;');
  mergeLeft(ws1, r1++, '- Đảm bảo đúng quy trình, quy phạm hiện hành.');
  mergeLeft(ws1, r1++, '4. Các ý kiến khác: Không có.', true);
  mergeLeft(ws1, r1++, 'III. Kết luận:', true);
  mergeLeft(ws1, r1++, '- Đồng ý nghiệm thu khối lượng xây lắp hoàn thành nêu trên.');
  mergeLeft(ws1, r1++, '- Biên bản được các bên thống nhất thông qua và ký tên dưới đây./.');
  r1++;

  const hatPairs: [string, string][] = [];
  const validHats = meta.hatList.filter((h) => h.unitName.trim());
  for (let i = 0; i < validHats.length; i += 2) {
    hatPairs.push([
      validHats[i]?.unitName.toUpperCase() || '',
      validHats[i + 1]?.unitName.toUpperCase() || '',
    ]);
  }
  addSignatureBlock(ws1, r1, [
    ['ĐẠI DIỆN TƯ VẤN QLDA', 'ĐƠN VỊ TƯ VẤN GIÁM SÁT'],
    ['ĐẠI DIỆN ĐƠN VỊ THI CÔNG', hatPairs[0]?.[0] || ''],
    ...(hatPairs[0]?.[1] ? ([[hatPairs[0][1], hatPairs[1]?.[0] || '']] as [string, string][]) : []),
    ...hatPairs.slice(hatPairs[0]?.[1] ? 1 : 1),
  ]);

  // ==================== SHEET 2: Diễn toán  (Bảng diễn tính 10 cột chuẩn HSTT) ====================
  const ws2 = wb.addWorksheet('Diễn toán ', {
    views: [{ state: 'frozen', xSplit: 2, ySplit: 6 }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws2.columns = [
    { width: 9 },
    { width: 44 },
    { width: 10 },
    { width: 11 },
    { width: 10 },
    { width: 11 },
    { width: 12 },
    { width: 10 },
    { width: 15 },
    { width: 15 },
  ];
  const mergeCenter10 = (row: number, text: string, bold = false, size = 11, italic = false) => {
    ws2.mergeCells(row, 1, row, 10);
    const cell = ws2.getCell(row, 1);
    cell.value = text;
    cell.font = { name: 'Times New Roman', size, bold, italic };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  };
  mergeCenter10(1, 'BẢNG DIỄN TÍNH KHỐI LƯỢNG HOÀN THÀNH', true, 13);
  mergeCenter10(2, `Báo cáo kinh tế - kỹ thuật: ${meta.reportName}`, true, 11);
  mergeCenter10(3, `Nhà thầu: ${meta.contractorUnit ? `Phần việc do ${meta.contractorUnit} thực hiện` : meta.packageName}`, false, 11, true);

  ws2.mergeCells(5, 1, 6, 1);
  ws2.mergeCells(5, 2, 6, 2);
  ws2.mergeCells(5, 3, 6, 3);
  ws2.mergeCells(5, 4, 5, 8);
  ws2.mergeCells(5, 9, 6, 9);
  ws2.mergeCells(5, 10, 6, 10);
  ws2.getCell(5, 1).value = 'Số TT';
  ws2.getCell(5, 2).value = 'Tên công việc';
  ws2.getCell(5, 3).value = 'Đơn vị';
  ws2.getCell(5, 4).value = 'Diễn tính';
  ws2.getCell(6, 4).value = 'Dài (m)';
  ws2.getCell(6, 5).value = 'Rộng (m)';
  ws2.getCell(6, 6).value = 'Cao/dày (m)';
  ws2.getCell(6, 7).value = 'F/TLR/hệ số';
  ws2.getCell(6, 8).value = 'Số lượng';
  ws2.getCell(5, 9).value = 'Khối lượng thực hiện';
  ws2.getCell(5, 10).value = 'Khối lượng theo thiết kế';

  const subSectionFill: ExcelJS.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDEBF7' } };
  for (let rr = 5; rr <= 6; rr++) {
    ws2.getRow(rr).height = 22;
    for (let cc = 1; cc <= 10; cc++) {
      const cell = ws2.getCell(rr, cc);
      cell.font = fontBold;
      cell.fill = headerFill;
      cell.border = thinBorder;
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  }

  let r2 = 7;
  const ws2Col2Width = Number(ws2.getColumn(2).width) || 42;
  activeHangMucs.forEach((hm, hmIdx) => {
    const hmNo = hmIdx + 1;
    const hmTitle = `HẠNG MỤC: ${hm.title}`;
    ws2.getCell(r2, 1).value = hmNo;
    ws2.getCell(r2, 2).value = hmTitle;
    ws2.getRow(r2).height = calcRowHeight(hmTitle, ws2Col2Width, 22);
    for (let cc = 1; cc <= 10; cc++) {
      const cell = ws2.getCell(r2, cc);
      cell.font = fontBold;
      cell.fill = subSectionFill;
      cell.border = thinBorder;
      cell.alignment = { horizontal: cc === 1 ? 'center' : 'left', vertical: 'middle', wrapText: true };
    }
    r2++;

    hm.subSections.forEach((sub, subIdx) => {
      const showSubHeader = hm.subSections.length > 1 || (sub.title && sub.title !== 'PHẦN CHÍNH');
      if (showSubHeader) {
        ws2.getCell(r2, 1).value = `${hmNo}.${subIdx + 1}`;
        ws2.getCell(r2, 2).value = sub.title;
        ws2.getRow(r2).height = calcRowHeight(sub.title, ws2Col2Width, 20);
        for (let cc = 1; cc <= 10; cc++) {
          const cell = ws2.getCell(r2, cc);
          cell.font = fontBold;
          cell.fill = subSectionFill;
          cell.border = thinBorder;
          cell.alignment = { horizontal: cc === 1 ? 'center' : 'left', vertical: 'middle', wrapText: true };
        }
        r2++;
      }

      sub.items.forEach((item, itIdx) => {
        const s1Row = dienToanRowMap.get(`sheet1-${hmIdx}-${subIdx}-${itIdx}`);
        const factor = unitFactorOf(item.unit);
        const cVol = round4(item.contractVol);
        const aVol = round4(item.actualVol);
        const bdRows: KlBreakdownRow[] =
          item.breakdowns && item.breakdowns.length > 0
            ? item.breakdowns
            : [{ label: '  - Diễn giải theo hồ sơ thiết kế / đo đạc thực tế', d: round4(aVol * factor), sl: 1 }];
        const subStart = r2 + 1;
        const subEnd = r2 + bdRows.length;

        ws2.getCell(r2, 1).value = s1Row ? { formula: `'KL công trình hoàn thành'!A${s1Row}`, result: `${hmNo}.${itIdx + 1}` } : `${hmNo}.${itIdx + 1}`;
        ws2.getCell(r2, 2).value = s1Row ? { formula: `'KL công trình hoàn thành'!B${s1Row}`, result: item.name } : item.name;
        ws2.getCell(r2, 3).value = s1Row ? { formula: `'KL công trình hoàn thành'!C${s1Row}`, result: item.unit } : item.unit;
        ws2.getCell(r2, 9).value = {
          formula: factor > 1 ? `ROUND(SUM(I${subStart}:I${subEnd})/${factor},4)` : `ROUND(SUM(I${subStart}:I${subEnd}),4)`,
          result: aVol,
        };
        ws2.getCell(r2, 10).value = s1Row
          ? { formula: `'KL công trình hoàn thành'!D${s1Row}`, result: cVol }
          : cVol;
        ws2.getRow(r2).height = calcRowHeight(item.name, ws2Col2Width, 20);

        for (let cc = 1; cc <= 10; cc++) {
          const cell = ws2.getCell(r2, cc);
          cell.font = fontBold;
          cell.border = thinBorder;
          if (cc >= 9) {
            cell.numFmt = '#,##0.0000';
            cell.alignment = { horizontal: 'right', vertical: 'middle' };
          } else if (cc === 1 || cc === 3) {
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
          } else {
            cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          }
        }
        r2++;

        // Các dòng diễn tính Dài / Rộng / Cao / Hệ số / Số lượng lấy từ file KL
        for (const bd of bdRows) {
          ws2.getCell(r2, 2).value = bd.label;
          if (bd.d !== undefined) ws2.getCell(r2, 4).value = bd.d;
          if (bd.r !== undefined) ws2.getCell(r2, 5).value = bd.r;
          if (bd.c !== undefined) ws2.getCell(r2, 6).value = bd.c;
          if (bd.f !== undefined) ws2.getCell(r2, 7).value = bd.f;
          if (bd.sl !== undefined) ws2.getCell(r2, 8).value = bd.sl;
          const prod = (bd.d ?? 1) * (bd.r ?? 1) * (bd.c ?? 1) * (bd.f ?? 1) * (bd.sl ?? 1);
          ws2.getCell(r2, 9).value = { formula: `PRODUCT(D${r2}:H${r2})`, result: round4(prod) };
          ws2.getRow(r2).height = calcRowHeight(bd.label, ws2Col2Width, 18);
          for (let cc = 1; cc <= 10; cc++) {
            const cell = ws2.getCell(r2, cc);
            cell.font = fontBase;
            cell.border = thinBorder;
            if (cc >= 4) {
              cell.numFmt = '#,##0.0000';
              cell.alignment = { horizontal: 'right', vertical: 'middle' };
            } else {
              cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
            }
          }
          r2++;
        }
      });
    });
  });

  r2 += 2;
  addSignatureBlock(ws2, r2, hatPairs);

  // ==================== SHEET 3: Công trình hoàn thành ====================
  const ws3 = wb.addWorksheet('Công trình hoàn thành', {
    pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws3.columns = [
    { width: 9 },
    { width: 48 },
    { width: 11 },
    { width: 14 },
    { width: 14 },
    { width: 14 },
  ];
  let r3 = 1;
  mergeCenter(ws3, r3++, 'CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM', true, 12);
  mergeCenter(ws3, r3++, 'Độc lập - Tự do - Hạnh phúc', true, 11);
  r3++;
  mergeCenter(ws3, r3++, 'BIÊN BẢN', true, 13);
  mergeCenter(ws3, r3++, 'NGHIỆM THU CÔNG TRÌNH HOÀN THÀNH', true, 13);
  r3++;
  mergeCenter(ws3, r3++, `Báo cáo kinh tế - kỹ thuật: ${meta.reportName}`, true, 11);
  mergeCenter(ws3, r3++, `Gói thầu: ${meta.packageName}`, true, 11);
  if (meta.contractorUnit) {
    mergeCenter(ws3, r3++, `(Phần việc do ${meta.contractorUnit} thực hiện)`, false, 11, true);
  }
  r3++;
  mergeLeft(ws3, r3++, `Hôm nay, ${meta.acceptanceDateText}, tại hiện trường công trình, thành phần tham gia nghiệm thu gồm:`);
  mergeLeft(ws3, r3++, 'I. Thành phần tham gia nghiệm thu:', true);

  let stt3 = 1;
  mergeLeft(ws3, r3++, `${stt3++}. Đại diện Chủ đầu tư: ${meta.investorUnit}`, true);
  for (const line of meta.investorMembersText.split(/\r?\n/).map((s) => s.trim()).filter(Boolean)) {
    const parts = line.split(/\s*-\s*/);
    const name = parts[0]?.replace(/^ông\s*:\s*/i, '').trim() || '';
    const role = parts[1]?.replace(/^chức vụ\s*:\s*/i, '').trim() || '';
    addPersonPair(ws3, r3++, name, role);
  }

  mergeLeft(ws3, r3++, `${stt3++}. Đại diện đơn vị tư vấn quản lý dự án: ${meta.qldaUnit}`, true);
  addPersonPair(ws3, r3++, meta.qldaPerson1, meta.qldaRole1);
  if (meta.qldaPerson2 || meta.qldaRole2) addPersonPair(ws3, r3++, meta.qldaPerson2, meta.qldaRole2);

  mergeLeft(ws3, r3++, `${stt3++}. Đại diện đơn vị giám sát thi công: ${meta.tvgsUnit}`, true);
  addPersonPair(ws3, r3++, meta.tvgsPerson1, meta.tvgsRole1);
  if (meta.tvgsPerson2 || meta.tvgsRole2) addPersonPair(ws3, r3++, meta.tvgsPerson2, meta.tvgsRole2);
  if (meta.tvgsPerson3 || meta.tvgsRole3) addPersonPair(ws3, r3++, meta.tvgsPerson3, meta.tvgsRole3);

  mergeLeft(ws3, r3++, `${stt3++}. Đại diện đơn vị thi công: ${meta.contractorUnit}`, true);
  addPersonPair(ws3, r3++, meta.contractorSigner1, meta.contractorRole1);
  if (meta.contractorSigner2 || meta.contractorRole2) addPersonPair(ws3, r3++, meta.contractorSigner2, meta.contractorRole2);

  if (meta.designUnit || meta.designPerson1) {
    mergeLeft(ws3, r3++, `${stt3++}. Đại diện đơn vị tư vấn thiết kế: ${meta.designUnit || '……………………………'}`, true);
    addPersonPair(ws3, r3++, meta.designPerson1, meta.designRole1);
  }

  for (const hat of validHats) {
    mergeLeft(ws3, r3++, `${stt3++}. Đại diện ${hat.unitName}`, true);
    addPersonPair(ws3, r3++, hat.leaderName, 'Hạt trưởng');
    addPersonPair(ws3, r3++, hat.inspectorName, 'Kiểm soát viên đê điều');
  }

  mergeLeft(ws3, r3++, 'II. Nội dung:', true);
  mergeLeft(ws3, r3++, '1. Các căn cứ:', true);
  mergeLeft(ws3, r3++, '- Căn cứ Luật Xây dựng hiện hành và các văn bản hướng dẫn thi hành;');
  if (meta.decisionRef) mergeLeft(ws3, r3++, `- ${meta.decisionRef};`);
  if (meta.contractRef) mergeLeft(ws3, r3++, `- ${meta.contractRef};`);
  mergeLeft(ws3, r3++, '- Căn cứ quá trình thi công xây dựng, nhật ký thi công công trình, các biên bản nghiệm thu và hồ sơ hoàn công đã được hội đồng kiểm tra.');
  mergeLeft(ws3, r3++, '2. Về tiến độ công trình:', true);
  mergeLeft(ws3, r3++, `Ngày khởi công: ${meta.startDateText}.   Ngày hoàn thành: ${meta.endDateText}.`);
  mergeLeft(ws3, r3++, '3. Chất lượng công trình: Đảm bảo chất lượng công trình và yêu cầu thiết kế thi công phê duyệt, đủ điều kiện nghiệm thu hoàn thành công trình.', false);
  mergeLeft(ws3, r3++, '4. Các ý kiến khác: Không.');
  mergeLeft(ws3, r3++, '5. Khối lượng công trình hoàn thành: Hội đồng thống nhất khối lượng như Biên bản nghiệm thu khối lượng xây lắp hoàn thành.', false);
  mergeLeft(ws3, r3++, 'III. Kết luận:', true);
  mergeLeft(ws3, r3++, '- Chấp nhận nghiệm thu hoàn thành công trình theo nội dung trên.');
  mergeLeft(ws3, r3++, '- Yêu cầu đơn vị thi công thực hiện bảo hành công trình theo quy định.');
  r3++;

  addSignatureBlock(ws3, r3, [
    ['', 'ĐẠI DIỆN CHỦ ĐẦU TƯ'],
    ['ĐẠI DIỆN TƯ VẤN QLDA', 'ĐƠN VỊ TƯ VẤN GIÁM SÁT'],
    ['ĐẠI DIỆN ĐƠN VỊ THI CÔNG', 'ĐƠN VỊ TƯ VẤN THIẾT KẾ'],
    ...hatPairs,
  ]);

  // Unused fontItalic suppression
  void fontItalic;

  const buffer = await wb.xlsx.writeBuffer();
  return new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
