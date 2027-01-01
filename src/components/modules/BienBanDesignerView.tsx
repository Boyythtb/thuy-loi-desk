import { useMemo, useState } from 'react';
import {
  ArrowLeft,
  Calendar,
  CheckCircle2,
  ClipboardList,
  CloudRain,
  Download,
  FileSpreadsheet,
  FileText,
  Layers,
  Lock,
  Plus,
  Sparkles,
  Upload,
} from 'lucide-react';
import {
  exportDanhMucWorkbook,
  extractDrawingMetadata,
  generateDanhMucAndNhatKy,
  mergeParsedDtSummaries,
  parseDtWorkbook,
  parseDxfTextInBrowser,
  parsePdfDrawingText,
  syncNhatKyAndLayMauFromList,
  type DanhMucRow,
  type DrawingExtractedInfo,
  type LayMauRow,
  type NhatKyRow,
  type ParsedDtSummary,
  type ProjectKind,
} from '../../lib/danhMucEngine';
import {
  DEFAULT_WORD_META,
  generateNhatKyWordDocx,
  generatePhieuAndBbntWordDocx,
  parseDanhMucExcel,
  type WordExportMeta,
} from '../../lib/wordExportEngine';

import {
  DEFAULT_KL_META,
  exportKlHoanThanhWorkbook,
  parseFilesToHangMuc,
  parseFolderToHangMucs,
  type KlHangMuc,
  type KlMetaInfo,
} from '../../lib/klHoanThanhEngine';

type DesignerToolId = 'hub' | 'danh_muc_dt' | 'nhat_ky_thi_cong' | 'tron_bien_ban_word' | 'kl_hoan_thanh';

interface Props {
  notify: (msg: string, type?: 'success' | 'warning' | 'info') => void;
}

interface ToolCardSpec {
  id: string;
  title: string;
  subtitle: string;
  badge: string;
  ready: boolean;
  icon: 'spreadsheet' | 'diary' | 'word' | 'sluice';
}

const TOOL_CARDS: ToolCardSpec[] = [
  {
    id: 'danh_muc_dt',
    title: 'Tạo Danh mục Biên bản từ DT & Bản vẽ',
    subtitle: 'Đọc file Dự toán (Eta / GXD) + Bản vẽ, lọc mục KL=0; hỗ trợ đủ 3 form Đê (19 cột), Điếm (12 cột), Cống/Đập (11 cột) kèm Nhật ký & tab Lấy mẫu.',
    badge: 'Đang hoạt động',
    ready: true,
    icon: 'spreadsheet',
  },
  {
    id: 'nhat_ky_thi_cong',
    title: 'Xuất Nhật ký thi công chi tiết',
    subtitle: 'Từ file Danh mục đã kiểm tra → tự động sinh file Word Nhật ký thi công từng ngày theo đúng mẫu chuẩn.',
    badge: 'Đang hoạt động',
    ready: true,
    icon: 'diary',
  },
  {
    id: 'tron_bien_ban_word',
    title: 'Trộn Phiếu YC & Biên bản Nghiệm thu (Word)',
    subtitle: 'Lấy dữ liệu từ sheet List biên bản để xuất hàng loạt Phiếu YCNT + Biên bản Nghiệm thu CVXD (.docx).',
    badge: 'Đang hoạt động',
    ready: true,
    icon: 'word',
  },
  {
    id: 'kl_hoan_thanh',
    title: 'Tổng hợp KL Hoàn thành & Diễn toán cả năm',
    subtitle: 'Gom nhiều bộ file KL / DT của từng hạng mục + Thông tin gói thầu & các Hạt QLĐĐ → xuất Excel 3 sheet chuẩn mẫu.',
    badge: 'Mới • 3 sheet',
    ready: true,
    icon: 'spreadsheet',
  },
];

function enumerateDays(startIso: string, endIso: string): string[] {
  const s = new Date(`${startIso}T00:00:00`);
  const e = new Date(`${endIso}T00:00:00`);
  if (Number.isNaN(s.getTime()) || Number.isNaN(e.getTime()) || s > e) return [];
  const res: string[] = [];
  const cur = new Date(s);
  let guard = 0;
  while (cur <= e && guard < 400) {
    const y = cur.getFullYear();
    const m = String(cur.getMonth() + 1).padStart(2, '0');
    const d = String(cur.getDate()).padStart(2, '0');
    res.push(`${y}-${m}-${d}`);
    cur.setDate(cur.getDate() + 1);
    guard++;
  }
  return res;
}

function shortDateLabel(iso: string): string {
  const [, m, d] = iso.split('-');
  return `${d}/${m}`;
}

export function BienBanDesignerView({ notify }: Props) {
  const [activeTool, setActiveTool] = useState<DesignerToolId>('hub');

  // State cho công cụ Tạo Danh mục từ DT + Bản vẽ
  const [projectKind, setProjectKind] = useState<ProjectKind>('de');
  const [dtEntries, setDtEntries] = useState<{ fileName: string; summary: ParsedDtSummary }[]>([]);
  const [dtFileName, setDtFileName] = useState('');
  const [cadFileName, setCadFileName] = useState('');
  const [cadParsing, setCadParsing] = useState(false);
  const [cadInfo, setCadInfo] = useState<DrawingExtractedInfo | null>(null);
  const [cadInputMode, setCadInputMode] = useState<'auto' | 'manual'>('auto');
  const [parsedDt, setParsedDt] = useState<ParsedDtSummary | null>(null);

  const [projectName, setProjectName] = useState('');
  const [locationDefault, setLocationDefault] = useState('');
  const [startDate, setStartDate] = useState('2026-10-12');
  const [endDate, setEndDate] = useState('2026-12-25');
  const [rainDates, setRainDates] = useState<string[]>([]);
  const [quickRainText, setQuickRainText] = useState('');

  // Thông số đắp đất (cho Đê)
  const [earthHeightM, setEarthHeightM] = useState(2.7);
  const [manualLayerCm, setManualLayerCm] = useState<number>(() => {
    try {
      const v = Number(localStorage.getItem('tl_manual_layer_cm'));
      return Number.isFinite(v) && v >= 10 && v <= 30 ? v : 15;
    } catch {
      return 15;
    }
  });
  const [machineLayerCm, setMachineLayerCm] = useState<number>(() => {
    try {
      const v = Number(localStorage.getItem('tl_machine_layer_cm'));
      return Number.isFinite(v) && v >= 15 && v <= 50 ? v : 30;
    } catch {
      return 30;
    }
  });
  const [segmentsText, setSegmentsText] = useState('');
  // Thông số đúc cấu kiện, ép cọc & đắp mang cống (cho Cống / Đập)
  const [precastBatches, setPrecastBatches] = useState(4);
  const [pileDrivingDays, setPileDrivingDays] = useState(3);
  const [culvertBackfillHeightM, setCulvertBackfillHeightM] = useState(3.0);

  const updateManualLayerCm = (val: number) => {
    const clean = Number.isFinite(val) && val >= 10 ? val : 15;
    setManualLayerCm(clean);
    try { localStorage.setItem('tl_manual_layer_cm', String(clean)); } catch { /* ignore */ }
  };
  const updateMachineLayerCm = (val: number) => {
    const clean = Number.isFinite(val) && val >= 15 ? val : 30;
    setMachineLayerCm(clean);
    try { localStorage.setItem('tl_machine_layer_cm', String(clean)); } catch { /* ignore */ }
  };

  // Kết quả xem trước
  const [previewTab, setPreviewTab] = useState<'bb' | 'nk' | 'lm' | 'vt'>('bb');
  const [listBienBan, setListBienBan] = useState<DanhMucRow[]>([]);
  const [nhatKy, setNhatKy] = useState<NhatKyRow[]>([]);
  const [layMau, setLayMau] = useState<LayMauRow[]>([]);
  const [stats, setStats] = useState<{ workDays: number; rainDays: number } | null>(null);

  // State cho Ô 2 & Ô 3 (Xuất Word Nhật ký & Phiếu YC + BBNT)
  const [wordSourceName, setWordSourceName] = useState('');
  const [wordListBB, setWordListBB] = useState<DanhMucRow[]>([]);
  const [wordNhatKy, setWordNhatKy] = useState<NhatKyRow[]>([]);
  const [customDocxName, setCustomDocxName] = useState('');
  const [customDocxBuf, setCustomDocxBuf] = useState<ArrayBuffer | null>(null);
  const [wordBusy, setWordBusy] = useState(false);
  const [wordMeta, setWordMeta] = useState<WordExportMeta>(() => {
    try {
      const saved = localStorage.getItem('tl_word_export_meta_v2');
      return saved ? { ...DEFAULT_WORD_META, ...JSON.parse(saved) } : DEFAULT_WORD_META;
    } catch {
      return DEFAULT_WORD_META;
    }
  });

  // State cho Ô 4: Tổng hợp KL Hoàn thành & Diễn toán cả năm
  const [klHangMucs, setKlHangMucs] = useState<KlHangMuc[]>([]);
  const [klBusy, setKlBusy] = useState(false);
  const [klMeta, setKlMeta] = useState<KlMetaInfo>(() => {
    try {
      const saved = localStorage.getItem('tl_kl_hoan_thanh_meta_v1');
      return saved ? { ...DEFAULT_KL_META, ...JSON.parse(saved) } : DEFAULT_KL_META;
    } catch {
      return DEFAULT_KL_META;
    }
  });

  const updateKlMeta = <K extends keyof KlMetaInfo>(field: K, value: KlMetaInfo[K]) => {
    setKlMeta((prev) => {
      const next = { ...prev, [field]: value };
      try {
        localStorage.setItem('tl_kl_hoan_thanh_meta_v1', JSON.stringify(next));
      } catch {}
      return next;
    });
  };

  const handleUploadHangMucBundle = async (files: FileList | null, targetIndex?: number) => {
    if (!files || files.length === 0) return;
    try {
      const loaded = await Promise.all(
        Array.from(files).map(async (f) => ({ name: f.name, buffer: await f.arrayBuffer() }))
      );
      const parsed = parseFilesToHangMuc(loaded);
      const itemCount = parsed.subSections.reduce((s, sub) => s + sub.items.length, 0);
      if (itemCount === 0) {
        notify('Không đọc được đầu việc có khối lượng > 0 từ bộ file vừa chọn.', 'warning');
        return;
      }
      setKlHangMucs((prev) => {
        if (targetIndex !== undefined && prev[targetIndex]) {
          const next = [...prev];
          next[targetIndex] = parsed;
          return next;
        }
        return [...prev, parsed];
      });
      notify(`Đã nạp Hạng mục "${parsed.title}" (${itemCount} đầu việc).`, 'success');
    } catch (err) {
      notify(`Lỗi đọc file KL/DT: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    }
  };

  const handleQuickMultiHangMuc = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    try {
      const added: KlHangMuc[] = [];
      for (const f of Array.from(files)) {
        const parsed = parseFilesToHangMuc([{ name: f.name, buffer: await f.arrayBuffer() }]);
        const itemCount = parsed.subSections.reduce((s, sub) => s + sub.items.length, 0);
        if (itemCount > 0) added.push(parsed);
      }
      if (added.length === 0) {
        notify('Không đọc được đầu việc có khối lượng > 0 từ các file đã chọn.', 'warning');
        return;
      }
      setKlHangMucs((prev) => [...prev, ...added]);
      notify(`Đã tự tách & nạp ${added.length} Hạng mục mới.`, 'success');
    } catch (err) {
      notify(`Lỗi đọc hàng loạt file: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    }
  };

  const handleFolderUploadForKl = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    try {
      const excelEntries: { name: string; relativePath: string; buffer: ArrayBuffer }[] = [];
      for (const f of Array.from(files)) {
        if (!/\.(xlsx|xlsm|xls)$/i.test(f.name) || /^~\$/.test(f.name)) continue;
        excelEntries.push({
          name: f.name,
          relativePath: (f as File & { webkitRelativePath?: string }).webkitRelativePath || f.name,
          buffer: await f.arrayBuffer(),
        });
      }
      const parsedHms = parseFolderToHangMucs(excelEntries);
      if (parsedHms.length === 0) {
        notify('Không tìm thấy file Dự toán / Khối lượng hợp lệ trong thư mục này.', 'warning');
        return;
      }
      setKlHangMucs(parsedHms);
      const totalWorks = parsedHms.reduce(
        (s, hm) => s + hm.subSections.reduce((a, b) => a + b.items.length, 0),
        0
      );
      notify(`Đã quét thư mục và nạp ${parsedHms.length} Hạng mục (${totalWorks} đầu việc)! Bỏ tích những hạng mục bạn không thực hiện nếu cần.`, 'success');
    } catch (err) {
      notify(`Lỗi đọc thư mục: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    }
  };

  const handleExportKlExcel = async () => {
    const selectedHms = klHangMucs.filter((hm) => hm.enabled !== false);
    if (selectedHms.length === 0) {
      notify('Hãy chọn ít nhất 1 Hạng mục (tích chọn) trước khi xuất.', 'warning');
      return;
    }
    setKlBusy(true);
    try {
      const blob = await exportKlHoanThanhWorkbook(selectedHms, klMeta);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      const safeName = (klMeta.reportName || 'KL_hoan_thanh').replace(/[\\/:*?"<>|]/g, '_').slice(0, 50);
      a.download = `KL hoan thanh - ${safeName}.xlsx`;
      a.click();
      URL.revokeObjectURL(url);
      notify('Đã xuất file Excel 3 sheet (KL hoàn thành + Diễn toán + Công trình hoàn thành)!', 'success');
    } catch (err) {
      notify(`Lỗi xuất Excel KL hoàn thành: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    } finally {
      setKlBusy(false);
    }
  };

  const updateWordMeta = (field: keyof WordExportMeta, value: string) => {
    setWordMeta((prev) => {
      const next = { ...prev, [field]: value };
      try {
        localStorage.setItem('tl_word_export_meta_v2', JSON.stringify(next));
      } catch {}
      return next;
    });
  };

  const syncParsedExcelWithDates = (
    bb: DanhMucRow[],
    nk: NhatKyRow[],
    fallbackLoc = 'Tại công trình'
  ): { bb: DanhMucRow[]; nk: NhatKyRow[]; lm: LayMauRow[]; didAutoSync: boolean } => {
    const parseToIso = (dStr: string): string | null => {
      const m = dStr.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (!m) return null;
      return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
    };
    const partsToVn = (d: number | '', m: number | '', y: number | ''): string => {
      const dn = Number(d);
      const mn = Number(m);
      const yn = Number(y);
      if (!dn || !mn || !yn) return '';
      return `${String(dn).padStart(2, '0')}/${String(mn).padStart(2, '0')}/${yn}`;
    };

    const hadExplicitStartEnd = bb.some((r) => Boolean(parseToIso(r.ngayBatDau) && parseToIso(r.ngayKetThuc)));
    // Nếu file Excel chỉ có List bien ban (chưa có sheet Nhật ký hoặc chưa có cột Ngày bắt đầu/kết thúc), tự suy ngày từ Ngày NT / Ngày YC
    const filledBB: DanhMucRow[] = bb.map((r) => {
      const ntVn = partsToVn(r.ngayNT, r.thangNT, r.namNT);
      const ycVn = partsToVn(r.ngayYC, r.thangYC, r.namYC);
      const endStr = parseToIso(r.ngayKetThuc) ? r.ngayKetThuc : ntVn;
      let startStr = parseToIso(r.ngayBatDau) ? r.ngayBatDau : '';
      if (!startStr) {
        const isoYc = parseToIso(ycVn);
        const isoEnd = parseToIso(endStr);
        startStr = isoYc && isoEnd && isoYc <= isoEnd ? ycVn : endStr;
      }
      return {
        ...r,
        ngayBatDau: startStr || r.ngayBatDau,
        ngayKetThuc: endStr || r.ngayKetThuc,
      };
    });

    const needSynthNhatKy = nk.length === 0 && filledBB.length > 0;
    if (!hadExplicitStartEnd && !needSynthNhatKy) {
      return { bb, nk, lm: [], didAutoSync: false };
    }

    const allIsos: string[] = [];
    for (const r of filledBB) {
      const s = parseToIso(r.ngayBatDau);
      const e = parseToIso(r.ngayKetThuc);
      if (s) allIsos.push(s);
      if (e) allIsos.push(e);
    }
    for (const d of nk) {
      allIsos.push(`${d.namNT}-${String(d.thangNT).padStart(2, '0')}-${String(d.ngayNT).padStart(2, '0')}`);
    }
    if (allIsos.length === 0) {
      return { bb, nk, lm: [], didAutoSync: false };
    }
    allIsos.sort();
    const minIso = allIsos[0] || startDate;
    const maxIso = allIsos[allIsos.length - 1] || endDate;
    const rainIsos = nk
      .filter((d) => d.isRain)
      .map((d) => `${d.namNT}-${String(d.thangNT).padStart(2, '0')}-${String(d.ngayNT).padStart(2, '0')}`);

    const synced = syncNhatKyAndLayMauFromList(filledBB, minIso, maxIso, rainIsos, fallbackLoc);
    return { bb: synced.listBienBan, nk: synced.nhatKy, lm: synced.layMau, didAutoSync: true };
  };

  const handleLoadDanhMucForWord = async (file: File | null | undefined) => {
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const parsed = parseDanhMucExcel(buf);
      if (parsed.listBienBan.length === 0 && parsed.nhatKy.length === 0) {
        notify('Không đọc được sheet List bien ban hoặc Nhật ký trong file Excel này.', 'warning');
        return;
      }
      const synced = syncParsedExcelWithDates(parsed.listBienBan, parsed.nhatKy, locationDefault || 'Tại công trình');
      setWordSourceName(file.name);
      setWordListBB(synced.bb);
      setWordNhatKy(synced.nk);
      notify(
        synced.didAutoSync
          ? `Đã nạp ${synced.bb.length} mục biên bản & tự động đồng bộ lại ${synced.nk.length} ngày Nhật ký theo Ngày bắt đầu → Ngày kết thúc trong file Excel!`
          : `Đã nạp ${parsed.listBienBan.length} mục biên bản & ${parsed.nhatKy.length} ngày nhật ký.`,
        'success'
      );
    } catch (err) {
      notify(`Lỗi đọc file Danh mục: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    }
  };

  const handleReloadEditedExcelInDesigner = async (file: File | null | undefined) => {
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const parsed = parseDanhMucExcel(buf);
      if (parsed.listBienBan.length === 0) {
        notify('Không tìm thấy dữ liệu trong sheet List bien ban của file Excel này.', 'warning');
        return;
      }
      const synced = syncParsedExcelWithDates(parsed.listBienBan, parsed.nhatKy, locationDefault || 'Tại công trình');
      setListBienBan(synced.bb);
      setNhatKy(synced.nk);
      setLayMau(synced.lm);
      setPreviewTab('nk');
      notify(
        synced.didAutoSync
          ? `Đã đọc file ${file.name} & tự động chạy lại ${synced.nk.length} ngày Nhật ký + ${synced.lm.length} Lấy mẫu theo List bien ban!`
          : `Đã nạp ${synced.bb.length} dòng từ ${file.name}.`,
        'success'
      );
    } catch (err) {
      notify(`Lỗi đọc file Excel: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    }
  };

  const handleUseCurrentDanhMuc = () => {
    if (listBienBan.length === 0 && nhatKy.length === 0) {
      notify('Chưa có Danh mục nào được tạo ở Ô 1 trong phiên này.', 'warning');
      return;
    }
    setWordSourceName(`Danh mục hiện tại (${projectName || 'vừa tạo'})`);
    setWordListBB(listBienBan);
    setWordNhatKy(nhatKy);
    if (projectName) updateWordMeta('projectTitle', projectName);
    notify(`Đã lấy ${listBienBan.length} mục biên bản & ${nhatKy.length} ngày nhật ký từ Ô 1.`, 'success');
  };

  const handleExportWordDoc = async (mode: 'nhat_ky' | 'phieu_bbnt') => {
    const targetNK = wordNhatKy.length > 0 ? wordNhatKy : nhatKy;
    const targetBB = wordListBB.length > 0 ? wordListBB : listBienBan;
    if (mode === 'nhat_ky' && targetNK.length === 0) {
      notify('Chưa có dữ liệu Nhật ký. Hãy nạp file Danh mục (.xlsx) hoặc tạo ở Ô 1 trước.', 'warning');
      return;
    }
    if (mode === 'phieu_bbnt' && targetBB.length === 0) {
      notify('Chưa có dữ liệu List biên bản. Hãy nạp file Danh mục (.xlsx) hoặc tạo ở Ô 1 trước.', 'warning');
      return;
    }
    setWordBusy(true);
    try {
      let tplBuf = customDocxBuf;
      if (!tplBuf) {
        const tplUrl = mode === 'nhat_ky' ? './templates/nhat_ky_thi_cong.docx' : './templates/phieu_yc_bbnt.docx';
        const resp = await fetch(tplUrl);
        if (!resp.ok) throw new Error(`Không tải được file mẫu mặc định (${resp.status}).`);
        tplBuf = await resp.arrayBuffer();
      }
      const blob =
        mode === 'nhat_ky'
          ? await generateNhatKyWordDocx(tplBuf, targetNK, wordMeta)
          : await generatePhieuAndBbntWordDocx(tplBuf, targetBB, wordMeta);

      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = mode === 'nhat_ky' ? 'Nhat_ky_thi_cong_hoan_chinh.docx' : 'Phieu_YCNT_va_BBNT_CVXD.docx';
      a.click();
      URL.revokeObjectURL(url);
      notify('Đã xuất file Word (.docx) thành công!', 'success');
    } catch (err) {
      notify(`Lỗi xuất Word: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    } finally {
      setWordBusy(false);
    }
  };

  const allRangeDays = useMemo(() => enumerateDays(startDate, endDate), [startDate, endDate]);

  const applyMergedDtEntries = (entries: { fileName: string; summary: ParsedDtSummary }[]) => {
    setDtEntries(entries);
    if (entries.length === 0) {
      setDtFileName('');
      setParsedDt(null);
      setListBienBan([]);
      setNhatKy([]);
      setLayMau([]);
      setStats(null);
      return;
    }
    const merged = mergeParsedDtSummaries(entries.map((e) => e.summary));
    setDtFileName(
      entries.length === 1
        ? entries[0].fileName
        : `${entries.length} file DT (${entries.map((e) => e.fileName).join(', ')})`
    );
    setParsedDt(merged);
    if (!projectName || entries.length === 1) {
      setProjectName(merged.projectName);
    }
    const worksJoined = merged.works.map((w) => w.name).join(' ');
    if (/kè\b|rồng.*đá|đá gieo|tấm lát mái/i.test(merged.projectName + ' ' + worksJoined) && !/đê hữu|đê tả/i.test(worksJoined)) {
      setProjectKind('ke');
    } else if (/san lấp|phên nứa|đắp cát/i.test(merged.projectName + ' ' + worksJoined) && !/đê hữu|đê tả|BTNC/i.test(merged.projectName)) {
      setProjectKind('san_lap');
    } else if (/kfv|sikadur|khoan lỗ.*cắm thép|gờ chắn bánh/i.test(merged.projectName + ' ' + worksJoined)) {
      setProjectKind('de_kfv');
    } else if (/cống|đập|trạm bơm/i.test(merged.projectName)) {
      setProjectKind('cong');
    } else if (/điếm|nhà|trụ sở/i.test(merged.projectName)) {
      setProjectKind('diem');
    } else if (/đê|mặt đường|BTNC/i.test(merged.projectName)) {
      setProjectKind('de');
    }
    setListBienBan([]);
    setNhatKy([]);
    setLayMau([]);
    setStats(null);
  };

  const handleDtUpload = async (files: FileList | File[] | null | undefined, append = false) => {
    const list = files ? Array.from(files) : [];
    if (list.length === 0) return;
    try {
      const nextNew: { fileName: string; summary: ParsedDtSummary }[] = [];
      for (const file of list) {
        const buf = await file.arrayBuffer();
        const summary = parseDtWorkbook(buf);
        if (summary.works.length > 0) {
          nextNew.push({ fileName: file.name, summary });
        }
      }
      if (nextNew.length === 0) {
        notify('Không đọc được đầu việc có khối lượng > 0 từ các file Dự toán này. Hãy kiểm tra đúng file Eta hoặc GXD.', 'warning');
        return;
      }
      const combined = append ? [...dtEntries, ...nextNew] : nextNew;
      applyMergedDtEntries(combined);
      const merged = mergeParsedDtSummaries(combined.map((e) => e.summary));
      notify(
        `Đã nạp ${combined.length} file DT (${merged.works.length} công tác có khối lượng, bỏ ${merged.skippedZeroCount} mục KL=0).`,
        'success'
      );
    } catch (err) {
      notify(`Lỗi đọc file Dự toán: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    }
  };

  const handleCadUpload = async (file: File | null | undefined) => {
    if (!file) return;
    setCadFileName(file.name);
    setCadParsing(true);
    setCadInfo(null);
    try {
      const ext = file.name.split('.').pop()?.toLowerCase() || '';
      const buf = await file.arrayBuffer();
      let texts: string[] = [];

      if (ext === 'dwg' || ext === 'dxf') {
        if (window.thuyLoiDesktop?.extractCadInfo) {
          const bytes = new Uint8Array(buf);
          let binary = '';
          const chunk = 0x8000;
          for (let i = 0; i < bytes.length; i += chunk) {
            binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
          }
          const res = await window.thuyLoiDesktop.extractCadInfo({
            fileName: file.name,
            base64Data: btoa(binary),
          });
          if (!res.ok) {
            notify(res.error || 'Không đọc được chữ từ file CAD.', 'warning');
          } else {
            texts = res.texts || [];
          }
        } else if (ext === 'dxf') {
          texts = parseDxfTextInBrowser(new TextDecoder('utf-8').decode(buf));
        } else {
          notify('File .DWG cần chạy trên bản cài đặt ThủyLợi Desk (có LibreDWG) để đọc tự động.', 'info');
        }
      } else if (ext === 'pdf') {
        texts = await parsePdfDrawingText(buf);
      }

      const info = extractDrawingMetadata(texts, file.name, projectKind);
      setCadInfo(info);
      if (cadInputMode === 'auto') {
        setLocationDefault(info.suggestedLocation || '');
        setSegmentsText(info.suggestedSegments || info.suggestedLocation || '');
        if (info.estimatedEarthHeightM !== null) setEarthHeightM(info.estimatedEarthHeightM);
      }

      if (info.stations.length > 0 || info.kmMarkers.length > 0 || info.estimatedEarthHeightM !== null) {
        notify(
          `Đã đọc bản vẽ ${file.name}: ${info.stations.length} cọc CN, ${info.kmMarkers.length} mốc Km${
            info.estimatedEarthHeightM ? `, H đắp ~${info.estimatedEarthHeightM}m` : ''
          }${cadInputMode === 'manual' ? ' (đang giữ số liệu bạn tự nhập)' : ''}.`,
          'success'
        );
      } else if (ext === 'pdf' && texts.length === 0) {
        notify(`File PDF ${file.name} là bản scan ảnh (không có lớp chữ), bạn tự điền lý trình & chiều cao đắp bên dưới nhé.`, 'info');
      } else {
        notify(`Đã đọc bản vẽ ${file.name} (${texts.length} đoạn chữ).`, 'info');
      }
    } catch (err) {
      notify(`Lỗi đọc bản vẽ: ${err instanceof Error ? err.message : String(err)}`, 'warning');
    } finally {
      setCadParsing(false);
    }
  };

  const toggleRainDate = (iso: string) => {
    setRainDates((prev) => (prev.includes(iso) ? prev.filter((d) => d !== iso) : [...prev, iso].sort()));
  };

  const applyQuickRainInput = () => {
    const tokens = quickRainText
      .split(/[,;\s]+/)
      .map((t) => t.trim())
      .filter(Boolean);
    if (tokens.length === 0) return;
    const matched: string[] = [];
    for (const tk of tokens) {
      const m = tk.match(/^(\d{1,2})\/(\d{1,2})(?:\/(\d{4}))?$/);
      if (!m) continue;
      const dd = m[1].padStart(2, '0');
      const mm = m[2].padStart(2, '0');
      const yyyy = m[3];
      const found = allRangeDays.find((iso) => {
        const [y, mo, da] = iso.split('-');
        return da === dd && mo === mm && (!yyyy || y === yyyy);
      });
      if (found) matched.push(found);
    }
    if (matched.length === 0) {
      notify('Không khớp ngày nào trong khoảng Ngày bắt đầu → Ngày kết thúc (ví dụ: 21/10, 30/10).', 'warning');
      return;
    }
    setRainDates((prev) => Array.from(new Set([...prev, ...matched])).sort());
    setQuickRainText('');
    notify(`Đã đánh dấu thêm ${matched.length} ngày mưa.`, 'success');
  };

  const handleGenerate = () => {
    if (!parsedDt) {
      notify('Bạn cần chọn file Dự toán (.xlsx / .xlsm / .xls) trước.', 'warning');
      return;
    }
    if (cadInputMode === 'auto' && !cadInfo) {
      notify('Bạn đang chọn "Tự động lấy từ CAD / PDF" nhưng chưa nạp file bản vẽ ở Bước 2. Hãy nạp file bản vẽ hoặc chuyển sang "Tôi tự điền thủ công".', 'warning');
      return;
    }
    try {
      const res = generateDanhMucAndNhatKy(parsedDt, {
        projectKind,
        projectName: projectName || parsedDt.projectName,
        locationDefault: locationDefault.trim() || 'Tại công trình',
        startDate,
        endDate,
        rainDates,
        earthHeightM,
        manualLayerCm,
        machineLayerCm,
        segmentsText,
        precastBatches,
        pileDrivingDays,
        culvertBackfillHeightM,
      });
      setListBienBan(res.listBienBan);
      setNhatKy(res.nhatKy);
      setLayMau(res.layMau);
      setStats({ workDays: res.workDaysCount, rainDays: res.rainDaysCount });
      setPreviewTab('bb');
      notify(`Đã tạo ${res.listBienBan.length} dòng Danh mục, ${res.nhatKy.length} ngày Nhật ký & ${res.layMau.length} dòng Lấy mẫu!`, 'success');
    } catch (err) {
      notify(err instanceof Error ? err.message : String(err), 'warning');
    }
  };

  const handleExportExcel = async () => {
    if (!parsedDt || listBienBan.length === 0) {
      notify('Hãy bấm "Tạo bảng xem trước" trước khi xuất file Excel.', 'warning');
      return;
    }
    const blob = await exportDanhMucWorkbook(projectKind, projectName || parsedDt.projectName, listBienBan, nhatKy, parsedDt, layMau);
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const safeName = (projectName || 'Danh_muc_bien_ban').replace(/[\\/:*?"<>|]/g, '_').slice(0, 60);
    a.download = `Danh muc - ${safeName}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
    notify('Đã xuất file Excel Danh mục & Nhật ký thành công!', 'success');
  };

  const syncFromList = (nextList: DanhMucRow[], showToast = false) => {
    const synced = syncNhatKyAndLayMauFromList(
      nextList,
      startDate,
      endDate,
      rainDates,
      locationDefault.trim() || 'Tại công trình'
    );
    setListBienBan(synced.listBienBan);
    setNhatKy(synced.nhatKy);
    setLayMau(synced.layMau);
    setStats({ workDays: synced.workDaysCount, rainDays: synced.rainDaysCount });
    if (showToast) {
      notify('Đã tự động đồng bộ lại Nhật ký & Lấy mẫu theo Ngày bắt đầu → Ngày kết thúc trong List biên bản.', 'success');
    }
  };

  const updateRowField = (index: number, field: 'tenCongViec' | 'viTri' | 'ngayBatDau' | 'ngayKetThuc', value: string) => {
    const nextList = listBienBan.map((r, i) => (i === index ? { ...r, [field]: value } : r));
    if (field === 'tenCongViec' || field === 'viTri') {
      syncFromList(nextList, false);
    } else {
      setListBienBan(nextList);
      if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(value.trim())) {
        syncFromList(nextList, false);
      }
    }
  };

  if (activeTool === 'hub') {
    return (
      <div className="space-y-6">
        <div className="rounded-2xl border border-amber-200/80 bg-gradient-to-br from-amber-50/90 via-white to-orange-50/60 p-6 shadow-sm">
          <div className="flex flex-wrap items-start justify-between gap-4">
            <div className="space-y-1.5">
              <div className="inline-flex items-center gap-2 rounded-full bg-amber-100 px-3 py-1 text-xs font-semibold text-amber-900">
                <ClipboardList className="h-3.5 w-3.5" />
                Xưởng Thiết kế Biên bản & Hồ sơ Nghiệm thu
              </div>
              <h2 className="text-2xl font-bold text-slate-900">Chọn loại biên bản cần tạo</h2>
              <p className="max-w-2xl text-sm text-slate-600">
                Thiết kế dạng mô-đun mở rộng — mỗi ô là một quy trình riêng (Đê, Điếm, Cống, Nhật ký thi công, Trộn Word)
                để bạn dùng ngay và nâng cấp thêm mẫu mới dễ dàng.
              </p>
            </div>
          </div>
        </div>

        <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
          {TOOL_CARDS.map((card) => (
            <button
              key={card.id}
              type="button"
              onClick={() => {
                if (card.ready) {
                  setActiveTool(card.id as DesignerToolId);
                } else {
                  notify(`Mục "${card.title}" đã được tạo khung chờ — gửi file mẫu cho trợ lý để kích hoạt nhé!`, 'info');
                }
              }}
              className={`group relative flex flex-col justify-between rounded-2xl border p-5 text-left transition-all ${
                card.ready
                  ? 'border-emerald-200 bg-white shadow-sm hover:-translate-y-0.5 hover:border-emerald-400 hover:shadow-md cursor-pointer'
                  : 'border-slate-200 bg-slate-50/70 opacity-85 hover:border-slate-300 cursor-pointer'
              }`}
            >
              <div className="space-y-3">
                <div className="flex items-center justify-between">
                  <div
                    className={`flex h-11 w-11 items-center justify-center rounded-xl ${
                      card.ready ? 'bg-emerald-600 text-white shadow-sm' : 'bg-slate-200 text-slate-600'
                    }`}
                  >
                    {card.icon === 'spreadsheet' && <FileSpreadsheet className="h-5 w-5" />}
                    {card.icon === 'diary' && <Calendar className="h-5 w-5" />}
                    {card.icon === 'word' && <FileText className="h-5 w-5" />}
                    {card.icon === 'sluice' && <Layers className="h-5 w-5" />}
                  </div>
                  <span
                    className={`inline-flex items-center gap-1 rounded-full px-2.5 py-1 text-xs font-semibold ${
                      card.ready ? 'bg-emerald-50 text-emerald-700 border border-emerald-200' : 'bg-slate-200/70 text-slate-600'
                    }`}
                  >
                    {!card.ready && <Lock className="h-3 w-3" />}
                    {card.badge}
                  </span>
                </div>
                <div>
                  <h3 className="text-base font-bold text-slate-900 group-hover:text-emerald-800">{card.title}</h3>
                  <p className="mt-1 text-sm leading-relaxed text-slate-600">{card.subtitle}</p>
                </div>
              </div>
              <div className="mt-4 flex items-center justify-between border-t border-slate-100 pt-3 text-xs font-semibold">
                <span className={card.ready ? 'text-emerald-700' : 'text-slate-500'}>
                  {card.ready ? 'Mở công cụ ngay →' : 'Đang chờ mẫu chuẩn để kích hoạt'}
                </span>
              </div>
            </button>
          ))}
        </div>
      </div>
    );
  }

  if (activeTool === 'kl_hoan_thanh') {
    const totalItems = klHangMucs.reduce(
      (sum, hm) => sum + hm.subSections.reduce((s, sub) => s + sub.items.length, 0),
      0
    );
    return (
      <div className="space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="flex items-center gap-3">
            <button
              type="button"
              onClick={() => setActiveTool('hub')}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
            >
              <ArrowLeft className="h-4 w-4" />
              Danh sách loại biên bản
            </button>
            <div>
              <h2 className="text-lg font-bold text-slate-900">Tổng hợp Khối lượng Hoàn thành & Diễn toán cả năm</h2>
              <p className="text-xs text-slate-500">Nạp từng bộ file KL / DT theo Hạng mục → xuất file Excel 3 sheet chuẩn mẫu (KL công trình hoàn thành, Diễn toán, Công trình hoàn thành).</p>
            </div>
          </div>
          <button
            type="button"
            disabled={klBusy || klHangMucs.length === 0}
            onClick={handleExportKlExcel}
            className="inline-flex items-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700 disabled:opacity-50 cursor-pointer"
          >
            <Download className="h-4 w-4" />
            {klBusy ? 'Đang tạo Excel...' : `Xuất file KL Hoàn thành (${klHangMucs.length} HM)`}
          </button>
        </div>

        {/* 1. Danh sách Hạng mục (từng bộ KL & DT) */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <div className="text-sm font-bold text-slate-900">1. Danh sách Hạng mục (chọn cả thư mục hoặc nạp từng bộ KL / DT)</div>
              <p className="text-xs text-slate-500">
                Đang chọn: <strong>{klHangMucs.filter((h) => h.enabled !== false).length}/{klHangMucs.length}</strong> Hạng mục • <strong>{totalItems}</strong> đầu việc. Giữ nguyên đầy đủ tiểu mục (<code>PHẦN ĐÊ</code>, <code>DỐC LÊN ĐÊ</code>, <code>MÓNG</code>, <code>XÂY LẮP</code>...).
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <label className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 px-3.5 py-2 text-xs font-semibold text-white shadow-sm hover:bg-emerald-700 cursor-pointer">
                <Layers className="h-3.5 w-3.5" />
                Chọn cả thư mục Dự toán (VD: 0.DT...)
                <input
                  type="file"
                  multiple
                  {...({ webkitdirectory: '', directory: '' } as Record<string, string>)}
                  className="hidden"
                  onChange={(e) => {
                    handleFolderUploadForKl(e.target.files);
                    e.target.value = '';
                  }}
                />
              </label>
              <label className="inline-flex items-center gap-1.5 rounded-xl border border-emerald-300 bg-emerald-50 px-3 py-2 text-xs font-semibold text-emerald-800 hover:bg-emerald-100 cursor-pointer">
                <Upload className="h-3.5 w-3.5" />
                Thêm 1 bộ file (1 HM)
                <input
                  type="file"
                  accept=".xlsx,.xlsm,.xls"
                  multiple
                  className="hidden"
                  onChange={(e) => {
                    handleUploadHangMucBundle(e.target.files);
                    e.target.value = '';
                  }}
                />
              </label>
              <label className="inline-flex items-center gap-1.5 rounded-xl border border-sky-300 bg-sky-50 px-3 py-2 text-xs font-semibold text-sky-800 hover:bg-sky-100 cursor-pointer">
                <Plus className="h-3.5 w-3.5" />
                Chọn nhiều file (1 file = 1 HM)
                <input
                  type="file"
                  accept=".xlsx,.xlsm,.xls"
                  multiple
                  className="hidden"
                  onChange={(e) => {
                    handleQuickMultiHangMuc(e.target.files);
                    e.target.value = '';
                  }}
                />
              </label>
              {klHangMucs.length > 0 && (
                <button
                  type="button"
                  onClick={() => setKlHangMucs([])}
                  className="rounded-xl border border-rose-200 bg-rose-50 px-3 py-2 text-xs font-semibold text-rose-700 hover:bg-rose-100 cursor-pointer"
                >
                  Xóa hết HM
                </button>
              )}
            </div>
          </div>

          {klHangMucs.length === 0 ? (
            <div className="rounded-xl border-2 border-dashed border-slate-200 bg-slate-50/70 p-6 text-center text-xs text-slate-500">
              Chưa có Hạng mục nào. Bấm <strong>"Nạp 1 bộ file (thêm 1 Hạng mục)"</strong> để chọn bộ file <code>DT / KL</code> của hạng mục đầu tiên, hoặc dùng <strong>"Chọn nhiều file"</strong> để nạp hàng loạt.
            </div>
          ) : (
            <div className="space-y-2.5">
              {klHangMucs.map((hm, idx) => {
                const count = hm.subSections.reduce((s, sub) => s + sub.items.length, 0);
                const isEnabled = hm.enabled !== false;
                return (
                  <div key={hm.id} className={`rounded-xl border p-3 flex flex-wrap items-center gap-3 ${isEnabled ? 'border-slate-200 bg-slate-50/60' : 'border-slate-200 bg-slate-100/50 opacity-60'}`}>
                    <input
                      type="checkbox"
                      checked={isEnabled}
                      onChange={(e) =>
                        setKlHangMucs((prev) => prev.map((x, i) => (i === idx ? { ...x, enabled: e.target.checked } : x)))
                      }
                      className="h-4 w-4 accent-emerald-600 cursor-pointer"
                      title="Tích chọn để đưa vào file KL Hoàn thành"
                    />
                    <span className="inline-flex h-7 w-7 shrink-0 items-center justify-center rounded-lg bg-emerald-600 text-xs font-bold text-white">
                      {idx + 1}
                    </span>
                    <div className="min-w-[260px] flex-1 space-y-1">
                      <input
                        type="text"
                        value={hm.title}
                        onChange={(e) =>
                          setKlHangMucs((prev) => prev.map((x, i) => (i === idx ? { ...x, title: e.target.value } : x)))
                        }
                        className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-800 focus:border-emerald-500 focus:outline-none"
                      />
                      <div className="text-[11px] text-slate-500">
                        {hm.subSections.length} tiểu mục • {count} đầu việc • Nguồn: {hm.sourceFiles.join(', ')}
                      </div>
                    </div>
                    <div className="flex items-center gap-1.5">
                      <label className="rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer">
                        Đổi bộ file
                        <input
                          type="file"
                          accept=".xlsx,.xlsm,.xls"
                          multiple
                          className="hidden"
                          onChange={(e) => {
                            handleUploadHangMucBundle(e.target.files, idx);
                            e.target.value = '';
                          }}
                        />
                      </label>
                      <button
                        type="button"
                        disabled={idx === 0}
                        onClick={() =>
                          setKlHangMucs((prev) => {
                            const next = [...prev];
                            [next[idx - 1], next[idx]] = [next[idx], next[idx - 1]];
                            return next;
                          })
                        }
                        className="rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs font-bold text-slate-600 disabled:opacity-30 cursor-pointer"
                        title="Lên"
                      >
                        ↑
                      </button>
                      <button
                        type="button"
                        disabled={idx === klHangMucs.length - 1}
                        onClick={() =>
                          setKlHangMucs((prev) => {
                            const next = [...prev];
                            [next[idx + 1], next[idx]] = [next[idx], next[idx + 1]];
                            return next;
                          })
                        }
                        className="rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs font-bold text-slate-600 disabled:opacity-30 cursor-pointer"
                        title="Xuống"
                      >
                        ↓
                      </button>
                      <button
                        type="button"
                        onClick={() => setKlHangMucs((prev) => prev.filter((_, i) => i !== idx))}
                        className="rounded-lg border border-rose-200 bg-rose-50 px-2 py-1 text-xs font-bold text-rose-600 hover:bg-rose-100 cursor-pointer"
                        title="Xóa hạng mục"
                      >
                        ×
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {/* 2. Thông tin Gói thầu & Căn cứ pháp lý */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-3">
          <div className="text-sm font-bold text-slate-900">2. Thông tin Gói thầu & Căn cứ pháp lý (tự lưu trên máy)</div>
          <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Báo cáo kinh tế - kỹ thuật / Dự án</label>
              <input
                type="text"
                value={klMeta.reportName}
                onChange={(e) => updateKlMeta('reportName', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Tên Gói thầu</label>
              <input
                type="text"
                value={klMeta.packageName}
                onChange={(e) => updateKlMeta('packageName', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Đơn vị thực hiện (Phần việc do ... thực hiện)</label>
              <input
                type="text"
                value={klMeta.contractorUnit}
                onChange={(e) => updateKlMeta('contractorUnit', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Ngày lập biên bản nghiệm thu</label>
              <input
                type="text"
                value={klMeta.acceptanceDateText}
                onChange={(e) => updateKlMeta('acceptanceDateText', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div className="md:col-span-2">
              <label className="block text-xs font-semibold text-slate-600 mb-1">Căn cứ Quyết định phê duyệt</label>
              <input
                type="text"
                value={klMeta.decisionRef}
                onChange={(e) => updateKlMeta('decisionRef', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div className="md:col-span-2">
              <label className="block text-xs font-semibold text-slate-600 mb-1">Căn cứ Hợp đồng & Phụ lục điều chỉnh</label>
              <input
                type="text"
                value={klMeta.contractRef}
                onChange={(e) => updateKlMeta('contractRef', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Ngày khởi công</label>
              <input
                type="text"
                value={klMeta.startDateText}
                onChange={(e) => updateKlMeta('startDateText', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Ngày hoàn thành</label>
              <input
                type="text"
                value={klMeta.endDateText}
                onChange={(e) => updateKlMeta('endDateText', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
          </div>
        </div>

        {/* 3. Thành phần tham gia & Chữ ký */}
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-4">
          <div className="text-sm font-bold text-slate-900">3. Thành phần tham gia nghiệm thu & Các Hạt QLĐĐ (tự lưu trên máy)</div>
          <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Chủ đầu tư (dùng ở sheet Công trình hoàn thành)</label>
              <input
                type="text"
                value={klMeta.investorUnit}
                onChange={(e) => updateKlMeta('investorUnit', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-600 mb-1">Tư vấn Quản lý dự án (QLDA)</label>
              <input
                type="text"
                value={klMeta.qldaUnit}
                onChange={(e) => updateKlMeta('qldaUnit', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div className="md:col-span-2">
              <label className="block text-xs font-semibold text-slate-600 mb-1">Cán bộ Chủ đầu tư (mỗi người 1 dòng: Tên - Chức vụ)</label>
              <textarea
                rows={2}
                value={klMeta.investorMembersText}
                onChange={(e) => updateKlMeta('investorMembersText', e.target.value)}
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div className="grid grid-cols-2 gap-2">
              <input
                type="text"
                value={klMeta.qldaPerson1}
                onChange={(e) => updateKlMeta('qldaPerson1', e.target.value)}
                placeholder="Cán bộ QLDA 1"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
              <input
                type="text"
                value={klMeta.qldaPerson2}
                onChange={(e) => updateKlMeta('qldaPerson2', e.target.value)}
                placeholder="Cán bộ QLDA 2"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <input
                type="text"
                value={klMeta.tvgsUnit}
                onChange={(e) => updateKlMeta('tvgsUnit', e.target.value)}
                placeholder="Đơn vị Tư vấn giám sát"
                className="w-full rounded-xl border border-slate-300 px-3 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div className="grid grid-cols-3 gap-2">
              <input
                type="text"
                value={klMeta.tvgsPerson1}
                onChange={(e) => updateKlMeta('tvgsPerson1', e.target.value)}
                placeholder="Giám sát trưởng"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
              <input
                type="text"
                value={klMeta.tvgsPerson2}
                onChange={(e) => updateKlMeta('tvgsPerson2', e.target.value)}
                placeholder="Giám sát viên 1"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
              <input
                type="text"
                value={klMeta.tvgsPerson3}
                onChange={(e) => updateKlMeta('tvgsPerson3', e.target.value)}
                placeholder="Giám sát viên 2"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div className="grid grid-cols-2 gap-2">
              <input
                type="text"
                value={klMeta.contractorSigner1}
                onChange={(e) => updateKlMeta('contractorSigner1', e.target.value)}
                placeholder="Giám đốc ĐVTC"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
              <input
                type="text"
                value={klMeta.contractorSigner2}
                onChange={(e) => updateKlMeta('contractorSigner2', e.target.value)}
                placeholder="Cán bộ kỹ thuật ĐVTC"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div className="grid grid-cols-2 gap-2 md:col-span-2">
              <input
                type="text"
                value={klMeta.designUnit}
                onChange={(e) => updateKlMeta('designUnit', e.target.value)}
                placeholder="Đơn vị Tư vấn thiết kế (dùng ở sheet Công trình hoàn thành)"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
              <input
                type="text"
                value={klMeta.designPerson1}
                onChange={(e) => updateKlMeta('designPerson1', e.target.value)}
                placeholder="Đại diện Tư vấn thiết kế"
                className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
              />
            </div>
          </div>

          <div className="pt-2 border-t border-slate-100 space-y-2">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-slate-700">Danh sách các Hạt QLĐĐ khu vực tham gia ký ({klMeta.hatList.length})</span>
              <button
                type="button"
                onClick={() =>
                  updateKlMeta('hatList', [
                    ...klMeta.hatList,
                    { unitName: 'Hạt Quản lý đê điều khu vực ...', leaderName: '', inspectorName: '' },
                  ])
                }
                className="inline-flex items-center gap-1 rounded-lg border border-emerald-300 bg-emerald-50 px-2.5 py-1 text-xs font-semibold text-emerald-700 hover:bg-emerald-100 cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                Thêm Hạt QLĐĐ
              </button>
            </div>
            <div className="space-y-2">
              {klMeta.hatList.map((hat, hIdx) => (
                <div key={hIdx} className="grid grid-cols-1 gap-2 sm:grid-cols-12 items-center">
                  <input
                    type="text"
                    value={hat.unitName}
                    onChange={(e) =>
                      updateKlMeta(
                        'hatList',
                        klMeta.hatList.map((h, i) => (i === hIdx ? { ...h, unitName: e.target.value } : h))
                      )
                    }
                    placeholder="Tên Hạt (VD: Hạt Quản lý đê điều khu vực Vũ Thư)"
                    className="sm:col-span-5 rounded-xl border border-slate-300 px-2.5 py-1.5 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                  <input
                    type="text"
                    value={hat.leaderName}
                    onChange={(e) =>
                      updateKlMeta(
                        'hatList',
                        klMeta.hatList.map((h, i) => (i === hIdx ? { ...h, leaderName: e.target.value } : h))
                      )
                    }
                    placeholder="Họ tên Hạt trưởng"
                    className="sm:col-span-3 rounded-xl border border-slate-300 px-2.5 py-1.5 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                  <input
                    type="text"
                    value={hat.inspectorName}
                    onChange={(e) =>
                      updateKlMeta(
                        'hatList',
                        klMeta.hatList.map((h, i) => (i === hIdx ? { ...h, inspectorName: e.target.value } : h))
                      )
                    }
                    placeholder="Kiểm soát viên đê điều"
                    className="sm:col-span-3 rounded-xl border border-slate-300 px-2.5 py-1.5 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={() => updateKlMeta('hatList', klMeta.hatList.filter((_, i) => i !== hIdx))}
                    className="sm:col-span-1 rounded-lg border border-rose-200 bg-rose-50 py-1.5 text-xs font-bold text-rose-600 hover:bg-rose-100 cursor-pointer"
                    title="Xóa Hạt"
                  >
                    ×
                  </button>
                </div>
              ))}
            </div>
          </div>
        </div>
      </div>
    );
  }

  if (activeTool === 'nhat_ky_thi_cong' || activeTool === 'tron_bien_ban_word') {
    const isDiary = activeTool === 'nhat_ky_thi_cong';
    const activeNK = wordNhatKy.length > 0 ? wordNhatKy : nhatKy;
    const activeBB = wordListBB.length > 0 ? wordListBB : listBienBan;

    return (
      <div className="space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
          <div className="flex items-center gap-3">
            <button
              type="button"
              onClick={() => setActiveTool('hub')}
              className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
            >
              <ArrowLeft className="h-4 w-4" />
              Danh sách loại biên bản
            </button>
            <div>
              <h2 className="text-lg font-bold text-slate-900">
                {isDiary ? 'Xuất Nhật ký thi công chi tiết (.docx)' : 'Trộn Phiếu Yêu cầu & Biên bản Nghiệm thu (.docx)'}
              </h2>
              <p className="text-xs text-slate-500">
                {isDiary
                  ? 'Từ sheet Nhật ký trong file Danh mục → xuất từng trang Nhật ký thi công giữ nguyên form mẫu.'
                  : 'Từ sheet List bien ban trong file Danh mục → xuất trọn bộ Phiếu YCNT + BBNT-CVXD.'}
              </p>
            </div>
          </div>
          <button
            type="button"
            disabled={wordBusy}
            onClick={() => handleExportWordDoc(isDiary ? 'nhat_ky' : 'phieu_bbnt')}
            className="inline-flex items-center gap-2 rounded-xl bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700 disabled:opacity-60 cursor-pointer"
          >
            <Download className="h-4 w-4" />
            {wordBusy ? 'Đang tạo file Word...' : isDiary ? 'Xuất Nhật ký thi công (.docx)' : 'Xuất Phiếu YC + BBNT (.docx)'}
          </button>
        </div>

        <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
          <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-sm font-bold text-slate-900">1. Chọn file Danh mục (.xlsx / .xls) đã duyệt</span>
              {(listBienBan.length > 0 || nhatKy.length > 0) && (
                <button
                  type="button"
                  onClick={handleUseCurrentDanhMuc}
                  className="rounded-lg bg-emerald-50 border border-emerald-200 px-2.5 py-1 text-xs font-semibold text-emerald-700 hover:bg-emerald-100 cursor-pointer"
                >
                  Dùng Danh mục vừa tạo ở Ô 1
                </button>
              )}
            </div>
            <label className="flex flex-col items-center justify-center rounded-xl border-2 border-dashed border-emerald-300 bg-emerald-50/40 p-4 text-center hover:bg-emerald-50 cursor-pointer">
              <Upload className="h-6 w-6 text-emerald-600" />
              <span className="mt-2 text-sm font-semibold text-slate-800">
                {wordSourceName ? wordSourceName : 'Chọn file Danh mục (.xlsx / .xls) từ máy'}
              </span>
              <span className="mt-1 text-xs text-slate-500">
                Hiện có: {activeBB.length} mục biên bản • {activeNK.length} ngày nhật ký
              </span>
              <input
                type="file"
                accept=".xlsx,.xls,.xlsm"
                className="hidden"
                onChange={(e) => handleLoadDanhMucForWord(e.target.files?.[0])}
              />
            </label>
          </div>

          <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-sm font-bold text-slate-900">2. File Word mẫu (.docx)</span>
              {customDocxName && (
                <button
                  type="button"
                  onClick={() => {
                    setCustomDocxName('');
                    setCustomDocxBuf(null);
                  }}
                  className="text-xs font-semibold text-rose-600 hover:underline cursor-pointer"
                >
                  Quay về mẫu mặc định
                </button>
              )}
            </div>
            <label className="flex flex-col items-center justify-center rounded-xl border-2 border-dashed border-slate-300 bg-slate-50/60 p-4 text-center hover:bg-slate-100 cursor-pointer">
              <FileText className="h-6 w-6 text-slate-600" />
              <span className="mt-2 text-sm font-semibold text-slate-800">
                {customDocxName
                  ? `Mẫu riêng: ${customDocxName}`
                  : isDiary
                    ? 'Đang dùng mẫu chuẩn: Nhat_ky_thi_cong.docx'
                    : 'Đang dùng mẫu chuẩn: 5. Phieu YCNT+BBNT-CVXD.docx'}
              </span>
              <span className="mt-1 text-xs text-slate-500">Bấm vào đây nếu muốn đổi sang file mẫu .docx khác</span>
              <input
                type="file"
                accept=".docx"
                className="hidden"
                onChange={async (e) => {
                  const f = e.target.files?.[0];
                  if (!f) return;
                  setCustomDocxName(f.name);
                  setCustomDocxBuf(await f.arrayBuffer());
                  notify(`Đã nạp mẫu Word riêng: ${f.name}`, 'success');
                }}
              />
            </label>
          </div>
        </div>

        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <div className="text-sm font-bold text-slate-900">
                {isDiary ? '3. Thành phần ký trang Nhật ký thi công (4 bên)' : '3. Thông tin công trình & Thành phần ký (Phiếu YCNT + BBNT)'}
              </div>
              <p className="text-xs text-slate-500">
                {isDiary
                  ? 'Chỉ hiển thị đúng 4 bên ký có trên trang Nhật ký thi công. Để trống sẽ giữ nguyên theo mẫu.'
                  : 'Chỉ hiển thị các mục cần cho Phiếu YCNT & BBNT. Để trống sẽ giữ nguyên nét chấm `......`.'}
              </p>
            </div>
            <button
              type="button"
              onClick={() => {
                setWordMeta(DEFAULT_WORD_META);
                try {
                  localStorage.removeItem('tl_word_export_meta_v2');
                } catch {}
                notify('Đã xóa trắng thông tin thành phần ký.', 'info');
              }}
              className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-semibold text-slate-600 hover:bg-slate-100 cursor-pointer"
            >
              Xóa trắng để điền lại
            </button>
          </div>

          {isDiary ? (
            <div className="grid grid-cols-1 gap-3 md:grid-cols-2">
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">1. Đại diện Chủ đầu tư (Họ tên)</label>
                <div className="grid grid-cols-2 gap-2">
                  <input
                    type="text"
                    value={wordMeta.investorName}
                    onChange={(e) => updateWordMeta('investorName', e.target.value)}
                    placeholder="Tên đơn vị (nếu đổi)"
                    className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                  <input
                    type="text"
                    value={wordMeta.investorPerson}
                    onChange={(e) => updateWordMeta('investorPerson', e.target.value)}
                    placeholder="Họ và tên cán bộ"
                    className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                </div>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">2. Đại diện Đơn vị QL&SD (Họ tên)</label>
                <div className="grid grid-cols-2 gap-2">
                  <input
                    type="text"
                    value={wordMeta.qlsdUnit}
                    onChange={(e) => updateWordMeta('qlsdUnit', e.target.value)}
                    placeholder="Tên đơn vị (nếu đổi)"
                    className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                  <input
                    type="text"
                    value={wordMeta.qlsdPerson}
                    onChange={(e) => updateWordMeta('qlsdPerson', e.target.value)}
                    placeholder="Họ và tên cán bộ"
                    className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                </div>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">3. Đại diện Đơn vị QL / Hạt QLĐĐ (Họ tên)</label>
                <div className="grid grid-cols-2 gap-2">
                  <input
                    type="text"
                    value={wordMeta.coordUnitLabel}
                    onChange={(e) => updateWordMeta('coordUnitLabel', e.target.value)}
                    placeholder="VD: Hạt QLĐĐ..."
                    className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                  <input
                    type="text"
                    value={wordMeta.coordPerson1}
                    onChange={(e) => updateWordMeta('coordPerson1', e.target.value)}
                    placeholder="Họ và tên cán bộ"
                    className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                  />
                </div>
              </div>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">4. Đại diện Đơn vị thi công (Họ tên)</label>
                <input
                  type="text"
                  value={wordMeta.contractorCommander}
                  onChange={(e) => updateWordMeta('contractorCommander', e.target.value)}
                  placeholder="Họ và tên cán bộ kỹ thuật..."
                  className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                />
              </div>
            </div>
          ) : (
            <div className="space-y-4">
              <div className="grid grid-cols-1 gap-3 md:grid-cols-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Tỉnh / Địa danh</label>
                  <input
                    type="text"
                    value={wordMeta.province}
                    onChange={(e) => updateWordMeta('province', e.target.value)}
                    placeholder="VD: Hưng Yên, Thái Bình..."
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
                <div className="md:col-span-2">
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Tên gói thầu / Dự án</label>
                  <input
                    type="text"
                    value={wordMeta.packageName}
                    onChange={(e) => updateWordMeta('packageName', e.target.value)}
                    placeholder="Nhập tên gói thầu của công trình..."
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
                <div className="md:col-span-2">
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Hạng mục / Tên công trình</label>
                  <input
                    type="text"
                    value={wordMeta.projectTitle}
                    onChange={(e) => updateWordMeta('projectTitle', e.target.value)}
                    placeholder="VD: Sửa chữa mặt đê... hoặc Xây dựng điếm... hoặc Cống..."
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Số hợp đồng & ngày ký</label>
                  <input
                    type="text"
                    value={wordMeta.contractInfo}
                    onChange={(e) => updateWordMeta('contractInfo', e.target.value)}
                    placeholder="VD: Số .../HĐTC ngày ..."
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 gap-3 md:grid-cols-3 border-t border-slate-100 pt-3">
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Đơn vị Tư vấn giám sát (TVGS)</label>
                  <input
                    type="text"
                    value={wordMeta.tvgsCompany}
                    onChange={(e) => updateWordMeta('tvgsCompany', e.target.value)}
                    placeholder="Tên công ty TVGS..."
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Cán bộ TVGS 1 & Chức vụ</label>
                  <div className="grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      value={wordMeta.tvgsPerson1}
                      onChange={(e) => updateWordMeta('tvgsPerson1', e.target.value)}
                      placeholder="Họ và tên"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      value={wordMeta.tvgsRole1}
                      onChange={(e) => updateWordMeta('tvgsRole1', e.target.value)}
                      placeholder="Chức vụ"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Cán bộ TVGS 2 & Chức vụ</label>
                  <div className="grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      value={wordMeta.tvgsPerson2}
                      onChange={(e) => updateWordMeta('tvgsPerson2', e.target.value)}
                      placeholder="Họ và tên"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      value={wordMeta.tvgsRole2}
                      onChange={(e) => updateWordMeta('tvgsRole2', e.target.value)}
                      placeholder="Chức vụ"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                  </div>
                </div>

                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Đơn vị phối hợp / Quản lý</label>
                  <input
                    type="text"
                    value={wordMeta.coordUnitLabel}
                    onChange={(e) => updateWordMeta('coordUnitLabel', e.target.value)}
                    placeholder="VD: Hạt QLĐĐ... hoặc Ban QLDA... hoặc Xã..."
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Cán bộ phối hợp 1 & Chức vụ</label>
                  <div className="grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      value={wordMeta.coordPerson1}
                      onChange={(e) => updateWordMeta('coordPerson1', e.target.value)}
                      placeholder="Họ và tên"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      value={wordMeta.coordRole1}
                      onChange={(e) => updateWordMeta('coordRole1', e.target.value)}
                      placeholder="Chức vụ"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Cán bộ phối hợp 2 & Chức vụ</label>
                  <div className="grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      value={wordMeta.coordPerson2}
                      onChange={(e) => updateWordMeta('coordPerson2', e.target.value)}
                      placeholder="Họ và tên"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      value={wordMeta.coordRole2}
                      onChange={(e) => updateWordMeta('coordRole2', e.target.value)}
                      placeholder="Chức vụ"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                  </div>
                </div>

                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Đơn vị thi công</label>
                  <input
                    type="text"
                    value={wordMeta.contractorLead}
                    onChange={(e) => updateWordMeta('contractorLead', e.target.value)}
                    placeholder="Tên công ty / nhà thầu thi công..."
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Cán bộ ĐVTC 1 & Chức vụ</label>
                  <div className="grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      value={wordMeta.contractorCommander}
                      onChange={(e) => updateWordMeta('contractorCommander', e.target.value)}
                      placeholder="Họ và tên"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      value={wordMeta.contractorCommanderRole}
                      onChange={(e) => updateWordMeta('contractorCommanderRole', e.target.value)}
                      placeholder="Chức vụ"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Cán bộ ĐVTC 2 & Chức vụ</label>
                  <div className="grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      value={wordMeta.contractorTech2}
                      onChange={(e) => updateWordMeta('contractorTech2', e.target.value)}
                      placeholder="Họ và tên"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                    <input
                      type="text"
                      value={wordMeta.contractorTech2Role}
                      onChange={(e) => updateWordMeta('contractorTech2Role', e.target.value)}
                      placeholder="Chức vụ"
                      className="rounded-xl border border-slate-300 px-2.5 py-2 text-xs focus:border-emerald-500 focus:outline-none"
                    />
                  </div>
                </div>
              </div>
            </div>
          )}
        </div>
      </div>
    );
  }

  // TOOL 1: Tạo Danh mục từ DT & Bản vẽ
  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-slate-200 bg-white px-5 py-4 shadow-sm">
        <div className="flex items-center gap-3">
          <button
            type="button"
            onClick={() => setActiveTool('hub')}
            className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-slate-50 px-3 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100 cursor-pointer"
          >
            <ArrowLeft className="h-4 w-4" />
            Danh sách loại biên bản
          </button>
          <div>
            <h2 className="text-lg font-bold text-slate-900">Tạo Danh mục Biên bản & Nhật ký từ DT + Bản vẽ</h2>
            <p className="text-xs text-slate-500">Chuẩn hóa đủ 6 loại: Đê đắp áp trúc (19 cột) • Điếm (12 cột) • Cống (11 cột) • Cứng hóa mặt đê (12/5 cột) • San lấp (12/6 cột) • Kè (12/6 cột)</p>
          </div>
        </div>
        {listBienBan.length > 0 && (
          <button
            type="button"
            onClick={handleExportExcel}
            className="inline-flex items-center gap-2 rounded-xl bg-emerald-600 px-4 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-emerald-700 cursor-pointer"
          >
            <Download className="h-4 w-4" />
            Xuất file Danh mục (.xlsx)
          </button>
        )}
      </div>

      {/* Bước 1: Loại công trình + Nạp file DT & CAD */}
      <div className="grid grid-cols-1 gap-4 lg:grid-cols-3">
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-4">
          <div className="text-sm font-bold text-slate-900">1. Chọn loại công trình</div>
          <div className="grid grid-cols-1 gap-2.5">
            {(
              [
                { id: 'de', label: '1. Đê đắp áp trúc', desc: '19 cột List • 6 cột NK & Mẫu • Chia lớp 15/30cm' },
                { id: 'diem', label: '2. Điếm', desc: '12 cột List • 6 cột NK & Mẫu • Móng, cột, giằng, mái' },
                { id: 'cong', label: '3. Cống', desc: '11 cột đồng bộ cả List, Nhật ký & Mẫu' },
                { id: 'de_kfv', label: '4. Cứng hóa mặt đê', desc: '12 cột List • 5 cột NK & Mẫu • Sikadur, vai đê, gờ chắn' },
                { id: 'san_lap', label: '5. San lấp', desc: '12 cột List • 6 cột NK & Mẫu • Đắp theo cao trình' },
                { id: 'ke', label: '6. Kè', desc: '12 cột List • 6 cột NK & Mẫu • Đá gieo, rồng đá, khung dầm lẻ/chẵn, tấm lát' },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => {
                  setProjectKind(opt.id);
                }}
                className={`rounded-xl border p-3 text-left transition cursor-pointer ${
                  projectKind === opt.id
                    ? 'border-emerald-500 bg-emerald-50/70 ring-1 ring-emerald-500'
                    : 'border-slate-200 hover:border-slate-300 bg-white'
                }`}
              >
                <div className="flex items-center justify-between">
                  <span className="text-sm font-bold text-slate-900">{opt.label}</span>
                  {projectKind === opt.id && <CheckCircle2 className="h-4 w-4 text-emerald-600" />}
                </div>
                <p className="mt-0.5 text-xs text-slate-500">{opt.desc}</p>
              </button>
            ))}
          </div>
        </div>

        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-4 lg:col-span-2">
          <div className="text-sm font-bold text-slate-900">2. Nạp file Dự toán & Bản vẽ</div>
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <label className="flex flex-col items-center justify-center rounded-xl border-2 border-dashed border-emerald-300 bg-emerald-50/40 p-4 text-center hover:bg-emerald-50 cursor-pointer">
              <Upload className="h-6 w-6 text-emerald-600" />
              <span className="mt-2 text-sm font-semibold text-slate-800">
                {dtFileName ? dtFileName : 'Chọn 1 hoặc nhiều file Dự toán (.xlsx, .xlsm, .xls)'}
              </span>
              <span className="mt-1 text-xs text-slate-500">Hỗ trợ chọn nhiều file Dự toán Eta & GXD cùng lúc • Tự lọc KL = 0</span>
              <input
                type="file"
                accept=".xlsx,.xlsm,.xls"
                multiple
                className="hidden"
                onChange={(e) => {
                  handleDtUpload(e.target.files, false);
                  e.target.value = '';
                }}
              />
            </label>

            <label className="flex flex-col items-center justify-center rounded-xl border-2 border-dashed border-slate-300 bg-slate-50/60 p-4 text-center hover:bg-slate-100/70 cursor-pointer">
              <Layers className="h-6 w-6 text-slate-600" />
              <span className="mt-2 text-sm font-semibold text-slate-800">
                {cadFileName ? cadFileName : 'Chọn file Bản vẽ CAD / PDF (tùy chọn)'}
              </span>
              <span className="mt-1 text-xs text-slate-500">Hỗ trợ .dwg, .dxf, .pdf để đối chiếu lý trình & lớp đắp</span>
              <input
                type="file"
                accept=".dwg,.dxf,.pdf"
                className="hidden"
                onChange={(e) => handleCadUpload(e.target.files?.[0])}
              />
            </label>
          </div>

          {parsedDt && (
            <div className="rounded-xl border border-emerald-200 bg-emerald-50/60 px-4 py-3 text-xs text-emerald-950 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-3">
                  <span className="font-bold">Chuẩn DT: {parsedDt.software.toUpperCase()}</span>
                  <span>• {dtEntries.length} file</span>
                  <span>• {parsedDt.works.length} đầu việc có khối lượng</span>
                  <span>• Đã loại {parsedDt.skippedZeroCount} mục KL = 0</span>
                  <span>• {parsedDt.materials.length} vật tư & {parsedDt.machines.length} máy</span>
                </div>
                <label className="inline-flex items-center gap-1 rounded-lg border border-emerald-400 bg-white px-2.5 py-1 font-semibold text-emerald-700 hover:bg-emerald-50 cursor-pointer">
                  <Plus className="h-3.5 w-3.5" />
                  Thêm file DT
                  <input
                    type="file"
                    accept=".xlsx,.xlsm,.xls"
                    multiple
                    className="hidden"
                    onChange={(e) => {
                      handleDtUpload(e.target.files, true);
                      e.target.value = '';
                    }}
                  />
                </label>
              </div>
              {dtEntries.length > 0 && (
                <div className="flex flex-wrap gap-1.5">
                  {dtEntries.map((entry, idx) => (
                    <span
                      key={`${entry.fileName}-${idx}`}
                      className="inline-flex items-center gap-1.5 rounded-lg border border-emerald-200 bg-white px-2 py-0.5 text-[11px] font-medium text-slate-700"
                    >
                      {entry.fileName} ({entry.summary.works.length} việc)
                      <button
                        type="button"
                        onClick={() => applyMergedDtEntries(dtEntries.filter((_, i) => i !== idx))}
                        className="text-rose-500 hover:text-rose-700 font-bold cursor-pointer"
                        title="Bỏ file này"
                      >
                        ×
                      </button>
                    </span>
                  ))}
                </div>
              )}
            </div>
          )}

          {cadParsing && (
            <div className="rounded-xl border border-sky-200 bg-sky-50 px-4 py-2.5 text-xs text-sky-900">
              Đang đọc chữ, hệ cọc & cao độ từ bản vẽ...
            </div>
          )}

          {cadInfo && !cadParsing && (
            <div className="rounded-xl border border-sky-200 bg-sky-50/70 px-4 py-3 text-xs text-sky-950 space-y-2">
              <div className="flex flex-wrap items-center gap-3">
                <span className="font-bold">Bản vẽ ({cadInfo.textCount} text):</span>
                <span>• {cadInfo.cnStations.length} cọc CN</span>
                <span>• {cadInfo.cStations.length} cọc C</span>
                <span>• {cadInfo.kmMarkers.length} mốc Km</span>
                {cadInfo.estimatedEarthHeightM !== null && (
                  <span>• Ước tính H đắp ~ {cadInfo.estimatedEarthHeightM} m</span>
                )}
              </div>
              {(cadInfo.kmMarkers.length > 0 || cadInfo.cStations.length >= 2 || cadInfo.cnStations.length >= 2) && (
                <div className="flex flex-wrap items-center gap-1.5 pt-1">
                  <span className="text-[11px] font-semibold text-sky-800">Chọn nhanh hệ lý trình từ CAD:</span>
                  {cadInfo.kmMarkers.length > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        const loc = cadInfo.kmMarkers.length >= 2
                          ? `Đoạn ${cadInfo.kmMarkers[0]} - ${cadInfo.kmMarkers[cadInfo.kmMarkers.length - 1]}`
                          : `Tại ${cadInfo.kmMarkers[0]}`;
                        setLocationDefault(loc);
                        notify(`Đã áp dụng mốc Km: ${loc}`, 'success');
                      }}
                      className="rounded-md bg-white px-2 py-0.5 text-[11px] font-semibold text-sky-900 border border-sky-300 hover:bg-sky-100 cursor-pointer"
                    >
                      Dùng mốc Km ({cadInfo.kmMarkers[0]}{cadInfo.kmMarkers.length > 1 ? `..${cadInfo.kmMarkers[cadInfo.kmMarkers.length - 1]}` : ''})
                    </button>
                  )}
                  {cadInfo.cStations.length >= 2 && (
                    <button
                      type="button"
                      onClick={() => {
                        const loc = `Đoạn từ ${cadInfo.cStations[0]} đến ${cadInfo.cStations[cadInfo.cStations.length - 1]}`;
                        setLocationDefault(loc);
                        setSegmentsText(`${cadInfo.cStations[0]}-${cadInfo.cStations[cadInfo.cStations.length - 1]}`);
                        notify(`Đã áp dụng cọc C: ${loc}`, 'success');
                      }}
                      className="rounded-md bg-white px-2 py-0.5 text-[11px] font-semibold text-sky-900 border border-sky-300 hover:bg-sky-100 cursor-pointer"
                    >
                      Dùng cọc C ({cadInfo.cStations[0]} → {cadInfo.cStations[cadInfo.cStations.length - 1]})
                    </button>
                  )}
                  {cadInfo.cnStations.length >= 2 && (
                    <button
                      type="button"
                      onClick={() => {
                        const loc = `Từ ${cadInfo.cnStations[0]} đến ${cadInfo.cnStations[cadInfo.cnStations.length - 1]}`;
                        setLocationDefault(loc);
                        setSegmentsText(`${cadInfo.cnStations[0]}-${cadInfo.cnStations[cadInfo.cnStations.length - 1]}`);
                        notify(`Đã áp dụng cọc CN: ${loc}`, 'success');
                      }}
                      className="rounded-md bg-white px-2 py-0.5 text-[11px] font-semibold text-sky-900 border border-sky-300 hover:bg-sky-100 cursor-pointer"
                    >
                      Dùng cọc CN ({cadInfo.cnStations[0]} → {cadInfo.cnStations[cadInfo.cnStations.length - 1]})
                    </button>
                  )}
                </div>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Bước 2: Thông tin tiến độ, ngày mưa, lớp đắp */}
      <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-4">
        <div className="text-sm font-bold text-slate-900">3. Nhập tiến độ, ngày mưa & thông số thi công</div>
        <div className="grid grid-cols-1 gap-3 md:grid-cols-4">
          <div className="md:col-span-2">
            <label className="block text-xs font-semibold text-slate-600 mb-1">Tên công trình</label>
            <input
              type="text"
              value={projectName}
              onChange={(e) => setProjectName(e.target.value)}
              placeholder="VD: Sửa chữa, gia cố mặt đê đoạn K26+650 - K27+700..."
              className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
            />
          </div>
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">Ngày bắt đầu</label>
            <input
              type="date"
              value={startDate}
              onChange={(e) => setStartDate(e.target.value)}
              className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
            />
          </div>
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">Ngày kết thúc</label>
            <input
              type="date"
              value={endDate}
              onChange={(e) => setEndDate(e.target.value)}
              className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
            />
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-slate-200 bg-slate-50/80 px-3.5 py-2.5">
          <span className="text-xs font-semibold text-slate-700">Nguồn lý trình & chiều cao đắp:</span>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => {
                setCadInputMode('auto');
                if (cadInfo) {
                  setLocationDefault(cadInfo.suggestedLocation || '');
                  setSegmentsText(cadInfo.suggestedSegments || cadInfo.suggestedLocation || '');
                  if (cadInfo.estimatedEarthHeightM !== null) setEarthHeightM(cadInfo.estimatedEarthHeightM);
                  notify('Đã nạp lý trình & chiều cao đắp từ bản vẽ vào các ô bên dưới (bạn vẫn có thể sửa tay nếu cần).', 'success');
                } else {
                  setLocationDefault('');
                  setSegmentsText('');
                }
              }}
              className={`rounded-lg px-3 py-1.5 text-xs font-semibold transition cursor-pointer ${
                cadInputMode === 'auto'
                  ? 'bg-emerald-600 text-white shadow-sm'
                  : 'bg-white text-slate-700 border border-slate-200 hover:border-emerald-400'
              }`}
            >
              Tự động lấy từ CAD / PDF
            </button>
            <button
              type="button"
              onClick={() => setCadInputMode('manual')}
              className={`rounded-lg px-3 py-1.5 text-xs font-semibold transition cursor-pointer ${
                cadInputMode === 'manual'
                  ? 'bg-slate-900 text-white shadow-sm'
                  : 'bg-white text-slate-700 border border-slate-200 hover:border-slate-400'
              }`}
            >
              Tôi tự điền thủ công
            </button>
          </div>
        </div>

        {cadInputMode === 'auto' && !cadInfo && (
          <div className="rounded-xl border border-amber-200 bg-amber-50/70 px-3.5 py-2.5 text-xs text-amber-900">
            Đang ở chế độ <b>Tự động lấy từ CAD / PDF</b>: hãy nạp file bản vẽ ở Bước 2 để tự động điền vào các ô bên dưới (hoặc nhập bổ sung trực tiếp nếu bản vẽ là file scan).
          </div>
        )}

        <div className="grid grid-cols-1 gap-3 md:grid-cols-4">
          <div className="md:col-span-2">
            <label className="block text-xs font-semibold text-slate-600 mb-1">
              Vị trí / Lý trình mặc định{' '}
              {cadInputMode === 'auto' && (
                <span className={cadInfo?.suggestedLocation ? 'text-emerald-600' : 'text-amber-600'}>
                  {cadInfo?.suggestedLocation ? '(Từ CAD/PDF — sửa được)' : '(Chưa đọc được từ CAD — điền tay nếu cần)'}
                </span>
              )}
            </label>
            <input
              type="text"
              value={locationDefault}
              onChange={(e) => setLocationDefault(e.target.value)}
              placeholder={cadInputMode === 'auto' ? 'Tự động điền từ bản vẽ CAD/PDF...' : 'VD: Từ CN1A đến CN44'}
              className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
            />
          </div>
          {projectKind === 'de' && (
            <>
              <div>
                <label className="block text-xs font-semibold text-slate-600 mb-1">
                  Chiều cao đắp TB (m){' '}
                  {cadInputMode === 'auto' && cadInfo?.estimatedEarthHeightM !== null && cadInfo?.estimatedEarthHeightM !== undefined && (
                    <span className="text-emerald-600">(Từ CAD)</span>
                  )}
                </label>
                <input
                  type="number"
                  step="0.1"
                  min="0.3"
                  value={earthHeightM}
                  onChange={(e) => setEarthHeightM(Number(e.target.value) || 1.5)}
                  className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                />
              </div>
              <div className="grid grid-cols-2 gap-2">
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Đầm cóc (cm)</label>
                  <input
                    type="number"
                    min="10"
                    max="30"
                    value={manualLayerCm}
                    onChange={(e) => updateManualLayerCm(Number(e.target.value) || 15)}
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-600 mb-1">Đầm máy (cm)</label>
                  <input
                    type="number"
                    min="15"
                    max="50"
                    value={machineLayerCm}
                    onChange={(e) => updateMachineLayerCm(Number(e.target.value) || 30)}
                    className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
                  />
                </div>
              </div>
            </>
          )}
        </div>

        {projectKind === 'cong' && (
          <div className="grid grid-cols-1 gap-3 rounded-xl border border-sky-200 bg-sky-50/60 p-3.5 md:grid-cols-5">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Số đợt đúc cấu kiện / tấm mái</label>
              <input
                type="number"
                min="1"
                max="15"
                value={precastBatches}
                onChange={(e) => setPrecastBatches(Math.max(1, Number(e.target.value) || 1))}
                className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Số đợt / ngày ép cọc đại trà</label>
              <input
                type="number"
                min="1"
                max="15"
                value={pileDrivingDays}
                onChange={(e) => setPileDrivingDays(Math.max(1, Number(e.target.value) || 1))}
                className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Chiều cao đắp mang cống (m)</label>
              <input
                type="number"
                step="0.2"
                min="0.5"
                value={culvertBackfillHeightM}
                onChange={(e) => setCulvertBackfillHeightM(Math.max(0.5, Number(e.target.value) || 3))}
                className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Đầm cóc mặc định (cm)</label>
              <input
                type="number"
                min="10"
                max="30"
                value={manualLayerCm}
                onChange={(e) => updateManualLayerCm(Number(e.target.value) || 15)}
                className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">Đầm máy mặc định (cm)</label>
              <input
                type="number"
                min="15"
                max="50"
                value={machineLayerCm}
                onChange={(e) => updateMachineLayerCm(Number(e.target.value) || 30)}
                className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
              />
            </div>
          </div>
        )}

        {(projectKind === 'de' || projectKind === 'de_kfv' || projectKind === 'san_lap' || projectKind === 'ke') && (
          <div>
            <label className="block text-xs font-semibold text-slate-600 mb-1">
              Phân đoạn lý trình thi công (ngăn cách bằng dấu phẩy){' '}
              {cadInputMode === 'auto' && (
                <span className={cadInfo?.suggestedSegments ? 'text-emerald-600' : 'text-amber-600'}>
                  {cadInfo?.suggestedSegments ? '(Từ CAD/PDF — sửa được)' : '(Điền tay bổ sung nếu CAD chưa tách)'}
                </span>
              )}
            </label>
            <input
              type="text"
              value={segmentsText}
              onChange={(e) => setSegmentsText(e.target.value)}
              placeholder={cadInputMode === 'auto' ? 'Tự động tách phân đoạn từ bản vẽ...' : 'VD: CN1A-CN9, CN9-CN17, CN17-CN24, CN24-CN36, CN36-CN44'}
              className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm focus:border-emerald-500 focus:outline-none"
            />
          </div>
        )}

        {/* Chọn ngày mưa */}
        <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-4 space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-bold text-slate-800">
              <CloudRain className="h-4 w-4 text-sky-600" />
              Chọn ngày mưa (bấm vào ngày để đánh dấu nghỉ thi công — đã chọn {rainDates.length} ngày mưa)
            </div>
            <div className="flex items-center gap-2">
              <input
                type="text"
                value={quickRainText}
                onChange={(e) => setQuickRainText(e.target.value)}
                placeholder="Nhập nhanh: 21/10, 30/10, 08/11..."
                className="rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs focus:border-sky-500 focus:outline-none"
              />
              <button
                type="button"
                onClick={applyQuickRainInput}
                className="inline-flex items-center gap-1 rounded-lg bg-sky-600 px-2.5 py-1 text-xs font-semibold text-white hover:bg-sky-700 cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" />
                Áp dụng
              </button>
              {rainDates.length > 0 && (
                <button
                  type="button"
                  onClick={() => setRainDates([])}
                  className="text-xs font-semibold text-rose-600 hover:underline cursor-pointer"
                >
                  Xóa hết
                </button>
              )}
            </div>
          </div>

          <div className="flex max-h-36 flex-wrap gap-1.5 overflow-y-auto pr-1">
            {allRangeDays.map((iso) => {
              const isRain = rainDates.includes(iso);
              return (
                <button
                  key={iso}
                  type="button"
                  onClick={() => toggleRainDate(iso)}
                  className={`rounded-lg px-2 py-1 text-xs font-medium transition cursor-pointer ${
                    isRain
                      ? 'bg-rose-600 text-white shadow-sm'
                      : 'bg-white text-slate-700 border border-slate-200 hover:border-sky-400'
                  }`}
                >
                  {shortDateLabel(iso)}
                </button>
              );
            })}
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
          <div className="text-xs text-slate-500">
            {stats
              ? `Đang hiển thị: ${stats.workDays} ngày làm việc, ${stats.rainDays} ngày mưa nghỉ.`
              : 'Sau khi chọn đủ thông tin, bấm "Tạo bảng xem trước" để kiểm tra trước khi xuất Excel.'}
          </div>
          <button
            type="button"
            onClick={handleGenerate}
            className="inline-flex items-center gap-2 rounded-xl bg-slate-900 px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-slate-800 cursor-pointer"
          >
            <Sparkles className="h-4 w-4 text-amber-400" />
            Tạo bảng xem trước
          </button>
        </div>
      </div>

      {/* Bước 3: Bảng xem trước & sửa trực tiếp */}
      {listBienBan.length > 0 && (
        <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex gap-2">
              {(
                [
                  { id: 'bb', label: `List bien ban (${listBienBan.length} dòng)` },
                  { id: 'nk', label: `Nhật ký (${nhatKy.length} ngày)` },
                  { id: 'lm', label: `Lấy mẫu (${layMau.length} mẫu)` },
                  { id: 'vt', label: `Vật tư & Máy (${(parsedDt?.materials.length || 0) + (parsedDt?.machines.length || 0)})` },
                ] as const
              ).map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setPreviewTab(tab.id)}
                  className={`rounded-xl px-3.5 py-2 text-xs font-bold transition cursor-pointer ${
                    previewTab === tab.id ? 'bg-emerald-600 text-white' : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <label className="inline-flex items-center gap-1.5 rounded-xl border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50 cursor-pointer">
                <Upload className="h-4 w-4 text-sky-600" />
                Nạp lại Excel đã sửa
                <input
                  type="file"
                  accept=".xlsx,.xls"
                  className="hidden"
                  onChange={(e) => {
                    handleReloadEditedExcelInDesigner(e.target.files?.[0]);
                    e.target.value = '';
                  }}
                />
              </label>
              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex items-center gap-2 rounded-xl bg-emerald-600 px-4 py-2 text-xs font-bold text-white hover:bg-emerald-700 cursor-pointer"
              >
                <Download className="h-4 w-4" />
                Xuất file Excel (.xlsx)
              </button>
            </div>
          </div>

          {previewTab === 'bb' && (
            <div className="max-h-[460px] overflow-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-800 text-white">
                  <tr>
                    <th className="p-2 text-center w-12">STT</th>
                    <th className="p-2 text-left min-w-[260px]">Tên công việc (bấm để sửa)</th>
                    {projectKind !== 'cong' && <th className="p-2 text-left min-w-[160px]">Vị trí (Lý trình)</th>}
                    <th className="p-2 text-center w-28">Ngày bắt đầu</th>
                    <th className="p-2 text-center w-28">Ngày kết thúc</th>
                    <th className="p-2 text-center">Ngày NT</th>
                    <th className="p-2 text-center">Ngày YC</th>
                    {projectKind === 'de' && <th className="p-2 text-center">Lấy mẫu K</th>}
                  </tr>
                </thead>
                <tbody>
                  {listBienBan.map((row, idx) => (
                    <tr key={idx} className={row._isGroupHeader ? 'bg-sky-50 font-semibold' : idx % 2 === 1 ? 'bg-slate-50' : 'bg-white'}>
                      <td className="border-t border-slate-200 p-2 text-center">{row.stt}</td>
                      <td className="border-t border-slate-200 p-1.5">
                        <input
                          type="text"
                          value={row.tenCongViec}
                          onChange={(e) => updateRowField(idx, 'tenCongViec', e.target.value)}
                          className="w-full bg-transparent px-1 py-0.5 focus:bg-white focus:outline-none focus:ring-1 focus:ring-emerald-400 rounded"
                        />
                      </td>
                      {projectKind !== 'cong' && (
                        <td className="border-t border-slate-200 p-1.5">
                          <input
                            type="text"
                            value={row.viTri}
                            onChange={(e) => updateRowField(idx, 'viTri', e.target.value)}
                            className="w-full bg-transparent px-1 py-0.5 focus:bg-white focus:outline-none focus:ring-1 focus:ring-emerald-400 rounded"
                          />
                        </td>
                      )}
                      <td className="border-t border-slate-200 p-1">
                        <input
                          type="text"
                          value={row.ngayBatDau}
                          onChange={(e) => updateRowField(idx, 'ngayBatDau', e.target.value)}
                          onBlur={() => syncFromList(listBienBan, false)}
                          placeholder="dd/mm/yyyy"
                          className="w-24 bg-transparent px-1 py-0.5 text-center focus:bg-white focus:outline-none focus:ring-1 focus:ring-emerald-400 rounded"
                        />
                      </td>
                      <td className="border-t border-slate-200 p-1">
                        <input
                          type="text"
                          value={row.ngayKetThuc}
                          onChange={(e) => updateRowField(idx, 'ngayKetThuc', e.target.value)}
                          onBlur={() => syncFromList(listBienBan, false)}
                          placeholder="dd/mm/yyyy"
                          className="w-24 bg-transparent px-1 py-0.5 text-center focus:bg-white focus:outline-none focus:ring-1 focus:ring-emerald-400 rounded"
                        />
                      </td>
                      <td className="border-t border-slate-200 p-2 text-center whitespace-nowrap">
                        {row.ngayNT}/{row.thangNT}/{row.namNT}
                      </td>
                      <td className="border-t border-slate-200 p-2 text-center whitespace-nowrap">
                        {row.ngayYC}/{row.thangYC}/{row.namYC}
                      </td>
                      {projectKind === 'de' && (
                        <td className="border-t border-slate-200 p-2 text-center whitespace-nowrap">
                          {row.ngayLayMauDoChat}
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {previewTab === 'nk' && (
            <div className="max-h-[460px] overflow-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-800 text-white">
                  <tr>
                    <th className="p-2 text-center w-12">STT</th>
                    <th className="p-2 text-left">Tên công việc</th>
                    {projectKind !== 'cong' && projectKind !== 'de_kfv' && (
                      <th className="p-2 text-left w-56">Vị trí (Lý trình)</th>
                    )}
                    <th className="p-2 text-center w-28">Ngày NT</th>
                    {projectKind === 'cong' && <th className="p-2 text-center w-28">Ngày YC</th>}
                    {projectKind === 'cong' && <th className="p-2 text-left min-w-[200px]">Nội dung</th>}
                  </tr>
                </thead>
                <tbody>
                  {nhatKy.map((row) => (
                    <tr key={row.stt} className={row.isRain ? 'bg-rose-50 text-rose-800 italic' : row.stt % 2 === 0 ? 'bg-slate-50' : 'bg-white'}>
                      <td className="border-t border-slate-200 p-2 text-center">{row.stt}</td>
                      <td className="border-t border-slate-200 p-2 whitespace-pre-line">{row.tenCongViec}</td>
                      {projectKind !== 'cong' && projectKind !== 'de_kfv' && (
                        <td className="border-t border-slate-200 p-2">{row.viTri}</td>
                      )}
                      <td className="border-t border-slate-200 p-2 text-center whitespace-nowrap">
                        {row.ngayNT}/{row.thangNT}/{row.namNT}
                      </td>
                      {projectKind === 'cong' && (
                        <td className="border-t border-slate-200 p-2 text-center whitespace-nowrap">
                          {row.ngayYC ? `${row.ngayYC}/${row.thangYC}/${row.namYC}` : ''}
                        </td>
                      )}
                      {projectKind === 'cong' && <td className="border-t border-slate-200 p-2">{row.noiDung || ''}</td>}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {previewTab === 'lm' && (
            <div className="max-h-[460px] overflow-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-800 text-white">
                  <tr>
                    <th className="p-2 text-center w-12">STT</th>
                    <th className="p-2 text-left">Tên công việc lấy mẫu</th>
                    {projectKind !== 'cong' && projectKind !== 'de_kfv' && (
                      <th className="p-2 text-left w-56">Vị trí (Lý trình)</th>
                    )}
                    <th className="p-2 text-center w-28">Ngày lấy mẫu</th>
                    {projectKind === 'cong' && <th className="p-2 text-center w-28">Ngày YC</th>}
                    {projectKind === 'cong' && <th className="p-2 text-left min-w-[200px]">Nội dung</th>}
                  </tr>
                </thead>
                <tbody>
                  {layMau.map((row, i) => (
                    <tr key={row.stt} className={i % 2 === 1 ? 'bg-slate-50' : 'bg-white'}>
                      <td className="border-t border-slate-200 p-2 text-center">{row.stt}</td>
                      <td className="border-t border-slate-200 p-2">{row.tenCongViec}</td>
                      {projectKind !== 'cong' && projectKind !== 'de_kfv' && (
                        <td className="border-t border-slate-200 p-2">{row.viTri}</td>
                      )}
                      <td className="border-t border-slate-200 p-2 text-center whitespace-nowrap">
                        {row.ngayNT}/{row.thangNT}/{row.namNT}
                      </td>
                      {projectKind === 'cong' && (
                        <td className="border-t border-slate-200 p-2 text-center whitespace-nowrap">
                          {row.ngayYC}/{row.thangYC}/{row.namYC}
                        </td>
                      )}
                      {projectKind === 'cong' && <td className="border-t border-slate-200 p-2">{row.noiDung}</td>}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {previewTab === 'vt' && parsedDt && (
            <div className="max-h-[460px] overflow-auto rounded-xl border border-slate-200">
              <table className="w-full border-collapse text-xs">
                <thead className="sticky top-0 bg-slate-800 text-white">
                  <tr>
                    <th className="p-2 text-center w-24">Nhóm</th>
                    <th className="p-2 text-center w-28">Mã hiệu</th>
                    <th className="p-2 text-left">Tên vật tư / Máy</th>
                    <th className="p-2 text-center w-20">Đơn vị</th>
                    <th className="p-2 text-right w-32">Khối lượng DT</th>
                  </tr>
                </thead>
                <tbody>
                  {parsedDt.materials.map((m, i) => (
                    <tr key={`m-${i}`} className={i % 2 === 1 ? 'bg-slate-50' : 'bg-white'}>
                      <td className="border-t border-slate-200 p-2 text-center">Vật liệu</td>
                      <td className="border-t border-slate-200 p-2 text-center">{m.code}</td>
                      <td className="border-t border-slate-200 p-2">{m.name}</td>
                      <td className="border-t border-slate-200 p-2 text-center">{m.unit}</td>
                      <td className="border-t border-slate-200 p-2 text-right">{m.volume.toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    </tr>
                  ))}
                  {parsedDt.machines.map((m, i) => (
                    <tr key={`mc-${i}`} className={i % 2 === 1 ? 'bg-slate-50' : 'bg-white'}>
                      <td className="border-t border-slate-200 p-2 text-center">Máy TC</td>
                      <td className="border-t border-slate-200 p-2 text-center">{m.code}</td>
                      <td className="border-t border-slate-200 p-2">{m.name}</td>
                      <td className="border-t border-slate-200 p-2 text-center">{m.unit}</td>
                      <td className="border-t border-slate-200 p-2 text-right">{m.volume.toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
}
