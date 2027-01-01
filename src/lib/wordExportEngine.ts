import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import type { DanhMucRow, NhatKyRow } from './danhMucEngine';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export interface WordExportMeta {
  province: string;
  packageName: string;
  projectTitle: string;
  contractInfo: string;
  decreeInfo: string;
  investorName: string;
  investorPerson: string;
  qlsdUnit: string;
  qlsdPerson: string;
  coordUnitLabel: string;
  coordPerson1: string;
  coordRole1: string;
  coordPerson2: string;
  coordRole2: string;
  tvgsCompany: string;
  tvgsPerson1: string;
  tvgsRole1: string;
  tvgsPerson2: string;
  tvgsRole2: string;
  contractorGroup: string;
  contractorLead: string;
  contractorCommander: string;
  contractorCommanderRole: string;
  contractorTech2: string;
  contractorTech2Role: string;
}

export const DEFAULT_WORD_META: WordExportMeta = {
  province: '',
  packageName: '',
  projectTitle: '',
  contractInfo: '',
  decreeInfo: '',
  investorName: '',
  investorPerson: '',
  qlsdUnit: '',
  qlsdPerson: '',
  coordUnitLabel: '',
  coordPerson1: '',
  coordRole1: '',
  coordPerson2: '',
  coordRole2: '',
  tvgsCompany: '',
  tvgsPerson1: '',
  tvgsRole1: '',
  tvgsPerson2: '',
  tvgsRole2: '',
  contractorGroup: '',
  contractorLead: '',
  contractorCommander: '',
  contractorCommanderRole: '',
  contractorTech2: '',
  contractorTech2Role: '',
};

function cleanStr(v: unknown): string {
  return String(v ?? '').trim();
}

function toNumOrEmpty(v: unknown): number | '' {
  const n = Number(v);
  return Number.isFinite(n) && v !== '' && v !== null && v !== undefined ? n : '';
}

export function parseDanhMucExcel(buffer: ArrayBuffer): {
  listBienBan: DanhMucRow[];
  nhatKy: NhatKyRow[];
} {
  const wb = XLSX.read(buffer, { type: 'array' });
  const listBienBan: DanhMucRow[] = [];
  const nhatKy: NhatKyRow[] = [];

  const findCol = (hdr: string[], re: RegExp, fallback: number): number => {
    const idx = hdr.findIndex((h) => re.test(h));
    return idx >= 0 ? idx : fallback;
  };

  const bbSheetName = wb.SheetNames.find((n) => /list\s*bien\s*ban/i.test(n)) || wb.SheetNames[0];
  if (bbSheetName && wb.Sheets[bbSheetName]) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[bbSheetName], { header: 1, defval: '' });
    let hdrIdx = 0;
    for (let rIdx = 0; rIdx < Math.min(8, rows.length); rIdx++) {
      const joined = (rows[rIdx] || []).map((c) => cleanStr(c).toLowerCase()).join(' ');
      if (/tên công việc|ten cong viec/.test(joined)) {
        hdrIdx = rIdx;
        break;
      }
    }
    const hdr = (rows[hdrIdx] || []).map((c) => cleanStr(c).replace(/\s+/g, ' ').toLowerCase());
    const cTen = findCol(hdr, /tên công việc|ten cong viec/i, 1);
    const hasViTri = hdr.some((h) => /vị trí|lý trình|vi tri/i.test(h));
    const cViTri = hasViTri ? findCol(hdr, /vị trí|lý trình|vi tri/i, 2) : -1;
    const cNgayNT = findCol(hdr, /ngày\s*nt/i, hasViTri ? 3 : 2);
    const cThangNT = findCol(hdr, /tháng\s*nt/i, cNgayNT + 1);
    const cNamNT = findCol(hdr, /năm\s*nt/i, cNgayNT + 2);
    const cNgayYC = findCol(hdr, /ngày\s*yc/i, cNamNT + 1);
    const cThangYC = findCol(hdr, /tháng\s*yc/i, cNgayYC + 1);
    const cNamYC = findCol(hdr, /năm\s*yc/i, cNgayYC + 2);
    const cTu = findCol(hdr, /^từ$/i, cNamYC + 1);
    const cDen = findCol(hdr, /^đến$/i, cTu + 1);
    const cNgayBatDau = hdr.findIndex((h) => /ngày bắt đầu/i.test(h));
    const cNgayKetThuc = hdr.findIndex((h) => /ngày kết thúc/i.test(h));
    const cNoiDung = findCol(hdr, /nội dung/i, hdr.length > 15 ? 18 : cDen + 1);

function formatExcelDateCell(v: unknown): string {
  if (typeof v === 'number' && v >= 20000 && v <= 80000) {
    const dt = new Date(Math.round((v - 25569) * 86400000));
    if (!Number.isNaN(dt.getTime())) {
      return `${String(dt.getUTCDate()).padStart(2, '0')}/${String(dt.getUTCMonth() + 1).padStart(2, '0')}/${dt.getUTCFullYear()}`;
    }
  }
  return cleanStr(v);
}

    for (let i = hdrIdx + 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const ten = cleanStr(r[cTen]);
      if (!ten) continue;
      listBienBan.push({
        stt: toNumOrEmpty(r[0]),
        tenCongViec: ten,
        viTri: cViTri >= 0 ? cleanStr(r[cViTri]) || 'Tại công trình' : 'Tại công trình',
        ngayNT: toNumOrEmpty(r[cNgayNT]),
        thangNT: toNumOrEmpty(r[cThangNT]),
        namNT: toNumOrEmpty(r[cNamNT]),
        ngayYC: toNumOrEmpty(r[cNgayYC]),
        thangYC: toNumOrEmpty(r[cThangYC]),
        namYC: toNumOrEmpty(r[cNamYC]),
        tu: cleanStr(r[cTu]) || '14h30',
        den: cleanStr(r[cDen]) || '15h30',
        ngayBatDau: cNgayBatDau >= 0 ? formatExcelDateCell(r[cNgayBatDau]) : '',
        soNgay: hdr.length > 15 ? toNumOrEmpty(r[12]) : '',
        ngayKetThuc: cNgayKetThuc >= 0 ? formatExcelDateCell(r[cNgayKetThuc]) : '',
        ngayLayMauDoChat: hdr.length > 15 ? formatExcelDateCell(r[14]) : '',
        viTriLayMauPS: hdr.length > 15 ? cleanStr(r[15]) : '',
        viTriLayMauPD: hdr.length > 15 ? cleanStr(r[16]) : '',
        loaiVatLieu: hdr.length > 15 ? cleanStr(r[17]) : '',
        noiDung: cleanStr(r[cNoiDung]),
      });
    }
  }

  const nkSheetName = wb.SheetNames.find((n) => /nhật\s*ký|nhat\s*ky/i.test(n));
  if (nkSheetName && wb.Sheets[nkSheetName]) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[nkSheetName], { header: 1, defval: '' });
    const hdr = (rows[0] || []).map((c) => cleanStr(c).replace(/\s+/g, ' ').toLowerCase());
    const cTen = findCol(hdr, /tên công việc|ten cong viec/i, 1);
    const hasViTri = hdr.some((h) => /vị trí|lý trình|vi tri/i.test(h));
    const cViTri = hasViTri ? findCol(hdr, /vị trí|lý trình|vi tri/i, 2) : -1;
    const cNgayNT = findCol(hdr, /ngày\s*nt/i, hasViTri ? 3 : 2);
    const cThangNT = findCol(hdr, /tháng\s*nt/i, cNgayNT + 1);
    const cNamNT = findCol(hdr, /năm\s*nt/i, cNgayNT + 2);

    for (let i = 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const ten = cleanStr(r[cTen]);
      const ngay = toNumOrEmpty(r[cNgayNT]);
      const thang = toNumOrEmpty(r[cThangNT]);
      const nam = toNumOrEmpty(r[cNamNT]);
      if (!ten || ngay === '' || thang === '' || nam === '') continue;
      nhatKy.push({
        stt: Number(r[0]) || nhatKy.length + 1,
        tenCongViec: ten,
        viTri: cViTri >= 0 ? cleanStr(r[cViTri]) || 'Tại công trình' : 'Tại công trình',
        ngayNT: Number(ngay),
        thangNT: Number(thang),
        namNT: Number(nam),
        isRain: /trời mưa/i.test(ten),
      });
    }
  }

  return { listBienBan, nhatKy };
}

function getParagraphText(p: Element): string {
  const ts = p.getElementsByTagNameNS(W_NS, 't');
  let out = '';
  for (let i = 0; i < ts.length; i++) {
    out += ts[i].textContent || '';
  }
  return out;
}

/**
 * Đặt lại text của đoạn <w:p>, hỗ trợ ký tự \t thành thẻ <w:tab/> để giữ đúng tab căn lề,
 * đồng thời giữ nguyên <w:pPr> và <w:rPr> đầu tiên của đoạn.
 */
function setParagraphText(doc: Document, p: Element, newText: string): void {
  const runs = Array.from(p.getElementsByTagNameNS(W_NS, 'r'));
  const firstRPr = runs.length > 0 ? runs[0].getElementsByTagNameNS(W_NS, 'rPr')[0]?.cloneNode(true) : null;
  const children = Array.from(p.childNodes);
  for (const ch of children) {
    if (ch.nodeType === 1 && (ch as Element).localName !== 'pPr') {
      p.removeChild(ch);
    }
  }

  const parts = newText.split('\t');
  if (parts.length > 1) {
    let pPr = p.getElementsByTagNameNS(W_NS, 'pPr')[0];
    if (!pPr) {
      pPr = doc.createElementNS(W_NS, 'w:pPr');
      p.insertBefore(pPr, p.firstChild);
    }
    const oldTabs = pPr.getElementsByTagNameNS(W_NS, 'tabs')[0];
    if (oldTabs) pPr.removeChild(oldTabs);
    const tabs = doc.createElementNS(W_NS, 'w:tabs');
    const tab = doc.createElementNS(W_NS, 'w:tab');
    tab.setAttribute('w:val', 'left');
    tab.setAttribute('w:pos', '4800');
    tabs.appendChild(tab);
    pPr.appendChild(tabs);
  }
  parts.forEach((part, idx) => {
    const newR = doc.createElementNS(W_NS, 'w:r');
    if (firstRPr) newR.appendChild(firstRPr.cloneNode(true));
    if (idx > 0) {
      const tab = doc.createElementNS(W_NS, 'w:tab');
      newR.appendChild(tab);
    }
    const newT = doc.createElementNS(W_NS, 'w:t');
    newT.setAttribute('xml:space', 'preserve');
    newT.textContent = part;
    newR.appendChild(newT);
    p.appendChild(newR);
  });
}

function createPageBreakParagraph(doc: Document): Element {
  const p = doc.createElementNS(W_NS, 'w:p');
  const r = doc.createElementNS(W_NS, 'w:r');
  const br = doc.createElementNS(W_NS, 'w:br');
  br.setAttribute('w:type', 'page');
  r.appendChild(br);
  p.appendChild(r);
  return p;
}

function setParagraphWithCheckboxes(doc: Document, p: Element, newText: string) {
  const firstRun = p.getElementsByTagNameNS(W_NS, 'r')[0];
  const rPrTemplate = firstRun ? firstRun.getElementsByTagNameNS(W_NS, 'rPr')[0] : null;
  const pPr = p.getElementsByTagNameNS(W_NS, 'pPr')[0];

  while (p.firstChild) p.removeChild(p.firstChild);
  if (pPr) p.appendChild(pPr);

  const parts = newText.split(/([☑□])/g).filter((x) => x.length > 0);
  for (const part of parts) {
    const r = doc.createElementNS(W_NS, 'w:r');
    if (part === '☑' || part === '□') {
      const rPr = doc.createElementNS(W_NS, 'w:rPr');
      const sz = doc.createElementNS(W_NS, 'w:sz');
      sz.setAttribute('w:val', '26');
      const szCs = doc.createElementNS(W_NS, 'w:szCs');
      szCs.setAttribute('w:val', '26');
      rPr.appendChild(sz);
      rPr.appendChild(szCs);
      r.appendChild(rPr);

      const sym = doc.createElementNS(W_NS, 'w:sym');
      sym.setAttribute('w:font', 'Wingdings');
      sym.setAttribute('w:char', part === '☑' ? 'F0FE' : 'F0A8');
      r.appendChild(sym);
    } else {
      if (rPrTemplate) r.appendChild(rPrTemplate.cloneNode(true));
      const t = doc.createElementNS(W_NS, 'w:t');
      t.setAttribute('xml:space', 'preserve');
      t.textContent = part;
      r.appendChild(t);
    }
    p.appendChild(r);
  }
}

function replaceTextInNode(doc: Document, root: Element, findStr: string, replaceStr: string): boolean {
  if (!findStr) return false;
  const paras = Array.from(root.getElementsByTagNameNS(W_NS, 'p'));
  let changed = false;
  for (const p of paras) {
    const txt = getParagraphText(p);
    if (txt.includes(findStr)) {
      setParagraphText(doc, p, txt.split(findStr).join(replaceStr));
      changed = true;
    }
  }
  return changed;
}

export async function generateNhatKyWordDocx(
  templateBuffer: ArrayBuffer,
  nhatKyRows: NhatKyRow[],
  meta: WordExportMeta
): Promise<Blob> {
  if (nhatKyRows.length === 0) {
    throw new Error('Không có dòng Nhật ký nào để xuất Word.');
  }
  const zip = await JSZip.loadAsync(templateBuffer);
  const docXmlStr = await zip.file('word/document.xml')?.async('string');
  if (!docXmlStr) throw new Error('File mẫu Word không hợp lệ (thiếu word/document.xml).');

  const parser = new DOMParser();
  const doc = parser.parseFromString(docXmlStr, 'application/xml');
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
  if (!body) throw new Error('Không tìm thấy thẻ <w:body> trong file mẫu.');

  const bodyChildren = Array.from(body.childNodes).filter((n) => n.nodeType === 1) as Element[];
  const sectPr = bodyChildren.find((el) => el.localName === 'sectPr') || null;
  const templateNodes = bodyChildren.filter((el) => el.localName !== 'sectPr');

  for (const el of bodyChildren) {
    body.removeChild(el);
  }

  nhatKyRows.forEach((row, pageIdx) => {
    const wrapper = doc.createElementNS(W_NS, 'w:body');
    for (const tn of templateNodes) {
      wrapper.appendChild(tn.cloneNode(true));
    }

    const paras = Array.from(wrapper.getElementsByTagNameNS(W_NS, 'p'));
    let idxSec2Start = -1;
    let idxSec3Start = -1;

    paras.forEach((p, idx) => {
      const txt = getParagraphText(p).trim();
      if (/^Ngày\s+\d+.*tháng\s+\d+.*năm\s+\d+/i.test(txt)) {
        setParagraphText(
          doc,
          p,
          `Ngày ${String(row.ngayNT).padStart(2, '0')} tháng ${String(row.thangNT).padStart(2, '0')} năm ${row.namNT}`
        );
      } else if (/Thời tiết:/i.test(txt)) {
        if (row.isRain) {
          setParagraphWithCheckboxes(doc, p, '- Thời tiết: (□ nắng, ☑ mưa, □ mưa nhỏ, □ không mưa)');
        } else {
          setParagraphWithCheckboxes(doc, p, '- Thời tiết: (☑ nắng, □ mưa, □ mưa nhỏ, ☑ không mưa)');
        }
      } else if (/Thời gian thi công:/i.test(txt)) {
        // Giữ nguyên dòng mẫu "- Thời gian thi công: ( Bắt đầu từ:......giờ......phút . Kết thúc.......giờ.......phút)." — không tự điền giờ
      } else if (/Nhân lực,\s*máy móc,\s*vật liệu đảm bảo/i.test(txt)) {
        if (row.isRain) {
          setParagraphText(doc, p, 'Tạm nghỉ thi công do thời tiết mưa, bảo quản vật tư và thiết bị tại công trường.');
        }
      } else if (/2\.\s*Quá trình thực hiện thi công/i.test(txt)) {
        idxSec2Start = idx;
      } else if (/3\.\s*Các công tác an toàn lao động/i.test(txt)) {
        idxSec3Start = idx;
      } else if (/^Trang\s*\d+/i.test(txt)) {
        setParagraphText(doc, p, `Trang ${pageIdx + 1}`);
      }
    });

    // GIỮ ĐÚNG ngân sách 14 dòng hiển thị giữa mục 2 và mục 3 để MỖI NGÀY LUÔN NẰM TRỌN 1 TRANG
    if (idxSec2Start !== -1 && idxSec3Start !== -1 && idxSec3Start > idxSec2Start + 1) {
      const slotParas = paras.slice(idxSec2Start + 1, idxSec3Start);
      const sampleWorkP = slotParas[0];
      const workLines = row.tenCongViec
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter(Boolean);
      const hasLocationInLine = (ln: string) =>
        /\bK\d+\+\d+/i.test(ln) || /\bCN\d+/i.test(ln) || /\bC\d+/i.test(ln);
      const formattedLines = workLines.map((ln) => {
        if (!row.viTri || row.isRain || ln.includes(row.viTri) || hasLocationInLine(ln)) return ln;
        return `${ln.replace(/[.。]+$/, '')}: ${row.viTri}`;
      });
      const finalLines = formattedLines.length > 0 ? formattedLines : [row.tenCongViec];

      const usedVisualLines = finalLines.reduce(
        (sum, ln) => sum + Math.max(1, Math.ceil((ln.length + 2) / 58)),
        0
      );
      const budget = slotParas.length;
      const keepEmptyCount = Math.max(0, budget - usedVisualLines);
      const compactSz = usedVisualLines > 18 ? '20' : usedVisualLines >= budget ? '22' : null;

      const applyCompactStyle = (pNode: Element) => {
        if (!compactSz) return;
        let pPr = pNode.getElementsByTagNameNS(W_NS, 'pPr')[0];
        if (!pPr) {
          pPr = doc.createElementNS(W_NS, 'w:pPr');
          pNode.insertBefore(pPr, pNode.firstChild);
        }
        let spacing = pPr.getElementsByTagNameNS(W_NS, 'spacing')[0];
        if (!spacing) {
          spacing = doc.createElementNS(W_NS, 'w:spacing');
          pPr.appendChild(spacing);
        }
        spacing.setAttribute('w:before', '0');
        spacing.setAttribute('w:after', '0');
        spacing.setAttribute('w:line', '240');
        spacing.setAttribute('w:lineRule', 'auto');
        Array.from(pNode.getElementsByTagNameNS(W_NS, 'r')).forEach((r) => {
          let rPr = r.getElementsByTagNameNS(W_NS, 'rPr')[0];
          if (!rPr) {
            rPr = doc.createElementNS(W_NS, 'w:rPr');
            r.insertBefore(rPr, r.firstChild);
          }
          ['sz', 'szCs'].forEach((tag) => {
            let el = rPr.getElementsByTagNameNS(W_NS, tag)[0];
            if (!el) {
              el = doc.createElementNS(W_NS, `w:${tag}`);
              rPr.appendChild(el);
            }
            el.setAttribute('w:val', compactSz);
          });
        });
      };

      const filledCount = Math.min(finalLines.length, slotParas.length);
      for (let s = 0; s < filledCount; s++) {
        setParagraphText(doc, slotParas[s], `- ${finalLines[s]}`);
        applyCompactStyle(slotParas[s]);
      }

      // Giữ lại đúng số dòng trống còn dư trong ngân sách; xóa bớt dòng trống thừa nếu dòng công việc bị xuống hàng
      const emptySlots = slotParas.slice(filledCount);
      for (let e = 0; e < emptySlots.length; e++) {
        if (e < keepEmptyCount) {
          setParagraphText(doc, emptySlots[e], '');
        } else if (emptySlots[e].parentNode) {
          emptySlots[e].parentNode!.removeChild(emptySlots[e]);
        }
      }

      // Nếu ngày nào có nhiều hơn số slot mẫu, chèn thêm ngay sau slot cuối với cỡ chữ thu gọn để không tràn sang trang 2
      if (finalLines.length > slotParas.length && sampleWorkP.parentNode) {
        let anchor: Node = slotParas[slotParas.length - 1];
        for (let k = slotParas.length; k < finalLines.length; k++) {
          const clonedP = sampleWorkP.cloneNode(true) as Element;
          setParagraphText(doc, clonedP, `- ${finalLines[k]}`);
          applyCompactStyle(clonedP);
          sampleWorkP.parentNode.insertBefore(clonedP, anchor.nextSibling);
          anchor = clonedP;
        }
      }
    }

    // Tick ATLĐ nếu ngày làm việc (dùng cùng cỡ Wingdings cho cả ô đánh dấu & không đánh dấu)
    const cells = Array.from(wrapper.getElementsByTagNameNS(W_NS, 'tc'));
    for (let i = 0; i < cells.length; i++) {
      const t = getParagraphText(cells[i]).trim();
      if (t === '□ ;' || t === '□') {
        const pCell = cells[i].getElementsByTagNameNS(W_NS, 'p')[0];
        if (!pCell) continue;
        const prev = i > 0 ? getParagraphText(cells[i - 1]).trim() : '';
        if (!row.isRain && /^(Đầy đủ|Có)$/i.test(prev)) {
          setParagraphWithCheckboxes(doc, pCell, t.replace('□', '☑'));
        } else {
          setParagraphWithCheckboxes(doc, pCell, t);
        }
      }
    }

    // Chỉ thay tên đơn vị & cán bộ khi người dùng có nhập (chung cho mọi loại công trình)
    if (meta.investorName.trim()) {
      replaceTextInNode(doc, wrapper, 'Đ D. CHỦ ĐẦU TƯ', `ĐD. ${meta.investorName.trim().toUpperCase()}`);
    }
    if (meta.qlsdUnit.trim()) {
      replaceTextInNode(doc, wrapper, 'Đ D. ĐƠN VỊ QL&SD', `ĐD. ${meta.qlsdUnit.trim().toUpperCase()}`);
    }
    if (meta.coordUnitLabel.trim()) {
      replaceTextInNode(doc, wrapper, 'Đ D. HẠT QLĐĐ TIỀN HẢI', `ĐD. ${meta.coordUnitLabel.trim().toUpperCase()}`);
    }
    if (meta.investorPerson.trim()) replaceTextInNode(doc, wrapper, 'Trần Đức Thọ', meta.investorPerson.trim());
    if (meta.qlsdPerson.trim()) replaceTextInNode(doc, wrapper, 'Nguyễn Thị Phương', meta.qlsdPerson.trim());
    if (meta.coordPerson1.trim()) replaceTextInNode(doc, wrapper, 'Bùi Thị Liễu', meta.coordPerson1.trim());
    if (meta.contractorCommander.trim()) replaceTextInNode(doc, wrapper, 'Đoàn Mạnh Tường', meta.contractorCommander.trim());

    // Dùng pageBreakBefore ở đoạn đầu của ngày thứ 2 trở đi để KHÔNG sinh thêm đoạn trống cuối trang gây trang trắng xen kẽ
    if (pageIdx > 0) {
      const firstP = wrapper.getElementsByTagNameNS(W_NS, 'p')[0];
      if (firstP) {
        let pPr = firstP.getElementsByTagNameNS(W_NS, 'pPr')[0];
        if (!pPr) {
          pPr = doc.createElementNS(W_NS, 'w:pPr');
          firstP.insertBefore(pPr, firstP.firstChild);
        }
        if (!pPr.getElementsByTagNameNS(W_NS, 'pageBreakBefore')[0]) {
          const pbb = doc.createElementNS(W_NS, 'w:pageBreakBefore');
          pPr.appendChild(pbb);
        }
      }
    }

    for (const ch of Array.from(wrapper.childNodes)) {
      body.appendChild(ch);
    }
  });

  if (sectPr) body.appendChild(sectPr);

  const serializer = new XMLSerializer();
  zip.file('word/document.xml', serializer.serializeToString(doc));
  return await zip.generateAsync({ type: 'blob' });
}

export async function generatePhieuAndBbntWordDocx(
  templateBuffer: ArrayBuffer,
  listBienBanRows: DanhMucRow[],
  meta: WordExportMeta
): Promise<Blob> {
  const validRows = listBienBanRows.filter(
    (r) => r.tenCongViec && r.ngayNT !== '' && !(r.noiDung === '' && r.stt !== '' && /lớp\)/i.test(r.tenCongViec))
  );
  if (validRows.length === 0) {
    throw new Error('Không có đầu mục nghiệm thu hợp lệ trong List biên bản.');
  }

  const zip = await JSZip.loadAsync(templateBuffer);
  const docXmlStr = await zip.file('word/document.xml')?.async('string');
  if (!docXmlStr) throw new Error('File mẫu Word không hợp lệ (thiếu word/document.xml).');

  const parser = new DOMParser();
  const doc = parser.parseFromString(docXmlStr, 'application/xml');
  const body = doc.getElementsByTagNameNS(W_NS, 'body')[0];
  if (!body) throw new Error('Không tìm thấy thẻ <w:body> trong file mẫu.');

  const bodyChildren = Array.from(body.childNodes).filter((n) => n.nodeType === 1) as Element[];
  const sectPr = bodyChildren.find((el) => el.localName === 'sectPr') || null;
  const templateNodes = bodyChildren.filter((el) => el.localName !== 'sectPr');

  for (const el of bodyChildren) {
    body.removeChild(el);
  }

  validRows.forEach((row, idx) => {
    const seq = String(idx + 1).padStart(2, '0');
    const wrapper = doc.createElementNS(W_NS, 'w:body');
    for (const tn of templateNodes) {
      wrapper.appendChild(tn.cloneNode(true));
    }

    const ngayNT = String(row.ngayNT || '').padStart(2, '0');
    const thangNT = String(row.thangNT || '').padStart(2, '0');
    const namNT = String(row.namNT || 2026);
    const ngayYC = String(row.ngayYC || row.ngayNT || '').padStart(2, '0');
    const thangYC = String(row.thangYC || row.thangNT || '').padStart(2, '0');
    const namYC = String(row.namYC || row.namNT || 2026);

    const parseTime = (t: string, defH: string, defM: string) => {
      const m = t.match(/(\d{1,2})\s*h[.:]?\s*(\d{0,2})/i);
      if (!m) return { h: defH, m: defM };
      return { h: m[1].padStart(2, '0'), m: (m[2] || '00').padStart(2, '0') };
    };
    const tStart = parseTime(row.tu, '14', '30');
    const tEnd = parseTime(row.den, '15', '30');
    const province = meta.province.trim() || '......';

    // Thay thông tin công trình chung cho mọi dự án khi người dùng có nhập
    if (meta.packageName.trim()) {
      const pkg = meta.packageName.trim();
      replaceTextInNode(
        doc,
        wrapper,
        'Thi công xây dựng công trình thuộc Báo cáo kinh tế - kỹ thuật Duy tu bảo dưỡng đê điều năm 2026, tỉnh Hưng Yên',
        pkg
      );
      // BBNT mục 5 có biến thể chữ thường và thiếu khoảng trắng sau dấu phẩy ("2026,tỉnh Hưng Yên")
      const pkgLower = pkg.charAt(0).toLowerCase() + pkg.slice(1);
      replaceTextInNode(
        doc,
        wrapper,
        'thi công xây dựng công trình thuộc Báo cáo kinh tế - kỹ thuật Duy tu bảo dưỡng đê điều năm 2026,tỉnh Hưng Yên',
        pkgLower
      );
      replaceTextInNode(
        doc,
        wrapper,
        'thi công xây dựng công trình thuộc Báo cáo kinh tế - kỹ thuật Duy tu bảo dưỡng đê điều năm 2026, tỉnh Hưng Yên',
        pkgLower
      );
    }
    if (meta.projectTitle.trim()) {
      replaceTextInNode(doc, wrapper, 'Sửa chữa, gia cố mặt đê, mái đê đoạn từ', meta.projectTitle.trim());
      const parasRm = Array.from(wrapper.getElementsByTagNameNS(W_NS, 'p'));
      for (const pRm of parasRm) {
        if (getParagraphText(pRm).trim() === 'K9+300-K9+930 đê Hữu Trà Lý xã Thư Trì') {
          pRm.parentNode?.removeChild(pRm);
        }
      }
    }

    // Đảm bảo Phiếu YCNT (trang 1) và Biên bản Nghiệm thu (trang 2) luôn tách trang sạch sẽ, tránh 2 break liên tiếp gây trang trắng
    const hasPageBreakInNode = (node: Element): boolean => {
      const brs = Array.from(node.getElementsByTagNameNS(W_NS, 'br'));
      if (brs.some((b) => b.getAttribute('w:type') === 'page' || b.getAttribute('type') === 'page')) {
        return true;
      }
      return node.getElementsByTagNameNS(W_NS, 'pageBreakBefore').length > 0;
    };
    const wrapperChildren = Array.from(wrapper.childNodes).filter((n) => n.nodeType === 1) as Element[];
    for (let wi = 1; wi < wrapperChildren.length; wi++) {
      const el = wrapperChildren[wi];
      if (el.localName === 'p' && /CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM/i.test(getParagraphText(el))) {
        const prev = wrapperChildren[wi - 1];
        const prevHasBreak = hasPageBreakInNode(prev);
        const elHasBreak = hasPageBreakInNode(el);
        if (prevHasBreak && elHasBreak) {
          if (!getParagraphText(prev).trim()) {
            prev.parentNode?.removeChild(prev);
          } else {
            Array.from(prev.getElementsByTagNameNS(W_NS, 'br')).forEach((b) => {
              if (b.getAttribute('w:type') === 'page' || b.getAttribute('type') === 'page') {
                b.parentNode?.removeChild(b);
              }
            });
          }
        } else if (!prevHasBreak && !elHasBreak) {
          wrapper.insertBefore(createPageBreakParagraph(doc), el);
        }
        break;
      }
    }
    if (meta.contractInfo.trim()) {
      replaceTextInNode(
        doc,
        wrapper,
        'HD2600247658_2609291045 ngày 1/10/2026',
        meta.contractInfo.trim()
      );
    }
    if (meta.decreeInfo.trim()) {
      replaceTextInNode(
        doc,
        wrapper,
        'Nghị định số 207/2026/NĐ-CP ngày 15/6/2026 Quy định chi tiết một số điều của Luật Xây dựng về quản lý chất lượng, thi công xây dựng và bảo trì công trình xây dựng',
        meta.decreeInfo.trim()
      );
    }
    if (meta.investorName.trim()) {
      replaceTextInNode(doc, wrapper, 'Chi cục thủy lợi tỉnh Hưng Yên', meta.investorName.trim());
    }
    if (meta.tvgsCompany.trim()) {
      replaceTextInNode(doc, wrapper, 'Công ty TNHH Tư vấn và xây dựng Thái Hưng', meta.tvgsCompany.trim());
      replaceTextInNode(doc, wrapper, 'Công ty TNHH tư vấn và xây dựng Thái Hưng', meta.tvgsCompany.trim());
    }
    if (meta.contractorGroup.trim()) {
      replaceTextInNode(doc, wrapper, 'LIÊN DANH DUY TU BẢO DƯỠNG ĐÊ ĐIỀU NĂM 2026, TỈNH HƯNG YÊN', meta.contractorGroup.trim().toUpperCase());
      replaceTextInNode(doc, wrapper, 'Liên danh Duy tu bảo dưỡng đê điều năm 2026, tỉnh Hưng Yên', meta.contractorGroup.trim());
    }
    if (meta.province.trim()) {
      const rawProv = meta.province.trim();
      const provTitle = /^(tỉnh|tp\.?|thành phố)\s+/i.test(rawProv) ? rawProv : `Tỉnh ${rawProv}`;
      const provLower = /^(tỉnh|tp\.?|thành phố)\s+/i.test(rawProv) ? rawProv : `tỉnh ${rawProv}`;
      replaceTextInNode(doc, wrapper, 'Tỉnh Hưng Yên', provTitle);
      replaceTextInNode(doc, wrapper, 'tỉnh Hưng Yên', provLower);
      replaceTextInNode(doc, wrapper, 'TỈNH HƯNG YÊN', provTitle.toUpperCase());
    }
    if (meta.contractorLead.trim()) {
      replaceTextInNode(doc, wrapper, 'Công ty Cổ phần Xây dựng Hải Phong', meta.contractorLead.trim());
    }
    if (meta.coordUnitLabel.trim()) {
      replaceTextInNode(doc, wrapper, 'b. Hạt QLĐĐ khu vực....', `b. ${meta.coordUnitLabel.trim()}`);
      replaceTextInNode(doc, wrapper, 'Hạt QLĐĐ khu vực ….', meta.coordUnitLabel.trim());
      replaceTextInNode(doc, wrapper, 'HẠT QLĐĐ KHU VỰC VŨ THƯ', meta.coordUnitLabel.trim().toUpperCase());
      replaceTextInNode(doc, wrapper, '- Hạt QLĐĐ khu vực ......... (để phối hợp);', `- ${meta.coordUnitLabel.trim()} (để phối hợp);`);
    }

    // Kiểm tra xem mẫu có dòng "2. Vị trí:" riêng hay không
    const allParasCheck = Array.from(wrapper.getElementsByTagNameNS(W_NS, 'p'));
    const hasSeparateLocationLine = allParasCheck.some((p) => /^\d+\.\s*Vị trí:/i.test(getParagraphText(p).trim()));
    const isInsideTable = (el: Element): boolean => {
      let cur: Node | null = el.parentNode;
      while (cur && cur !== wrapper) {
        if (cur.nodeType === 1 && ((cur as Element).localName === 'tc' || (cur as Element).localName === 'tbl')) {
          return true;
        }
        cur = cur.parentNode;
      }
      return false;
    };

    let seenFirstHeaderDate = false;
    let removeNextDots = false;

    for (const p of allParasCheck) {
      const txt = getParagraphText(p);
      const trimmed = txt.trim();

      if (removeNextDots && /^[.\s…]+$/.test(trimmed)) {
        p.parentNode?.removeChild(p);
        removeNextDots = false;
        continue;
      }
      removeNextDots = false;

      // 1. Số hiệu Phiếu YC & Biên bản
      if (/\/PYCNT-CVXD/i.test(txt)) {
        setParagraphText(doc, p, `Số: ${seq}/PYCNT-CVXD`);
      } else if (/^Số:\s*[.…]+/i.test(trimmed)) {
        setParagraphText(doc, p, `Số: ${seq}/BBNT-CVXD`);
      }
      // 2. Thời gian nghiệm thu / Bắt đầu / Kết thúc (PHẢI kiểm tra TRƯỚC dòng ngày tháng tiêu đề!)
      else if (/^Thời gian nghiệm thu:/i.test(trimmed)) {
        setParagraphText(
          doc,
          p,
          `Thời gian nghiệm thu: ${tStart.h} giờ ${tStart.m} phút, ngày ${ngayNT} tháng ${thangNT} năm ${namNT}.`
        );
      } else if (/^-\s*Bắt đầu:/i.test(trimmed)) {
        setParagraphText(
          doc,
          p,
          `- Bắt đầu: ${tStart.h} giờ ${tStart.m} phút, ngày ${ngayNT} tháng ${thangNT} năm ${namNT}.`
        );
      } else if (/^-\s*Kết thúc:/i.test(trimmed)) {
        setParagraphText(
          doc,
          p,
          `- Kết thúc: ${tEnd.h} giờ ${tEnd.m} phút, ngày ${ngayNT} tháng ${thangNT} năm ${namNT}.`
        );
      }
      // 3. Dòng ngày tháng ở đầu Phiếu YC & đầu Biên bản
      else if (/^(?:.+,\s*)?ngày\s+[.\s…]*tháng\s+[.\s…]*năm\s+\d*/i.test(trimmed)) {
        if (!seenFirstHeaderDate) {
          seenFirstHeaderDate = true;
          setParagraphText(doc, p, `${province}, ngày ${ngayYC} tháng ${thangYC} năm ${namYC}`);
        } else {
          setParagraphText(doc, p, `${province}, ngày ${ngayNT} tháng ${thangNT} năm ${namNT}`);
        }
      }
      // 4. Nội dung Phiếu YC & Đối tượng nghiệm thu + Vị trí
      else if (/đã thi công hoàn thành công việc xây dựng:/i.test(txt)) {
        setParagraphText(
          doc,
          p,
          `Đơn vị thi công chúng tôi đã thi công hoàn thành công việc xây dựng: ${row.tenCongViec} (${row.viTri})`
        );
        removeNextDots = true;
      } else if (/^(I|1)\.\s*Đối tượng nghiệm thu:/i.test(trimmed)) {
        const prefix = trimmed.match(/^(I|1)\.\s*Đối tượng nghiệm thu:/i)?.[0] || 'I. Đối tượng nghiệm thu:';
        const val = hasSeparateLocationLine ? `${row.tenCongViec}` : `${row.tenCongViec} (${row.viTri})`;
        setParagraphText(doc, p, `${prefix} ${val}`);
        removeNextDots = true;
      } else if (/^\d+\.\s*Vị trí:/i.test(trimmed)) {
        const prefix = trimmed.match(/^\d+\.\s*Vị trí:/i)?.[0] || '2. Vị trí:';
        setParagraphText(doc, p, `${prefix} ${row.viTri}`);
      }
      // 5. Thành phần tham gia — chỉ thay dòng danh sách (ngoài bảng chữ ký), giữ tab rõ ràng trước "Chức vụ:" và chỉ thay khi có nhập
      else if (!isInsideTable(p) && /Bùi Bảo Việt/i.test(txt) && (meta.tvgsPerson2.trim() || meta.tvgsRole2.trim())) {
        const name = meta.tvgsPerson2.trim() || '........................';
        const role = meta.tvgsRole2.trim() || '........................';
        setParagraphText(doc, p, `- Ông/Bà: ${name}\tChức vụ: ${role}`);
      } else if (!isInsideTable(p) && /^-\s*Ông:.*Chức vụ:/i.test(trimmed) && (meta.tvgsPerson1.trim() || meta.tvgsRole1.trim())) {
        const name = meta.tvgsPerson1.trim() || '........................';
        const role = meta.tvgsRole1.trim() || '........................';
        setParagraphText(doc, p, `- Ông/Bà: ${name}\tChức vụ: ${role}`);
      } else if (!isInsideTable(p) && /Trương Văn Linh/i.test(txt) && (meta.coordPerson1.trim() || meta.coordRole1.trim())) {
        const name = meta.coordPerson1.trim() || '........................';
        const role = meta.coordRole1.trim() || '........................';
        setParagraphText(doc, p, `- Ông/Bà: ${name}\tChức vụ: ${role}`);
      } else if (!isInsideTable(p) && /Nguyễn Đức Đạt/i.test(txt) && (meta.coordPerson2.trim() || meta.coordRole2.trim())) {
        const name = meta.coordPerson2.trim() || '........................';
        const role = meta.coordRole2.trim() || '........................';
        setParagraphText(doc, p, `- Ông/Bà: ${name}\tChức vụ: ${role}`);
      } else if (!isInsideTable(p) && /Hoàng Trọng Quỳnh/i.test(txt) && (meta.contractorCommander.trim() || meta.contractorCommanderRole.trim())) {
        const name = meta.contractorCommander.trim() || '........................';
        const role = meta.contractorCommanderRole.trim() || '........................';
        setParagraphText(doc, p, `+ Ông/Bà: ${name}\tChức vụ: ${role}`);
      } else if (!isInsideTable(p) && /^\+\s*Ông:.*Chức vụ:/i.test(trimmed) && (meta.contractorTech2.trim() || meta.contractorTech2Role.trim())) {
        const name = meta.contractorTech2.trim() || '........................';
        const role = meta.contractorTech2Role.trim() || '........................';
        setParagraphText(doc, p, `+ Ông/Bà: ${name}\tChức vụ: ${role}`);
      }
      // 6. Đánh giá chất lượng
      else if (/Đánh giá về chất lượng công việc xây dựng:/i.test(txt) && row.noiDung) {
        setParagraphText(doc, p, `- Đánh giá về chất lượng công việc xây dựng: ${row.noiDung}`);
      }
    }

    // Cập nhật tên ở bảng chữ ký nếu người dùng có nhập (hoặc giữ trống/mẫu)
    if (meta.contractorCommander.trim()) {
      replaceTextInNode(doc, wrapper, 'Hoàng Trọng Quỳnh', meta.contractorCommander.trim());
    }
    if (meta.tvgsPerson2.trim()) {
      replaceTextInNode(doc, wrapper, 'Bùi Bảo Việt', meta.tvgsPerson2.trim());
    }
    if (meta.coordPerson1.trim()) {
      replaceTextInNode(doc, wrapper, 'Trương Văn Linh', meta.coordPerson1.trim());
    }
    if (meta.coordPerson2.trim()) {
      replaceTextInNode(doc, wrapper, 'Nguyễn Đức Đạt', meta.coordPerson2.trim());
    }

    // Dùng pageBreakBefore ở đoạn đầu của bộ thứ 2 trở đi để tránh trang trắng xen kẽ
    if (idx > 0) {
      const firstP = wrapper.getElementsByTagNameNS(W_NS, 'p')[0];
      if (firstP) {
        let pPr = firstP.getElementsByTagNameNS(W_NS, 'pPr')[0];
        if (!pPr) {
          pPr = doc.createElementNS(W_NS, 'w:pPr');
          firstP.insertBefore(pPr, firstP.firstChild);
        }
        if (!pPr.getElementsByTagNameNS(W_NS, 'pageBreakBefore')[0]) {
          const pbb = doc.createElementNS(W_NS, 'w:pageBreakBefore');
          pPr.appendChild(pbb);
        }
      }
    }

    for (const ch of Array.from(wrapper.childNodes)) {
      body.appendChild(ch);
    }
  });

  if (sectPr) body.appendChild(sectPr);

  const serializer = new XMLSerializer();
  zip.file('word/document.xml', serializer.serializeToString(doc));
  return await zip.generateAsync({ type: 'blob' });
}
