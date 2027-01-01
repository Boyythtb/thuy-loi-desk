import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import type { DanhMucRow, NhatKyRow } from './danhMucEngine';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export interface WordExportMeta {
  province: string;
  packageName: string;
  projectTitle: string;
  locationText: string;
  contractInfo: string;
  investorName: string;
  investorPerson: string;
  qlsdUnit: string;
  qlsdPerson: string;
  hatQlddName: string;
  hatQlddPerson1: string;
  hatQlddPerson2: string;
  tvgsCompany: string;
  tvgsPerson1: string;
  tvgsPerson2: string;
  contractorLead: string;
  contractorCommander: string;
}

export const DEFAULT_WORD_META: WordExportMeta = {
  province: 'Hưng Yên',
  packageName: 'Thi công xây dựng công trình thuộc Báo cáo kinh tế - kỹ thuật Duy tu bảo dưỡng đê điều năm 2026, tỉnh Hưng Yên',
  projectTitle: 'Sửa chữa, gia cố mặt đê, mái đê đoạn từ K26+650-K27+700 đê Hữu Luộc',
  locationText: 'Tỉnh Hưng Yên',
  contractInfo: 'HD2600247658_2609291045 ngày 1/10/2026',
  investorName: 'Chi cục thủy lợi tỉnh Hưng Yên',
  investorPerson: 'Cán bộ giám sát CĐT',
  qlsdUnit: 'Đơn vị QL&SD',
  qlsdPerson: 'Cán bộ giám sát',
  hatQlddName: 'Hạt QLĐĐ khu vực',
  hatQlddPerson1: 'Cán bộ giám sát 1',
  hatQlddPerson2: 'Cán bộ giám sát 2',
  tvgsCompany: 'Công ty TNHH Tư vấn và xây dựng Thái Hưng',
  tvgsPerson1: 'Giám sát trưởng',
  tvgsPerson2: 'Giám sát viên',
  contractorLead: 'Công ty Cổ phần Xây dựng Hải Phong',
  contractorCommander: 'Chỉ huy trưởng công trình',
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

  const bbSheetName = wb.SheetNames.find((n) => /list\s*bien\s*ban/i.test(n)) || wb.SheetNames[0];
  if (bbSheetName && wb.Sheets[bbSheetName]) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[bbSheetName], { header: 1, defval: '' });
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const ten = cleanStr(r[1]);
      if (!ten) continue;
      listBienBan.push({
        stt: toNumOrEmpty(r[0]),
        tenCongViec: ten,
        viTri: cleanStr(r[2]) || 'Tại công trình',
        ngayNT: toNumOrEmpty(r[3]),
        thangNT: toNumOrEmpty(r[4]),
        namNT: toNumOrEmpty(r[5]),
        ngayYC: toNumOrEmpty(r[6]),
        thangYC: toNumOrEmpty(r[7]),
        namYC: toNumOrEmpty(r[8]),
        tu: cleanStr(r[9]) || '14h30',
        den: cleanStr(r[10]) || '15h30',
        ngayBatDau: cleanStr(r[11]),
        soNgay: toNumOrEmpty(r[12]),
        ngayKetThuc: cleanStr(r[13]),
        ngayLayMauDoChat: cleanStr(r[14]),
        viTriLayMauPS: cleanStr(r[15]),
        viTriLayMauPD: cleanStr(r[16]),
        loaiVatLieu: cleanStr(r[17]),
        noiDung: cleanStr(r[18] ?? r[11]),
      });
    }
  }

  const nkSheetName = wb.SheetNames.find((n) => /nhật\s*ký|nhat\s*ky/i.test(n));
  if (nkSheetName && wb.Sheets[nkSheetName]) {
    const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[nkSheetName], { header: 1, defval: '' });
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const ten = cleanStr(r[1]);
      const ngay = toNumOrEmpty(r[3]);
      const thang = toNumOrEmpty(r[4]);
      const nam = toNumOrEmpty(r[5]);
      if (!ten || ngay === '' || thang === '' || nam === '') continue;
      nhatKy.push({
        stt: Number(r[0]) || nhatKy.length + 1,
        tenCongViec: ten,
        viTri: cleanStr(r[2]) || 'Tại công trình',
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
 * Thay toàn bộ text của một đoạn <w:p> mà vẫn giữ nguyên định dạng <w:pPr> và <w:rPr> đầu tiên.
 */
function setParagraphText(doc: Document, p: Element, newText: string): void {
  const runs = Array.from(p.getElementsByTagNameNS(W_NS, 'r'));
  const firstRPr = runs.length > 0 ? runs[0].getElementsByTagNameNS(W_NS, 'rPr')[0]?.cloneNode(true) : null;
  for (const r of runs) {
    if (r.parentNode === p) {
      p.removeChild(r);
    }
  }
  // Xóa luôn mọi child ngoài pPr (như bookmarkStart/End nếu cần giữ pPr thôi)
  const children = Array.from(p.childNodes);
  for (const ch of children) {
    if (ch.nodeType === 1 && (ch as Element).localName !== 'pPr') {
      p.removeChild(ch);
    }
  }
  const newR = doc.createElementNS(W_NS, 'w:r');
  if (firstRPr) newR.appendChild(firstRPr);
  const newT = doc.createElementNS(W_NS, 'w:t');
  newT.setAttribute('xml:space', 'preserve');
  newT.textContent = newText;
  newR.appendChild(newT);
  p.appendChild(newR);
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

function replaceTextInNode(doc: Document, root: Element, findStr: string, replaceStr: string): boolean {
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

  // Xóa body cũ để dựng lại nhiều trang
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
        setParagraphText(doc, p, `Ngày ${String(row.ngayNT).padStart(2, '0')} tháng ${String(row.thangNT).padStart(2, '0')} năm ${row.namNT}`);
      } else if (/Thời tiết:/i.test(txt)) {
        if (row.isRain) {
          setParagraphText(doc, p, '- Thời tiết: (□ nắng, ☑ mưa, □ mưa nhỏ, □ không mưa)');
        } else {
          setParagraphText(doc, p, '- Thời tiết: (☑ nắng, □ mưa, □ mưa nhỏ, ☑ không mưa)');
        }
      } else if (/Thời gian thi công:/i.test(txt)) {
        if (row.isRain) {
          setParagraphText(doc, p, '- Thời gian thi công: Nghỉ thi công do trời mưa.');
        } else {
          setParagraphText(doc, p, '- Thời gian thi công: (Bắt đầu từ: 07 giờ 00 phút . Kết thúc: 17 giờ 00 phút).');
        }
      } else if (/1\.\s*Kiểm tra nhân lực/i.test(txt)) {
        // Giữ tiêu đề mục 1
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

    // Cập nhật các dòng công việc trong mục 2
    if (idxSec2Start !== -1 && idxSec3Start !== -1 && idxSec3Start > idxSec2Start) {
      const sampleWorkP = paras[idxSec2Start + 1];
      const workLines = row.tenCongViec
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter(Boolean);
      const formattedLines = workLines.map((ln) =>
        row.viTri && !ln.includes(row.viTri) && !row.isRain ? `${ln} (${row.viTri})` : ln
      );
      const finalLines = formattedLines.length > 0 ? formattedLines : [row.tenCongViec];

      // Xóa các dòng mẫu cũ giữa mục 2 và mục 3 (trừ dòng đầu để clone)
      const parentOfSec2 = sampleWorkP.parentNode;
      for (let k = idxSec2Start + 2; k < idxSec3Start; k++) {
        const pDel = paras[k];
        if (pDel.parentNode === parentOfSec2) {
          parentOfSec2?.removeChild(pDel);
        }
      }
      if (parentOfSec2) {
        setParagraphText(doc, sampleWorkP, `- ${finalLines[0]}`);
        let anchor: Node = sampleWorkP;
        for (let k = 1; k < finalLines.length; k++) {
          const clonedP = sampleWorkP.cloneNode(true) as Element;
          setParagraphText(doc, clonedP, `- ${finalLines[k]}`);
          parentOfSec2.insertBefore(clonedP, anchor.nextSibling);
          anchor = clonedP;
        }
      }
    }

    // Tick ATLĐ nếu không mưa
    if (!row.isRain) {
      replaceTextInNode(doc, wrapper, 'Đầy đủ\t□ ;', 'Đầy đủ\t☑ ;');
      replaceTextInNode(doc, wrapper, 'Có\t□ ;', 'Có\t☑ ;');
      // Bảng ATLĐ dạng ô riêng
      const cells = Array.from(wrapper.getElementsByTagNameNS(W_NS, 'tc'));
      for (let i = 0; i < cells.length; i++) {
        const t = getParagraphText(cells[i]).trim();
        if ((t === '□ ;' || t === '□') && i > 0) {
          const prev = getParagraphText(cells[i - 1]).trim();
          if (/^(Đầy đủ|Có)$/i.test(prev)) {
            const pCell = cells[i].getElementsByTagNameNS(W_NS, 'p')[0];
            if (pCell) setParagraphText(doc, pCell, t.replace('□', '☑'));
          }
        }
      }
    }

    // Cập nhật tên cán bộ 4 bên nếu người dùng có điền
    if (meta.hatQlddName) replaceTextInNode(doc, wrapper, 'Đ D. HẠT QLĐĐ TIỀN HẢI', `ĐD. ${meta.hatQlddName.toUpperCase()}`);
    if (meta.investorPerson) replaceTextInNode(doc, wrapper, 'Trần Đức Thọ', meta.investorPerson);
    if (meta.qlsdPerson) replaceTextInNode(doc, wrapper, 'Nguyễn Thị Phương', meta.qlsdPerson);
    if (meta.hatQlddPerson1) replaceTextInNode(doc, wrapper, 'Bùi Thị Liễu', meta.hatQlddPerson1);
    if (meta.contractorCommander) replaceTextInNode(doc, wrapper, 'Đoàn Mạnh Tường', meta.contractorCommander);

    // Đưa các node con của trang này vào body chính
    for (const ch of Array.from(wrapper.childNodes)) {
      body.appendChild(ch);
    }
    if (pageIdx < nhatKyRows.length - 1) {
      body.appendChild(createPageBreakParagraph(doc));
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

    // Thay thông tin chung công trình
    if (meta.packageName) {
      replaceTextInNode(
        doc,
        wrapper,
        'Thi công xây dựng công trình thuộc Báo cáo kinh tế - kỹ thuật Duy tu bảo dưỡng đê điều năm 2026, tỉnh Hưng Yên',
        meta.packageName
      );
    }
    if (meta.projectTitle) {
      replaceTextInNode(doc, wrapper, 'Sửa chữa, gia cố mặt đê, mái đê đoạn từ', meta.projectTitle);
      replaceTextInNode(doc, wrapper, 'K9+300-K9+930 đê Hữu Trà Lý xã Thư Trì', '');
    }
    if (meta.tvgsCompany) {
      replaceTextInNode(doc, wrapper, 'Công ty TNHH Tư vấn và xây dựng Thái Hưng', meta.tvgsCompany);
      replaceTextInNode(doc, wrapper, 'Công ty TNHH tư vấn và xây dựng Thái Hưng', meta.tvgsCompany);
    }
    if (meta.contractorLead) {
      replaceTextInNode(doc, wrapper, 'Công ty Cổ phần Xây dựng Hải Phong', meta.contractorLead);
    }
    if (meta.contractorCommander) {
      replaceTextInNode(doc, wrapper, 'Hoàng Trọng Quỳnh', meta.contractorCommander);
    }
    if (meta.tvgsPerson2) {
      replaceTextInNode(doc, wrapper, 'Bùi Bảo Việt', meta.tvgsPerson2);
    }
    if (meta.hatQlddName) {
      replaceTextInNode(doc, wrapper, 'Hạt QLĐĐ khu vực ….', meta.hatQlddName);
      replaceTextInNode(doc, wrapper, 'HẠT QLĐĐ KHU VỰC VŨ THƯ', meta.hatQlddName.toUpperCase());
    }
    if (meta.hatQlddPerson1) replaceTextInNode(doc, wrapper, 'Trương Văn Linh', meta.hatQlddPerson1);
    if (meta.hatQlddPerson2) replaceTextInNode(doc, wrapper, 'Nguyễn Đức Đạt', meta.hatQlddPerson2);

    const paras = Array.from(wrapper.getElementsByTagNameNS(W_NS, 'p'));
    let seenFirstDate = false;
    let removeNextDots = false;

    for (const p of paras) {
      const txt = getParagraphText(p);
      if (removeNextDots && /^[.\s…]+$/.test(txt.trim())) {
        p.parentNode?.removeChild(p);
        removeNextDots = false;
        continue;
      }
      removeNextDots = false;

      if (/\/PYCNT-CVXD/i.test(txt)) {
        setParagraphText(doc, p, `Số: ${seq}/PYCNT-CVXD`);
      } else if (/ngày\s+tháng\s+năm\s+202/i.test(txt) || /ngày\s+…*\s*tháng\s+…*\s*năm/i.test(txt)) {
        if (!seenFirstDate) {
          seenFirstDate = true;
          setParagraphText(doc, p, `${meta.province}, ngày ${ngayYC} tháng ${thangYC} năm ${namYC}`);
        } else {
          setParagraphText(doc, p, `${meta.province}, ngày ${ngayNT} tháng ${thangNT} năm ${namNT}`);
        }
      } else if (/đã thi công hoàn thành công việc xây dựng:/i.test(txt)) {
        setParagraphText(
          doc,
          p,
          `Đơn vị thi công chúng tôi đã thi công hoàn thành công việc xây dựng: ${row.tenCongViec} (${row.viTri})`
        );
        removeNextDots = true;
      } else if (/^Thời gian nghiệm thu:/i.test(txt.trim())) {
        setParagraphText(
          doc,
          p,
          `Thời gian nghiệm thu: ${tStart.h} giờ ${tStart.m} phút, ngày ${ngayNT} tháng ${thangNT} năm ${namNT}.`
        );
      } else if (/^Số:\s*[.…]+/i.test(txt.trim())) {
        setParagraphText(doc, p, `Số: ${seq}/BBNT-CVXD`);
      } else if (/^I\.\s*Đối tượng nghiệm thu:/i.test(txt.trim())) {
        setParagraphText(doc, p, `I. Đối tượng nghiệm thu: ${row.tenCongViec} — Vị trí: ${row.viTri}`);
        removeNextDots = true;
      } else if (/^-\s*Bắt đầu:/i.test(txt.trim())) {
        setParagraphText(
          doc,
          p,
          `- Bắt đầu: ${tStart.h} giờ ${tStart.m} phút, ngày ${ngayNT} tháng ${thangNT} năm ${namNT}.`
        );
      } else if (/^-\s*Kết thúc:/i.test(txt.trim())) {
        setParagraphText(
          doc,
          p,
          `- Kết thúc: ${tEnd.h} giờ ${tEnd.m} phút, ngày ${ngayNT} tháng ${thangNT} năm ${namNT}.`
        );
      } else if (/Đánh giá về chất lượng công việc xây dựng:/i.test(txt) && row.noiDung) {
        setParagraphText(
          doc,
          p,
          `- Đánh giá về chất lượng công việc xây dựng: ${row.noiDung}`
        );
      }
    }

    for (const ch of Array.from(wrapper.childNodes)) {
      body.appendChild(ch);
    }
    if (idx < validRows.length - 1) {
      body.appendChild(createPageBreakParagraph(doc));
    }
  });

  if (sectPr) body.appendChild(sectPr);

  const serializer = new XMLSerializer();
  zip.file('word/document.xml', serializer.serializeToString(doc));
  return await zip.generateAsync({ type: 'blob' });
}
