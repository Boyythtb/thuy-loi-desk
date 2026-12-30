import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';

const FONT = 'Times New Roman';

const THIN_BORDER = {
  top: { style: BorderStyle.SINGLE, size: 4, color: '222222' },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: '222222' },
  left: { style: BorderStyle.SINGLE, size: 4, color: '222222' },
  right: { style: BorderStyle.SINGLE, size: 4, color: '222222' },
};

const NO_BORDER = {
  top: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  bottom: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  left: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
  right: { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' },
};

/** Parse inline **bold** và *italic* thành mảng TextRun chuẩn Word */
function parseInlineRuns(text: string, size = 26, forceBold = false, forceItalic = false): TextRun[] {
  const runs: TextRun[] = [];
  const regex = /(\*\*[^*]+\*\*|\*[^*]+\*)/g;
  let lastIndex = 0;
  let match: RegExpExecArray | null;

  while ((match = regex.exec(text)) !== null) {
    if (match.index > lastIndex) {
      runs.push(
        new TextRun({
          text: text.slice(lastIndex, match.index),
          font: FONT,
          size,
          bold: forceBold,
          italics: forceItalic,
        })
      );
    }
    const token = match[0];
    if (token.startsWith('**') && token.endsWith('**')) {
      runs.push(
        new TextRun({
          text: token.slice(2, -2),
          font: FONT,
          size,
          bold: true,
          italics: forceItalic,
        })
      );
    } else if (token.startsWith('*') && token.endsWith('*')) {
      runs.push(
        new TextRun({
          text: token.slice(1, -1),
          font: FONT,
          size,
          bold: forceBold,
          italics: true,
        })
      );
    }
    lastIndex = regex.lastIndex;
  }

  if (lastIndex < text.length) {
    runs.push(
      new TextRun({
        text: text.slice(lastIndex),
        font: FONT,
        size,
        bold: forceBold,
        italics: forceItalic,
      })
    );
  }
  return runs.length > 0 ? runs : [new TextRun({ text, font: FONT, size, bold: forceBold, italics: forceItalic })];
}

function isSeparatorRow(cells: string[]): boolean {
  return cells.length > 0 && cells.every((c) => /^[-:\s]+$/.test(c));
}

function splitMarkdownTableRow(line: string): string[] {
  return line
    .trim()
    .replace(/^\|/, '')
    .replace(/\|$/, '')
    .split('|')
    .map((c) => c.trim());
}

/** Nếu câu trả lời có bọc văn bản giữa 2 dấu --- thì tách lấy đúng phần ruột văn bản */
function extractMainDocumentBody(markdown: string): string {
  const parts = markdown.split(/^\s*---+\s*$/m);
  if (parts.length >= 3) {
    // Lấy đoạn dài nhất ở giữa các dấu ---
    const middle = parts.slice(1, -1).join('\n\n').trim();
    if (middle.length > 80) return middle;
  }
  return markdown.trim();
}

function isSignatureTable(rows: string[][]): boolean {
  const flat = rows.flat().join(' ').toLowerCase();
  return (
    rows.length <= 3 &&
    (flat.includes('ký, ghi rõ họ tên') ||
      flat.includes('bên giao') ||
      flat.includes('bên nhận') ||
      flat.includes('giám sát') ||
      flat.includes('người lập') ||
      flat.includes('chỉ huy trưởng'))
  );
}

/** Xuất Markdown từ AI thành file Microsoft Word (.docx) thật, có bảng, in đậm, căn giữa Quốc hiệu */
export async function exportMarkdownToDocx(markdown: string, filenameBase = 'VanBan-AI'): Promise<void> {
  const cleanMd = extractMainDocumentBody(markdown);
  const lines = cleanMd.split(/\r?\n/);
  const children: (Paragraph | Table)[] = [];

  let i = 0;
  while (i < lines.length) {
    const rawLine = lines[i];
    const trimmed = rawLine.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // Bỏ dòng kẻ ngang trang trí (---, *----------------*)
    if (/^\*?-{3,}\*?$/.test(trimmed)) {
      if (trimmed.includes('---') && children.length > 0 && children.length <= 3) {
        children.push(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 140 },
            children: [new TextRun({ text: '──────────────────────', font: FONT, size: 18 })],
          })
        );
      }
      i++;
      continue;
    }

    // Khối bảng Markdown
    if (trimmed.startsWith('|') && trimmed.endsWith('|')) {
      const tableRowsRaw: string[][] = [];
      while (i < lines.length) {
        const tl = lines[i].trim();
        if (!tl.startsWith('|') || !tl.endsWith('|')) break;
        const cells = splitMarkdownTableRow(tl);
        if (!isSeparatorRow(cells)) {
          tableRowsRaw.push(cells);
        }
        i++;
      }

      if (tableRowsRaw.length > 0) {
        const colCount = Math.max(...tableRowsRaw.map((r) => r.length));
        const colPct = Math.floor(100 / Math.max(colCount, 1));
        const sigTable = isSignatureTable(tableRowsRaw);

        const rows = tableRowsRaw.map((cells, rIdx) => {
          const isHeader = rIdx === 0 && !sigTable;
          const padded = [...cells];
          while (padded.length < colCount) padded.push('');

          return new TableRow({
            children: padded.map(
              (cellText) =>
                new TableCell({
                  width: { size: colPct, type: WidthType.PERCENTAGE },
                  borders: sigTable ? NO_BORDER : THIN_BORDER,
                  shading: isHeader
                    ? { type: ShadingType.CLEAR, color: 'auto', fill: 'E8EEF2' }
                    : undefined,
                  margins: { top: 80, bottom: 80, left: 110, right: 110 },
                  children: [
                    new Paragraph({
                      alignment: sigTable || isHeader ? AlignmentType.CENTER : AlignmentType.LEFT,
                      spacing: { after: sigTable && rIdx === tableRowsRaw.length - 1 ? 800 : 40 },
                      children: parseInlineRuns(
                        cellText,
                        sigTable ? 24 : 24,
                        isHeader || (sigTable && rIdx === 0)
                      ),
                    }),
                  ],
                })
            ),
          });
        });

        children.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: sigTable
              ? { ...NO_BORDER, insideHorizontal: NO_BORDER.top, insideVertical: NO_BORDER.top }
              : { ...THIN_BORDER, insideHorizontal: THIN_BORDER.top, insideVertical: THIN_BORDER.top },
            rows,
          })
        );
        children.push(new Paragraph({ spacing: { after: 100 }, text: '' }));
      }
      continue;
    }

    // Quốc hiệu / Tiêu ngữ căn giữa chuẩn
    const plainUpper = trimmed.replace(/\*/g, '').trim().toUpperCase();
    if (plainUpper === 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM') {
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 40 },
          children: [new TextRun({ text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, font: FONT, size: 24 })],
        })
      );
      i++;
      continue;
    }
    if (plainUpper.includes('ĐỘC LẬP - TỰ DO - HẠNH PHÚC') || plainUpper.includes('ĐỘC LẬP – TỰ DO – HẠNH PHÚC')) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 40 },
          children: [new TextRun({ text: 'Độc lập - Tự do - Hạnh phúc', bold: true, font: FONT, size: 26 })],
        })
      );
      i++;
      continue;
    }

    // Tiêu đề Markdown (# / ## / ###)
    const headingMatch = trimmed.match(/^(#{1,3})\s+(.*)$/);
    if (headingMatch) {
      const level = headingMatch[1].length;
      const content = headingMatch[2].replace(/^\*\*|\*\*$/g, '').trim();
      children.push(
        new Paragraph({
          alignment: level === 1 ? AlignmentType.CENTER : AlignmentType.LEFT,
          spacing: { before: level === 1 ? 180 : 120, after: level === 1 ? 140 : 80 },
          children: [
            new TextRun({
              text: content,
              bold: true,
              font: FONT,
              size: level === 1 ? 28 : 26,
            }),
          ],
        })
      );
      i++;
      continue;
    }

    // Gạch đầu dòng (- / *)
    const bulletMatch = trimmed.match(/^[-•*]\s+(.*)$/);
    if (bulletMatch) {
      children.push(
        new Paragraph({
          alignment: AlignmentType.BOTH,
          indent: { left: 420, hanging: 220 },
          spacing: { after: 70, line: 276 },
          children: [new TextRun({ text: '-  ', font: FONT, size: 26 }), ...parseInlineRuns(bulletMatch[1], 26)],
        })
      );
      i++;
      continue;
    }

    // Đoạn văn thường
    children.push(
      new Paragraph({
        alignment: AlignmentType.BOTH,
        spacing: { after: 80, line: 276 },
        children: parseInlineRuns(trimmed, 26),
      })
    );
    i++;
  }

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            // Lề chuẩn Nghị định 30/2020/NĐ-CP: Trên/Dưới 20mm, Trái 30mm, Phải 15mm
            margin: { top: 1134, bottom: 1134, left: 1701, right: 850 },
          },
        },
        children,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${filenameBase}.docx`;
  a.click();
  URL.revokeObjectURL(url);
}
