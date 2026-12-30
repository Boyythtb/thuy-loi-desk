import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import { jsPDF } from 'jspdf';
import { Document as DocxDocument, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import type { AiSettings } from '../types/app';
import { askAiWithFallback } from './aiClient';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;

export type TargetLanguage = 'en' | 'vi' | 'zh' | 'ja' | 'ko' | 'fr' | 'de';
export type TranslateMode = 'replace' | 'bilingual';

export const TARGET_LANGUAGES: { code: TargetLanguage; label: string; englishName: string }[] = [
  { code: 'en', label: 'Tiếng Anh (English)', englishName: 'English' },
  { code: 'vi', label: 'Tiếng Việt', englishName: 'Vietnamese' },
  { code: 'zh', label: 'Tiếng Trung (Giản thể)', englishName: 'Simplified Chinese' },
  { code: 'ja', label: 'Tiếng Nhật (日本語)', englishName: 'Japanese' },
  { code: 'ko', label: 'Tiếng Hàn (한국어)', englishName: 'Korean' },
  { code: 'fr', label: 'Tiếng Pháp (Français)', englishName: 'French' },
  { code: 'de', label: 'Tiếng Đức (Deutsch)', englishName: 'German' },
];

export interface TranslateProgress {
  stage: string;
  percent: number;
  provider?: string;
}

export interface TranslatePair {
  original: string;
  translated: string;
}

export interface TranslateFileResult {
  blob: Blob;
  outputName: string;
  altDocxBlob?: Blob;
  altDocxName?: string;
  totalSegments: number;
  provider: string;
  previewPairs: TranslatePair[];
}

function shouldSkipText(text: string): boolean {
  const t = text.trim();
  if (!t) return true;
  // Bỏ qua chuỗi chỉ gồm số, ngày tháng, dấu câu hoặc ký hiệu
  if (/^[\d\s.,:/\\\-+%()[\]{}*#@$€£¥₫_=|<>~`"'!?]+$/.test(t)) return true;
  return false;
}

function stripJsonFence(raw: string): string {
  const trimmed = raw.trim();
  const fenced = trimmed.match(/```(?:json)?\s*([\s\S]*?)```/i);
  return (fenced ? fenced[1] : trimmed).trim();
}

async function translateBatchWithAi(
  texts: string[],
  targetLang: TargetLanguage,
  aiSettings: AiSettings,
  glossaryHint: string
): Promise<{ translations: string[]; provider: string }> {
  const langInfo = TARGET_LANGUAGES.find((l) => l.code === targetLang) || TARGET_LANGUAGES[0];
  const prompt = [
    `Translate the following JSON array of ${texts.length} text segments into ${langInfo.englishName}.`,
    'Rules:',
    `- Return ONLY a valid JSON array of strings with the EXACT SAME length (${texts.length}) and order.`,
    '- Preserve numbers, units (m, m3, mm, kg, km, %, VND...), codes, symbols, and proper formatting.',
    '- Do NOT add explanations, comments, or extra items.',
    glossaryHint.trim() ? `- Domain/terminology note: ${glossaryHint.trim()}` : '',
    '',
    'Input JSON array:',
    JSON.stringify(texts),
  ]
    .filter(Boolean)
    .join('\n');

  const res = await askAiWithFallback(
    aiSettings,
    [
      {
        id: 'tr_req',
        role: 'user',
        content: prompt,
        timestamp: '',
      },
    ],
    'auto'
  );

  const cleaned = stripJsonFence(res.text);
  const start = cleaned.indexOf('[');
  const end = cleaned.lastIndexOf(']');
  if (start === -1 || end === -1 || end <= start) {
    throw new Error('AI không trả về đúng mảng JSON.');
  }
  const parsed = JSON.parse(cleaned.slice(start, end + 1));
  if (!Array.isArray(parsed) || parsed.length !== texts.length) {
    throw new Error(`Số đoạn trả về không khớp (${Array.isArray(parsed) ? parsed.length : 0}/${texts.length}).`);
  }
  return {
    translations: parsed.map((item, idx) => (typeof item === 'string' && item.trim() ? item : texts[idx])),
    provider: res.provider,
  };
}

async function translateUniqueTexts(
  uniqueTexts: string[],
  targetLang: TargetLanguage,
  aiSettings: AiSettings,
  glossaryHint: string,
  onProgress: (p: TranslateProgress) => void
): Promise<{ map: Map<string, string>; provider: string }> {
  const result = new Map<string, string>();
  if (uniqueTexts.length === 0) return { map: result, provider: 'Không có nội dung cần dịch' };

  const BATCH_SIZE = 16;
  let lastProvider = '';
  let doneCount = 0;

  for (let i = 0; i < uniqueTexts.length; i += BATCH_SIZE) {
    const batch = uniqueTexts.slice(i, i + BATCH_SIZE);
    const batchNum = Math.floor(i / BATCH_SIZE) + 1;
    const totalBatches = Math.ceil(uniqueTexts.length / BATCH_SIZE);

    onProgress({
      stage: `Đang dịch nhóm ${batchNum}/${totalBatches} (${doneCount}/${uniqueTexts.length} đoạn)...`,
      percent: Math.min(90, 10 + Math.round((doneCount / uniqueTexts.length) * 80)),
      provider: lastProvider || undefined,
    });

    try {
      const res = await translateBatchWithAi(batch, targetLang, aiSettings, glossaryHint);
      lastProvider = res.provider;
      batch.forEach((src, idx) => result.set(src, res.translations[idx]));
    } catch {
      // Fallback chia nhỏ từng đoạn lẻ nếu batch lỗi JSON
      for (const item of batch) {
        try {
          const single = await translateBatchWithAi([item], targetLang, aiSettings, glossaryHint);
          lastProvider = single.provider;
          result.set(item, single.translations[0]);
        } catch {
          result.set(item, item);
        }
      }
    }
    doneCount += batch.length;
  }

  return { map: result, provider: lastProvider || 'AI' };
}

function buildOutputFilename(originalName: string, targetLang: TargetLanguage, forceExt?: string): string {
  const dot = originalName.lastIndexOf('.');
  const base = dot > 0 ? originalName.slice(0, dot) : originalName;
  const ext = forceExt || (dot > 0 ? originalName.slice(dot) : '.txt');
  return `${base}_${targetLang}${ext}`;
}

function applyMode(original: string, translated: string, mode: TranslateMode): string {
  if (mode === 'bilingual' && translated.trim() !== original.trim()) {
    return `${original}\n(${translated})`;
  }
  return translated;
}

/** Dịch file Word (.docx) ở cấp XML: bắt mọi đoạn văn, bảng biểu, header, footer, textbox */
async function translateDocx(
  file: File,
  targetLang: TargetLanguage,
  mode: TranslateMode,
  aiSettings: AiSettings,
  glossaryHint: string,
  onProgress: (p: TranslateProgress) => void
): Promise<TranslateFileResult> {
  onProgress({ stage: 'Đang giải nén cấu trúc Word (.docx)...', percent: 5 });
  const buf = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(buf);

  const xmlPaths = Object.keys(zip.files).filter((p) =>
    /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(p)
  );

  interface DocParagraphSlot {
    tNodes: Element[];
    originalText: string;
  }
  interface ParsedXmlFile {
    path: string;
    doc: Document;
    slots: DocParagraphSlot[];
  }

  const parser = new DOMParser();
  const parsedFiles: ParsedXmlFile[] = [];
  const uniqueSet = new Set<string>();

  for (const path of xmlPaths) {
    const xmlStr = await zip.file(path)!.async('string');
    const doc = parser.parseFromString(xmlStr, 'application/xml');
    const allT = Array.from(doc.getElementsByTagName('w:t'));

    // Gom các <w:t> theo phần tử <w:p> gần nhất để không trùng lặp textbox lồng nhau
    const pMap = new Map<Element, Element[]>();
    for (const tNode of allT) {
      let cur: Element | null = tNode.parentElement;
      while (cur && cur.tagName !== 'w:p') {
        cur = cur.parentElement;
      }
      if (!cur) continue;
      if (!pMap.has(cur)) pMap.set(cur, []);
      pMap.get(cur)!.push(tNode);
    }

    const slots: DocParagraphSlot[] = [];
    for (const tNodes of pMap.values()) {
      const fullText = tNodes.map((n) => n.textContent || '').join('');
      if (shouldSkipText(fullText)) continue;
      slots.push({ tNodes, originalText: fullText });
      uniqueSet.add(fullText);
    }
    parsedFiles.push({ path, doc, slots });
  }

  const uniqueTexts = Array.from(uniqueSet);
  const { map, provider } = await translateUniqueTexts(
    uniqueTexts,
    targetLang,
    aiSettings,
    glossaryHint,
    onProgress
  );

  onProgress({ stage: 'Đang ghép bản dịch vào lại file Word giữ nguyên định dạng...', percent: 94, provider });
  const serializer = new XMLSerializer();
  for (const pf of parsedFiles) {
    for (const slot of pf.slots) {
      const translated = map.get(slot.originalText) ?? slot.originalText;
      const finalText = applyMode(slot.originalText, translated, mode);
      slot.tNodes[0].setAttribute('xml:space', 'preserve');
      slot.tNodes[0].textContent = finalText;
      for (let k = 1; k < slot.tNodes.length; k++) {
        slot.tNodes[k].textContent = '';
      }
    }
    zip.file(pf.path, serializer.serializeToString(pf.doc));
  }

  const blob = await zip.generateAsync({ type: 'blob' });
  const previewPairs = uniqueTexts.slice(0, 12).map((orig) => ({
    original: orig,
    translated: map.get(orig) ?? orig,
  }));

  onProgress({ stage: 'Hoàn tất!', percent: 100, provider });
  return {
    blob,
    outputName: buildOutputFilename(file.name, targetLang),
    totalSegments: uniqueTexts.length,
    provider,
    previewPairs,
  };
}

/** Dịch file Excel (.xlsx / .xls): giữ nguyên công thức, ô số và cấu trúc sheet */
async function translateExcel(
  file: File,
  targetLang: TargetLanguage,
  mode: TranslateMode,
  aiSettings: AiSettings,
  glossaryHint: string,
  onProgress: (p: TranslateProgress) => void
): Promise<TranslateFileResult> {
  onProgress({ stage: 'Đang đọc bảng tính Excel...', percent: 5 });
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array', cellStyles: true });

  const uniqueSet = new Set<string>();
  const cellRefs: { sheet: XLSX.WorkSheet; addr: string; orig: string }[] = [];

  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    for (const addr of Object.keys(ws)) {
      if (addr.startsWith('!')) continue;
      const cell = ws[addr] as XLSX.CellObject | undefined;
      if (!cell || cell.f || cell.t !== 's') continue;
      const val = String(cell.v ?? '');
      if (shouldSkipText(val)) continue;
      cellRefs.push({ sheet: ws, addr, orig: val });
      uniqueSet.add(val);
    }
  }

  const uniqueTexts = Array.from(uniqueSet);
  const { map, provider } = await translateUniqueTexts(
    uniqueTexts,
    targetLang,
    aiSettings,
    glossaryHint,
    onProgress
  );

  onProgress({ stage: 'Đang xuất file Excel đã dịch...', percent: 95, provider });
  for (const ref of cellRefs) {
    const translated = map.get(ref.orig) ?? ref.orig;
    const finalText = applyMode(ref.orig, translated, mode);
    const cell = ref.sheet[ref.addr] as XLSX.CellObject;
    cell.v = finalText;
    delete cell.w;
  }

  const outArr = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  const blob = new Blob([outArr], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const previewPairs = uniqueTexts.slice(0, 12).map((orig) => ({
    original: orig,
    translated: map.get(orig) ?? orig,
  }));

  onProgress({ stage: 'Hoàn tất!', percent: 100, provider });
  return {
    blob,
    outputName: buildOutputFilename(file.name, targetLang, '.xlsx'),
    totalSegments: uniqueTexts.length,
    provider,
    previewPairs,
  };
}

/** Vẽ danh sách đoạn văn bản lên các trang Canvas A4 sắc nét rồi xuất PDF (không bao giờ lỗi font Unicode) */
function renderParagraphsToUnicodePdf(paragraphs: string[]): Blob {
  const PAGE_W = 1240; // A4 @ 150 DPI
  const PAGE_H = 1754;
  const MARGIN_X = 96;
  const MARGIN_Y = 96;
  const MAX_W = PAGE_W - MARGIN_X * 2;
  const LINE_H = 34;

  const pdf = new jsPDF({ orientation: 'portrait', unit: 'px', format: [PAGE_W, PAGE_H], hotfixes: ['px_scaling'] });
  const canvas = document.createElement('canvas');
  canvas.width = PAGE_W;
  canvas.height = PAGE_H;
  const ctx = canvas.getContext('2d')!;

  const resetPage = () => {
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, PAGE_W, PAGE_H);
    ctx.fillStyle = '#181818';
    ctx.font = '23px "Segoe UI", Tahoma, Arial, sans-serif';
  };

  resetPage();
  let y = MARGIN_Y + 24;
  let pageCount = 0;

  const flushPage = () => {
    if (pageCount > 0) pdf.addPage([PAGE_W, PAGE_H], 'portrait');
    pdf.addImage(canvas.toDataURL('image/jpeg', 0.92), 'JPEG', 0, 0, PAGE_W, PAGE_H);
    pageCount++;
    resetPage();
    y = MARGIN_Y + 24;
  };

  for (const para of paragraphs) {
    const subLines = para.split(/\r?\n/);
    for (const sub of subLines) {
      const words = sub.split(/\s+/);
      let line = '';
      for (const word of words) {
        const test = line ? `${line} ${word}` : word;
        if (ctx.measureText(test).width > MAX_W && line) {
          if (y > PAGE_H - MARGIN_Y) flushPage();
          ctx.fillText(line, MARGIN_X, y);
          y += LINE_H;
          line = word;
        } else {
          line = test;
        }
      }
      if (line) {
        if (y > PAGE_H - MARGIN_Y) flushPage();
        ctx.fillText(line, MARGIN_X, y);
        y += LINE_H;
      }
    }
    y += 14;
  }

  flushPage();
  return pdf.output('blob');
}

async function paragraphsToDocxBlob(paragraphs: string[]): Promise<Blob> {
  const doc = new DocxDocument({
    sections: [
      {
        children: paragraphs.map((p) => {
          const isPageTitle = /^--- Trang \d+ ---$/.test(p.trim());
          return new Paragraph({
            heading: isPageTitle ? HeadingLevel.HEADING_3 : undefined,
            spacing: { after: 140 },
            children: [
              new TextRun({
                text: p,
                font: 'Times New Roman',
                size: isPageTitle ? 26 : 24,
                bold: isPageTitle,
              }),
            ],
          });
        }),
      },
    ],
  });
  return Packer.toBlob(doc);
}

/** Dịch file PDF: trích từng trang, dịch theo ngữ cảnh, xuất PDF Unicode + kèm bản Word (.docx) */
async function translatePdf(
  file: File,
  targetLang: TargetLanguage,
  mode: TranslateMode,
  aiSettings: AiSettings,
  glossaryHint: string,
  onProgress: (p: TranslateProgress) => void
): Promise<TranslateFileResult> {
  onProgress({ stage: 'Đang đọc nội dung PDF...', percent: 5 });
  const buf = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
  const totalPages = Math.min(pdf.numPages, 40);

  const pageLines: { page: number; lines: string[] }[] = [];
  const uniqueSet = new Set<string>();

  for (let p = 1; p <= totalPages; p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    // Gom text theo dòng dựa vào tọa độ Y
    const yBuckets = new Map<number, string[]>();
    for (const item of tc.items) {
      if (!('str' in item) || !item.str.trim()) continue;
      const y = Math.round((item.transform?.[5] ?? 0) / 4) * 4;
      if (!yBuckets.has(y)) yBuckets.set(y, []);
      yBuckets.get(y)!.push(item.str);
    }
    const sortedYs = Array.from(yBuckets.keys()).sort((a, b) => b - a);
    const lines: string[] = [];
    for (const y of sortedYs) {
      const line = yBuckets.get(y)!.join(' ').replace(/\s+/g, ' ').trim();
      if (line) {
        lines.push(line);
        if (!shouldSkipText(line)) uniqueSet.add(line);
      }
    }
    pageLines.push({ page: p, lines });
  }

  const uniqueTexts = Array.from(uniqueSet);
  if (uniqueTexts.length === 0) {
    throw new Error('PDF này là file ảnh scan (chưa có lớp chữ). Hãy dùng mục "Đổi file -> OCR sang Word" trước rồi dịch file Word đó nhé!');
  }

  const { map, provider } = await translateUniqueTexts(
    uniqueTexts,
    targetLang,
    aiSettings,
    glossaryHint,
    onProgress
  );

  onProgress({ stage: 'Đang tạo file PDF & Word đã dịch...', percent: 94, provider });
  const outParagraphs: string[] = [];
  for (const pl of pageLines) {
    outParagraphs.push(`--- Trang ${pl.page} ---`);
    for (const l of pl.lines) {
      const translated = map.get(l) ?? l;
      outParagraphs.push(applyMode(l, translated, mode));
    }
  }

  const blob = renderParagraphsToUnicodePdf(outParagraphs);
  const altDocxBlob = await paragraphsToDocxBlob(outParagraphs);
  const previewPairs = uniqueTexts.slice(0, 12).map((orig) => ({
    original: orig,
    translated: map.get(orig) ?? orig,
  }));

  onProgress({ stage: 'Hoàn tất!', percent: 100, provider });
  return {
    blob,
    outputName: buildOutputFilename(file.name, targetLang, '.pdf'),
    altDocxBlob,
    altDocxName: buildOutputFilename(file.name, targetLang, '.docx'),
    totalSegments: uniqueTexts.length,
    provider,
    previewPairs,
  };
}

/** Dịch file TXT / Markdown */
async function translatePlainText(
  file: File,
  targetLang: TargetLanguage,
  mode: TranslateMode,
  aiSettings: AiSettings,
  glossaryHint: string,
  onProgress: (p: TranslateProgress) => void
): Promise<TranslateFileResult> {
  onProgress({ stage: 'Đang đọc tệp văn bản...', percent: 5 });
  const raw = await file.text();
  const lines = raw.split(/\r?\n/);
  const uniqueTexts = Array.from(new Set(lines.filter((l) => !shouldSkipText(l))));

  const { map, provider } = await translateUniqueTexts(
    uniqueTexts,
    targetLang,
    aiSettings,
    glossaryHint,
    onProgress
  );

  const outLines = lines.map((l) => {
    if (shouldSkipText(l)) return l;
    const tr = map.get(l) ?? l;
    return applyMode(l, tr, mode);
  });

  const blob = new Blob([outLines.join('\n')], { type: 'text/plain;charset=utf-8' });
  const previewPairs = uniqueTexts.slice(0, 12).map((orig) => ({
    original: orig,
    translated: map.get(orig) ?? orig,
  }));

  onProgress({ stage: 'Hoàn tất!', percent: 100, provider });
  return {
    blob,
    outputName: buildOutputFilename(file.name, targetLang),
    totalSegments: uniqueTexts.length,
    provider,
    previewPairs,
  };
}

export async function translateDocumentFile(
  file: File,
  targetLang: TargetLanguage,
  mode: TranslateMode,
  aiSettings: AiSettings,
  glossaryHint: string,
  onProgress: (p: TranslateProgress) => void
): Promise<TranslateFileResult> {
  const name = file.name.toLowerCase();
  if (name.endsWith('.docx')) {
    return translateDocx(file, targetLang, mode, aiSettings, glossaryHint, onProgress);
  }
  if (/\.(xlsx|xls)$/.test(name)) {
    return translateExcel(file, targetLang, mode, aiSettings, glossaryHint, onProgress);
  }
  if (name.endsWith('.pdf')) {
    return translatePdf(file, targetLang, mode, aiSettings, glossaryHint, onProgress);
  }
  if (/\.(txt|md|csv)$/.test(name)) {
    return translatePlainText(file, targetLang, mode, aiSettings, glossaryHint, onProgress);
  }
  throw new Error('Chỉ hỗ trợ dịch file .docx, .xlsx, .xls, .pdf, .txt, .md, .csv.');
}
