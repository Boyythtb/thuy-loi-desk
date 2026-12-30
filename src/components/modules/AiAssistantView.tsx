import { useEffect, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorker;
import {
  Bot,
  Copy,
  Download,
  FileSpreadsheet,
  FileText,
  Loader2,
  Paperclip,
  Send,
  Sparkles,
  Trash2,
  User,
  Wand2,
  X,
} from 'lucide-react';
import type { AiSettings } from '../../types/app';
import {
  askAiWithFallback,
  extractMarkdownTables,
  type AiChatMode,
  type ChatMessage,
} from '../../lib/aiClient';
import { exportMarkdownToDocx } from '../../lib/markdownToDocx';
import { createId } from '../../lib/utils';

const CHAT_STORAGE_KEY = 'thuyloi_desk_ai_chat_v1';

interface AiAssistantViewProps {
  aiSettings: AiSettings;
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}

const WELCOME_MSG: ChatMessage = {
  id: 'welcome_ai',
  role: 'assistant',
  content:
    'Chào bạn! Tôi là Trợ lý AI của ThủyLợi Desk.\n\n• Hỏi bất kỳ việc gì về công việc, xây dựng, thủy lợi, Excel, Word, PDF.\n• Bấm nút kẹp giấy để đính kèm file (.docx, .pdf, .xlsx, .csv, .txt) nhờ tôi tóm tắt, sửa nội dung, trích số liệu hoặc viết lại theo đúng ý bạn.\n• Bấm "Xem & Xuất Word" hoặc "Xem & Xuất Excel" ngay dưới câu trả lời để xem trước trang A4 / bảng tính thật rồi mới tải về!',
  provider: 'Hệ thống',
  timestamp: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }),
};

const QUICK_PROMPTS = [
  'Soạn giúp tôi Biên bản bàn giao mặt bằng thi công kênh mương để xuất Word.',
  'Lập bảng theo dõi vật tư (xi măng, cát, đá, thép) gồm STT, Tên vật tư, ĐVT, Số lượng, Đơn giá, Thành tiền.',
  'Hướng dẫn công thức Excel tính tổng có điều kiện (SUMIFS) và lọc trùng dữ liệu thật dễ hiểu.',
  'Giải thích công thức Manning tính lưu lượng kênh hình thang kèm ví dụ số liệu cụ thể.',
];

function loadSavedChat(): ChatMessage[] {
  try {
    const raw = window.localStorage.getItem(CHAT_STORAGE_KEY);
    if (!raw) return [WELCOME_MSG];
    const parsed = JSON.parse(raw) as ChatMessage[];
    return Array.isArray(parsed) && parsed.length > 0 ? parsed : [WELCOME_MSG];
  } catch {
    return [WELCOME_MSG];
  }
}

function docxHtmlToStructuredText(html: string): string {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const lines: string[] = [];

  const walk = (node: Element) => {
    const tag = node.tagName.toLowerCase();
    if (tag === 'table') {
      const trs = Array.from(node.querySelectorAll('tr'));
      trs.forEach((tr, ri) => {
        const cells = Array.from(tr.querySelectorAll('th, td')).map((c) =>
          (c.textContent || '').replace(/\s+/g, ' ').trim()
        );
        if (cells.length === 0) return;
        lines.push(`| ${cells.join(' | ')} |`);
        if (ri === 0) {
          lines.push(`| ${cells.map(() => '---').join(' | ')} |`);
        }
      });
      lines.push('');
      return;
    }
    if (/^h[1-6]$/.test(tag)) {
      const txt = (node.textContent || '').replace(/\s+/g, ' ').trim();
      if (txt) lines.push(`${'#'.repeat(Math.min(Number(tag[1]), 3))} ${txt}`);
      return;
    }
    if (tag === 'p' || tag === 'li') {
      const txt = (node.textContent || '').replace(/\s+/g, ' ').trim();
      if (txt) lines.push(tag === 'li' ? `- ${txt}` : txt);
      return;
    }
    Array.from(node.children).forEach(walk);
  };

  Array.from(doc.body.children).forEach(walk);
  return lines.join('\n').trim();
}

async function readAttachmentText(file: File): Promise<string> {
  const name = file.name.toLowerCase();
  if (name.endsWith('.docx')) {
    const buf = await file.arrayBuffer();
    const htmlRes = await mammoth.convertToHtml({ arrayBuffer: buf });
    const structured = docxHtmlToStructuredText(htmlRes.value);
    if (structured) return structured.slice(0, 16000);
    const raw = await mammoth.extractRawText({ arrayBuffer: buf });
    return raw.value.slice(0, 16000);
  }
  if (name.endsWith('.pdf')) {
    const buf = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
    const total = Math.min(pdf.numPages, 25);
    const pages: string[] = [];
    for (let p = 1; p <= total; p++) {
      const page = await pdf.getPage(p);
      const tc = await page.getTextContent();
      const txt = tc.items
        .map((item) => ('str' in item ? item.str : ''))
        .join(' ')
        .replace(/\s+/g, ' ')
        .trim();
      if (txt) pages.push(`[Trang ${p}]\n${txt}`);
    }
    return pages.join('\n\n').slice(0, 16000);
  }
  if (/\.(xlsx|xls|csv)$/.test(name)) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const parts = wb.SheetNames.slice(0, 3).map((sheetName) => {
      const csv = XLSX.utils.sheet_to_csv(wb.Sheets[sheetName]);
      return wb.SheetNames.length > 1 ? `[Sheet: ${sheetName}]\n${csv}` : csv;
    });
    return parts.join('\n\n').slice(0, 16000);
  }
  const text = await file.text();
  return text.slice(0, 16000);
}

/** Tách phần ruột văn bản nằm giữa 2 dòng --- (nếu có) */
function extractPreviewBody(md: string): string {
  const parts = md.split(/^\s*---+\s*$/m);
  if (parts.length >= 3) {
    const mid = parts.slice(1, -1).join('\n\n').trim();
    if (mid.length > 80) return mid;
  }
  return md.trim();
}

/** Render inline **bold**, *italic* và `code` */
function renderInlineJsx(text: string) {
  const segments = text.split(/(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)/g);
  return segments.map((seg, i) => {
    if (seg.startsWith('**') && seg.endsWith('**')) {
      return <strong key={i} className="font-bold">{seg.slice(2, -2)}</strong>;
    }
    if (seg.startsWith('*') && seg.endsWith('*')) {
      return <em key={i}>{seg.slice(1, -1)}</em>;
    }
    if (seg.startsWith('`') && seg.endsWith('`')) {
      return (
        <code
          key={i}
          className="rounded bg-black/8 px-1.5 py-0.5 font-mono text-[12px] text-hydro"
        >
          {seg.slice(1, -1)}
        </code>
      );
    }
    return <span key={i}>{seg}</span>;
  });
}

/** Render Markdown đẹp gọn ngay trong khung chat (bảng kẻ ô, tiêu đề, danh sách, code) */
function ChatMarkdownBody({ content }: { content: string }) {
  const lines = content.split(/\r?\n/);
  const nodes: React.ReactNode[] = [];
  let i = 0;

  while (i < lines.length) {
    const raw = lines[i];
    const trimmed = raw.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // Code block ```
    if (trimmed.startsWith('```')) {
      const codeLines: string[] = [];
      i++;
      while (i < lines.length && !lines[i].trim().startsWith('```')) {
        codeLines.push(lines[i]);
        i++;
      }
      i++;
      nodes.push(
        <pre
          key={`code-${i}`}
          className="my-2 overflow-x-auto rounded-xl border border-border-line bg-[#EFECE3] p-3 font-mono text-xs text-ink leading-relaxed"
        >
          <code>{codeLines.join('\n')}</code>
        </pre>
      );
      continue;
    }

    // Đường kẻ ---
    if (/^---+$/.test(trimmed)) {
      nodes.push(<hr key={`hr-${i}`} className="my-2 border-border-line/70" />);
      i++;
      continue;
    }

    // Bảng Markdown | ... |
    if (trimmed.startsWith('|') && trimmed.endsWith('|')) {
      const tableRows: string[][] = [];
      while (
        i < lines.length &&
        lines[i].trim().startsWith('|') &&
        lines[i].trim().endsWith('|')
      ) {
        const cells = lines[i]
          .trim()
          .slice(1, -1)
          .split('|')
          .map((c) => c.trim());
        if (!cells.every((c) => /^[-:\s]+$/.test(c))) {
          tableRows.push(cells);
        }
        i++;
      }
      if (tableRows.length > 0) {
        nodes.push(
          <div key={`tbl-${i}`} className="my-2 overflow-x-auto rounded-xl border border-border-line bg-white">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-hydro-light/70 text-hydro">
                  {tableRows[0].map((cell, ci) => (
                    <th key={ci} className="border-b border-r last:border-r-0 border-border-line px-2.5 py-1.5 text-left font-bold">
                      {renderInlineJsx(cell)}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {tableRows.slice(1).map((r, ri) => (
                  <tr key={ri} className="odd:bg-white even:bg-surface-soft/50 border-t border-border-line/70">
                    {r.map((cell, ci) => (
                      <td key={ci} className="border-r last:border-r-0 border-border-line/70 px-2.5 py-1.5 align-top">
                        {renderInlineJsx(cell)}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        );
      }
      continue;
    }

    // Tiêu đề # / ## / ###
    const hMatch = trimmed.match(/^(#{1,3})\s+(.+)$/);
    if (hMatch) {
      const lvl = hMatch[1].length;
      nodes.push(
        <div
          key={`h-${i}`}
          className={`font-extrabold text-ink ${
            lvl === 1 ? 'text-base mt-2' : lvl === 2 ? 'text-[14px] mt-1.5 text-hydro' : 'text-[13px] mt-1'
          }`}
        >
          {renderInlineJsx(hMatch[2])}
        </div>
      );
      i++;
      continue;
    }

    // Danh sách bullet / số
    if (/^[-*•]\s+/.test(trimmed) || /^\d+\.\s+/.test(trimmed)) {
      const items: string[] = [];
      const ordered = /^\d+\.\s+/.test(trimmed);
      while (
        i < lines.length &&
        (ordered ? /^\d+\.\s+/.test(lines[i].trim()) : /^[-*•]\s+/.test(lines[i].trim()))
      ) {
        items.push(lines[i].trim().replace(/^([-*•]|\d+\.)\s+/, ''));
        i++;
      }
      const ListTag = ordered ? 'ol' : 'ul';
      nodes.push(
        <ListTag
          key={`list-${i}`}
          className={`my-1 space-y-1 pl-5 ${ordered ? 'list-decimal' : 'list-disc'}`}
        >
          {items.map((item, idx) => (
            <li key={idx} className="leading-relaxed">
              {renderInlineJsx(item)}
            </li>
          ))}
        </ListTag>
      );
      continue;
    }

    // Đoạn văn thường
    nodes.push(
      <p key={`p-${i}`} className="leading-relaxed">
        {renderInlineJsx(trimmed)}
      </p>
    );
    i++;
  }

  return <div className="space-y-1.5">{nodes}</div>;
}

/** Render Markdown thành giao diện tờ A4 thật chuẩn Nghị định 30 */
function WordA4Preview({ markdown }: { markdown: string }) {
  const lines = extractPreviewBody(markdown).split(/\r?\n/);
  const blocks: React.ReactNode[] = [];
  let i = 0;

  while (i < lines.length) {
    const trimmed = lines[i].trim();
    if (!trimmed) {
      i++;
      continue;
    }
    if (/^\*?-{3,}\*?$/.test(trimmed)) {
      if (blocks.length > 0 && blocks.length <= 3) {
        blocks.push(<div key={i} className="mx-auto my-1 h-[1px] w-40 bg-black" />);
      }
      i++;
      continue;
    }

    // Bảng Markdown
    if (trimmed.startsWith('|') && trimmed.endsWith('|')) {
      const rawRows: string[][] = [];
      while (i < lines.length) {
        const tl = lines[i].trim();
        if (!tl.startsWith('|') || !tl.endsWith('|')) break;
        const cells = tl
          .slice(1, -1)
          .split('|')
          .map((c) => c.trim());
        if (!cells.every((c) => /^[-:\s]+$/.test(c))) {
          rawRows.push(cells);
        }
        i++;
      }
      if (rawRows.length > 0) {
        const flat = rawRows.flat().join(' ').toLowerCase();
        const isSig =
          rawRows.length <= 3 &&
          (flat.includes('ký, ghi rõ họ tên') ||
            flat.includes('bên giao') ||
            flat.includes('bên nhận') ||
            flat.includes('giám sát') ||
            flat.includes('người lập'));
        blocks.push(
          <table
            key={`tbl_${i}`}
            className={`w-full my-3 border-collapse ${isSig ? 'text-center mt-8' : 'border border-black/80 text-[11.5pt]'}`}
          >
            <tbody>
              {rawRows.map((row, ri) => (
                <tr key={ri} className={!isSig && ri === 0 ? 'bg-[#e8eef2] font-bold' : ''}>
                  {row.map((cell, ci) => (
                    <td
                      key={ci}
                      className={
                        isSig
                          ? `px-2 ${ri === rawRows.length - 1 ? 'pb-14 pt-1 italic' : 'font-bold pt-2'}`
                          : `border border-black/60 px-2.5 py-1.5 ${ri === 0 ? 'text-center' : 'text-left'}`
                      }
                    >
                      {renderInlineJsx(cell)}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        );
      }
      continue;
    }

    const plainUpper = trimmed.replace(/\*/g, '').trim().toUpperCase();
    if (plainUpper === 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM') {
      blocks.push(
        <div key={i} className="text-center font-bold uppercase text-[12pt]">
          CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
        </div>
      );
      i++;
      continue;
    }
    if (plainUpper.includes('ĐỘC LẬP - TỰ DO - HẠNH PHÚC') || plainUpper.includes('ĐỘC LẬP – TỰ DO – HẠNH PHÚC')) {
      blocks.push(
        <div key={i} className="text-center font-bold text-[12.5pt]">
          Độc lập - Tự do - Hạnh phúc
        </div>
      );
      i++;
      continue;
    }

    const h = trimmed.match(/^(#{1,3})\s+(.*)$/);
    if (h) {
      const level = h[1].length;
      const content = h[2].replace(/^\*\*|\*\*$/g, '').trim();
      blocks.push(
        <div
          key={i}
          className={`font-bold ${level === 1 ? 'text-center text-[14pt] mt-4 mb-3 uppercase' : 'text-[12.5pt] mt-3 mb-1'}`}
        >
          {content}
        </div>
      );
      i++;
      continue;
    }

    const bullet = trimmed.match(/^[-•*]\s+(.*)$/);
    if (bullet) {
      blocks.push(
        <div key={i} className="pl-5 -indent-3 my-0.5 text-justify">
          - {renderInlineJsx(bullet[1])}
        </div>
      );
      i++;
      continue;
    }

    blocks.push(
      <p key={i} className="my-1.5 text-justify">
        {renderInlineJsx(trimmed)}
      </p>
    );
    i++;
  }

  return (
    <div
      className="bg-white text-black border border-border-line shadow-md rounded-sm mx-auto w-full max-w-[760px] px-8 sm:px-12 py-10"
      style={{ fontFamily: '"Times New Roman", Times, serif', fontSize: '12.5pt', lineHeight: 1.45 }}
    >
      {blocks}
    </div>
  );
}

/** Xuất Excel (.xlsx) có auto-width cột và chuyển ô số thuần sang kiểu Number */
function exportStyledExcel(rows: string[][], filename: string) {
  const typedRows = rows.map((row, ri) =>
    row.map((cell) => {
      if (ri === 0) return cell;
      const cleaned = cell.replace(/\s+/g, '').replace(/\./g, '').replace(/,/g, '.');
      if (cleaned && /^-?\d+(\.\d+)?$/.test(cleaned)) {
        const n = Number(cleaned);
        if (Number.isFinite(n)) return n;
      }
      return cell;
    })
  );
  const ws = XLSX.utils.aoa_to_sheet(typedRows);

  // Tự căn chiều rộng cột cho đẹp, không bị cắt chữ hoặc ###
  const colCount = Math.max(...rows.map((r) => r.length), 1);
  ws['!cols'] = Array.from({ length: colCount }, (_, ci) => {
    const maxLen = Math.max(...rows.map((r) => String(r[ci] ?? '').length), 10);
    return { wch: Math.min(Math.max(maxLen + 4, 12), 48) };
  });

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'KetQuaAI');
  XLSX.writeFile(wb, filename);
}

export function AiAssistantView({ aiSettings, notify }: AiAssistantViewProps) {
  const fileRef = useRef<HTMLInputElement>(null);
  const endRef = useRef<HTMLDivElement>(null);

  const [messages, setMessages] = useState<ChatMessage[]>(() => loadSavedChat());
  const [input, setInput] = useState('');
  const [chatMode, setChatMode] = useState<AiChatMode>('auto');
  const [isDragging, setIsDragging] = useState(false);
  const [attachment, setAttachment] = useState<{
    name: string;
    sizeLabel: string;
    content: string;
  } | null>(null);
  const [loading, setLoading] = useState(false);

  // Modal xem trước trước khi xuất file
  const [previewModal, setPreviewModal] = useState<{
    type: 'word' | 'excel';
    content: string;
    tableRows?: string[][];
  } | null>(null);

  // Lưu tự động lịch sử chat mỗi khi thay đổi (chuyển tab / tắt app mở lại vẫn còn nguyên!)
  useEffect(() => {
    try {
      window.localStorage.setItem(CHAT_STORAGE_KEY, JSON.stringify(messages));
    } catch {
      // Bỏ qua nếu đầy storage
    }
  }, [messages]);

  const scrollToBottom = () => {
    window.setTimeout(() => {
      endRef.current?.scrollIntoView({ behavior: 'smooth' });
    }, 60);
  };

  const handleAttach = async (files: FileList | null) => {
    const file = files?.[0];
    if (!file) return;
    try {
      const content = await readAttachmentText(file);
      if (!content.trim()) {
        notify('Không đọc được nội dung chữ trong file này.', 'warning');
        return;
      }
      const sizeLabel =
        file.size >= 1024 * 1024
          ? `${(file.size / (1024 * 1024)).toFixed(1)} MB`
          : `${Math.max(1, Math.round(file.size / 1024))} KB`;
      setAttachment({ name: file.name, sizeLabel, content });
      if (chatMode === 'auto') setChatMode('file');
      notify(`Đã đính kèm "${file.name}". Gõ yêu cầu rồi bấm Gửi.`, 'info');
    } catch {
      notify('Chỉ hỗ trợ đọc nhanh file .docx, .pdf, .xlsx, .xls, .csv, .txt.', 'warning');
    }
  };

  const handleSend = async (customText?: string) => {
    const question = (customText ?? input).trim();
    if (!question && !attachment) return;
    if (loading) return;

    const fullContent = attachment
      ? `${question || 'Hãy tóm tắt và phân tích nội dung file này:'}\n\n[NỘI DUNG TỆP ĐÍNH KÈM: ${attachment.name}]\n${attachment.content}`
      : question;

    const userMsg: ChatMessage = {
      id: createId('msg'),
      role: 'user',
      content: question || `Phân tích tệp: ${attachment?.name}`,
      attachmentName: attachment?.name,
      timestamp: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }),
    };

    const nextHistory = [...messages, { ...userMsg, content: fullContent }];
    setMessages((prev) => [...prev, userMsg]);
    setInput('');
    setAttachment(null);
    setLoading(true);
    scrollToBottom();

    try {
      const res = await askAiWithFallback(
        aiSettings,
        nextHistory.filter((m) => m.id !== 'welcome_ai'),
        chatMode
      );
      setMessages((prev) => [
        ...prev,
        {
          id: createId('msg'),
          role: 'assistant',
          content: res.text,
          provider: res.provider,
          timestamp: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }),
        },
      ]);
      scrollToBottom();
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Không gọi được AI.', 'warning');
      setMessages((prev) => [
        ...prev,
        {
          id: createId('msg'),
          role: 'assistant',
          content: `⚠️ ${err instanceof Error ? err.message : 'Không gọi được AI.'}`,
          provider: 'Lỗi kết nối',
          timestamp: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }),
        },
      ]);
      scrollToBottom();
    } finally {
      setLoading(false);
    }
  };

  const clearHistory = () => {
    setMessages([WELCOME_MSG]);
    try {
      window.localStorage.removeItem(CHAT_STORAGE_KEY);
    } catch {}
    notify('Đã xóa lịch sử trò chuyện.', 'info');
  };

  const copyText = async (text: string) => {
    try {
      await navigator.clipboard.writeText(text);
      notify('Đã sao chép nội dung.', 'success');
    } catch {
      notify('Không sao chép được tự động.', 'warning');
    }
  };

  const confirmExportWord = async () => {
    if (!previewModal) return;
    try {
      await exportMarkdownToDocx(previewModal.content, `VanBan-AI-${new Date().toISOString().slice(0, 10)}`);
      notify('Đã xuất file Word (.docx) chuẩn đẹp!', 'success');
      setPreviewModal(null);
    } catch {
      notify('Không tạo được file Word (.docx).', 'warning');
    }
  };

  const confirmExportExcel = () => {
    if (!previewModal?.tableRows) return;
    exportStyledExcel(previewModal.tableRows, `TroLyAI-Bang-${new Date().toISOString().slice(0, 10)}.xlsx`);
    notify(`Đã xuất bảng (${previewModal.tableRows.length} dòng) ra file Excel (.xlsx)!`, 'success');
    setPreviewModal(null);
  };

  return (
    <div
      className="flex flex-col h-[calc(100vh-140px)] min-h-[540px] gap-3"
      onDragOver={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragLeave={() => setIsDragging(false)}
      onDrop={(e) => {
        e.preventDefault();
        setIsDragging(false);
        handleAttach(e.dataTransfer.files);
      }}
    >
      {/* Header gọn đẹp + gợi ý nhanh */}
      <section className="draft-card rounded-3xl px-4 py-3.5 space-y-2.5 shrink-0">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-3">
            <span className="rounded-2xl bg-gradient-to-br from-hydro to-[#0a4250] text-white p-2.5 shadow-[0_3px_0_#083642]">
              <Sparkles className="w-5 h-5" />
            </span>
            <div>
              <h2 className="text-base font-extrabold text-ink flex items-center gap-2">
                <span>Trợ lý AI Công việc</span>
                <span className="rounded-full bg-moss-light border border-moss/25 px-2 py-0.5 text-[10px] font-bold text-moss">
                  Linh hoạt · Nhớ ngữ cảnh
                </span>
              </h2>
              <p className="text-xs text-ink-muted">
                Kéo-thả file (.docx, .pdf, .xlsx, .csv) vào khung chat · Ưu tiên miễn phí: <strong>Groq → Gemini</strong>.
              </p>
            </div>
          </div>

          {messages.length > 1 && (
            <button
              onClick={clearHistory}
              className="btn-paper inline-flex items-center gap-1.5 rounded-xl px-3 py-1.5 text-xs font-bold text-brick cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Xóa chat</span>
            </button>
          )}
        </div>

        {messages.length <= 2 && (
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5 pt-0.5">
            {QUICK_PROMPTS.map((q, idx) => (
              <button
                key={idx}
                onClick={() => handleSend(q)}
                disabled={loading}
                className="rounded-xl border border-hydro/15 bg-surface-soft hover:border-hydro/40 hover:bg-hydro-light/50 px-3 py-2 text-[11px] font-semibold text-ink text-left transition-all cursor-pointer disabled:opacity-50 line-clamp-1"
                title={q}
              >
                <span className="text-hydro font-bold mr-1">✦</span>
                {q}
              </button>
            ))}
          </div>
        )}
      </section>

      {/* Khung hội thoại */}
      <section
        className={`draft-card relative rounded-3xl flex-1 overflow-y-auto p-4 sm:p-5 space-y-4 transition-colors ${
          isDragging ? 'ring-2 ring-hydro bg-hydro-light/25' : ''
        }`}
      >
        {isDragging && (
          <div className="pointer-events-none sticky top-2 z-20 mx-auto w-fit rounded-2xl bg-hydro px-4 py-2 text-xs font-extrabold text-white shadow-lg">
            Thả tệp vào đây để đính kèm cho Trợ lý AI
          </div>
        )}

        {messages.map((m) => {
          const isUser = m.role === 'user';
          const tableRows = !isUser ? extractMarkdownTables(m.content) : null;
          return (
            <div
              key={m.id}
              className={`flex items-end gap-2.5 ${isUser ? 'justify-end' : 'justify-start'}`}
            >
              {!isUser && (
                <div className="w-8 h-8 rounded-2xl bg-hydro-light border border-hydro/25 text-hydro flex items-center justify-center shrink-0 mb-1">
                  <Bot className="w-4 h-4" />
                </div>
              )}

              <div
                className={`max-w-[88%] sm:max-w-[78%] rounded-2xl px-4 py-3 text-sm space-y-2 ${
                  isUser
                    ? 'bg-gradient-to-br from-hydro to-[#0d4d5c] text-white rounded-br-sm shadow-[0_3px_0_#093844]'
                    : 'bg-white border border-border-line text-ink rounded-bl-sm shadow-[0_2px_8px_rgba(30,28,24,0.04)]'
                }`}
              >
                {m.attachmentName && (
                  <div
                    className={`inline-flex items-center gap-1.5 rounded-lg px-2.5 py-1 text-xs font-bold ${
                      isUser ? 'bg-white/20 text-white' : 'bg-amber-light text-amber-dark'
                    }`}
                  >
                    <Paperclip className="w-3.5 h-3.5" />
                    <span>{m.attachmentName}</span>
                  </div>
                )}

                {isUser ? (
                  <div className="whitespace-pre-wrap break-words leading-relaxed">{m.content}</div>
                ) : (
                  <ChatMarkdownBody content={m.content} />
                )}

                <div
                  className={`flex flex-wrap items-center justify-between gap-2 pt-1.5 border-t text-[11px] ${
                    isUser ? 'border-white/20 text-white/75' : 'border-border-line/70 text-ink-muted'
                  }`}
                >
                  <span className="font-medium">
                    {m.provider ? `${m.provider} · ` : ''}
                    {m.timestamp}
                  </span>

                  {!isUser && m.id !== 'welcome_ai' && !m.content.startsWith('⚠️') && (
                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        onClick={() => copyText(m.content)}
                        className="inline-flex items-center gap-1 rounded-lg bg-surface-soft border border-border-line px-2 py-1 font-bold text-ink hover:border-hydro cursor-pointer"
                      >
                        <Copy className="w-3 h-3 text-hydro" />
                        <span>Copy</span>
                      </button>
                      <button
                        onClick={() => setPreviewModal({ type: 'word', content: m.content })}
                        className="inline-flex items-center gap-1 rounded-lg bg-hydro-light border border-hydro/25 px-2.5 py-1 font-bold text-hydro hover:brightness-95 cursor-pointer"
                      >
                        <FileText className="w-3 h-3" />
                        <span>Xem &amp; Xuất Word</span>
                      </button>
                      {tableRows && (
                        <button
                          onClick={() =>
                            setPreviewModal({ type: 'excel', content: m.content, tableRows })
                          }
                          className="inline-flex items-center gap-1 rounded-lg bg-moss-light border border-moss/25 px-2.5 py-1 font-bold text-moss hover:brightness-95 cursor-pointer"
                        >
                          <FileSpreadsheet className="w-3 h-3" />
                          <span>Xem &amp; Xuất Excel</span>
                        </button>
                      )}
                    </div>
                  )}
                </div>
              </div>

              {isUser && (
                <div className="w-8 h-8 rounded-2xl bg-amber-light border border-amber-brass/30 text-amber-dark flex items-center justify-center shrink-0 mb-1">
                  <User className="w-4 h-4" />
                </div>
              )}
            </div>
          );
        })}

        {loading && (
          <div className="flex items-end gap-2.5 justify-start">
            <div className="w-8 h-8 rounded-2xl bg-hydro-light border border-hydro/25 text-hydro flex items-center justify-center shrink-0">
              <Bot className="w-4 h-4" />
            </div>
            <div className="rounded-2xl bg-white border border-border-line px-4 py-3 text-sm font-semibold text-ink-muted inline-flex items-center gap-2 shadow-sm">
              <Loader2 className="w-4 h-4 animate-spin text-hydro" />
              <span>AI đang phân tích và soạn câu trả lời...</span>
            </div>
          </div>
        )}
        <div ref={endRef} />
      </section>

      {/* Ô nhập câu hỏi + chọn chế độ AI */}
      <section className="draft-card rounded-3xl p-3 sm:p-4 space-y-2.5 shrink-0">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="inline-flex items-center gap-1 text-[11px] font-bold text-ink-muted mr-0.5">
              <Wand2 className="w-3.5 h-3.5 text-hydro" />
              <span>Chế độ:</span>
            </span>
            {(
              [
                { id: 'auto', label: 'Tự động' },
                { id: 'word', label: 'Soạn Word' },
                { id: 'excel', label: 'Bảng Excel' },
                { id: 'file', label: 'Phân tích file' },
              ] as { id: AiChatMode; label: string }[]
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setChatMode(opt.id)}
                className={`rounded-xl px-2.5 py-1 text-[11px] font-bold transition-all cursor-pointer ${
                  chatMode === opt.id
                    ? 'bg-hydro text-white shadow-[0_2px_0_#093844]'
                    : 'bg-surface-soft border border-border-line text-ink-muted hover:text-ink hover:border-hydro/40'
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>

          {attachment && (
            <div className="inline-flex items-center gap-2 rounded-xl bg-amber-light border border-amber-brass/35 px-3 py-1 text-xs font-bold text-amber-dark">
              <Paperclip className="w-3.5 h-3.5" />
              <span className="max-w-[200px] truncate">{attachment.name}</span>
              <span className="text-[10px] opacity-75">({attachment.sizeLabel})</span>
              <button
                type="button"
                onClick={() => setAttachment(null)}
                className="hover:text-brick cursor-pointer"
                title="Gỡ tệp"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          )}
        </div>

        {attachment && (
          <div className="flex flex-wrap items-center gap-1.5">
            {[
              'Tóm tắt những điểm quan trọng nhất trong tệp này.',
              'Kiểm tra lỗi và sửa lại câu chữ cho tự nhiên, giữ nguyên bố cục gốc.',
              'Trích xuất toàn bộ số liệu trong tệp thành bảng Markdown để xuất Excel.',
            ].map((actionPrompt, idx) => (
              <button
                key={idx}
                type="button"
                disabled={loading}
                onClick={() => handleSend(actionPrompt)}
                className="rounded-xl border border-amber-brass/35 bg-amber-light/60 hover:bg-amber-light px-2.5 py-1 text-[11px] font-bold text-amber-dark transition-colors cursor-pointer disabled:opacity-50"
              >
                ⚡ {actionPrompt.replace('.', '')}
              </button>
            ))}
          </div>
        )}

        <div className="flex items-end gap-2">
          <input
            ref={fileRef}
            type="file"
            accept=".docx,.pdf,.xlsx,.xls,.csv,.txt,.md"
            className="hidden"
            onChange={(e) => {
              handleAttach(e.target.files);
              e.target.value = '';
            }}
          />
          <button
            type="button"
            onClick={() => fileRef.current?.click()}
            disabled={loading}
            className="btn-paper rounded-2xl p-3 text-hydro cursor-pointer shrink-0 disabled:opacity-45"
            title="Đính kèm file (.docx, .pdf, .xlsx, .csv, .txt)"
          >
            <Paperclip className="w-5 h-5" />
          </button>

          <textarea
            rows={2}
            value={input}
            onChange={(e) => setInput(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === 'Enter' && !e.shiftKey) {
                e.preventDefault();
                handleSend();
              }
            }}
            placeholder="Nhập câu hỏi công việc (Enter để gửi, Shift+Enter xuống dòng)..."
            className="flex-1 rounded-2xl border border-border-line bg-surface-soft px-4 py-2.5 text-sm text-ink resize-none focus:border-hydro"
          />

          <button
            type="button"
            onClick={() => handleSend()}
            disabled={loading || (!input.trim() && !attachment)}
            className="btn-brass rounded-2xl px-5 py-3 text-sm font-extrabold inline-flex items-center gap-1.5 cursor-pointer shrink-0 disabled:opacity-45"
          >
            <Send className="w-4 h-4" />
            <span className="hidden sm:inline">Gửi</span>
          </button>
        </div>
      </section>

      {/* Modal XEM TRƯỚC Word A4 / Bảng Excel trước khi tải */}
      {previewModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
          <div
            onClick={() => setPreviewModal(null)}
            className="absolute inset-0 bg-ink/45 backdrop-blur-[3px]"
          />
          <div className="draft-card relative z-10 w-full max-w-4xl max-h-[90vh] rounded-3xl flex flex-col overflow-hidden">
            <div className="flex items-center justify-between gap-3 px-5 py-3.5 border-b border-border-line bg-surface">
              <div>
                <h3 className="text-base font-extrabold text-ink">
                  {previewModal.type === 'word'
                    ? 'Xem trước file Word (.docx — khổ A4)'
                    : 'Xem trước bảng Excel (.xlsx)'}
                </h3>
                <p className="text-xs text-ink-muted">Kiểm tra bố cục ổn rồi bấm nút tải file về máy.</p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                <button
                  onClick={previewModal.type === 'word' ? confirmExportWord : confirmExportExcel}
                  className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-xs font-extrabold cursor-pointer"
                >
                  <Download className="w-4 h-4" />
                  <span>
                    {previewModal.type === 'word' ? 'Tải Word (.docx)' : 'Tải Excel (.xlsx)'}
                  </span>
                </button>
                <button
                  onClick={() => setPreviewModal(null)}
                  className="btn-paper rounded-xl p-2 cursor-pointer"
                  aria-label="Đóng xem trước"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-y-auto p-5 bg-paper-deep/60">
              {previewModal.type === 'word' ? (
                <WordA4Preview markdown={previewModal.content} />
              ) : (
                <div className="overflow-x-auto rounded-2xl border border-border-line bg-white shadow-sm">
                  <table className="w-full text-sm border-collapse">
                    <thead>
                      <tr className="bg-hydro text-white">
                        {previewModal.tableRows?.[0]?.map((h, ci) => (
                          <th key={ci} className="border-r border-white/15 px-3 py-2.5 text-left font-bold whitespace-nowrap">
                            {h}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {previewModal.tableRows?.slice(1).map((row, ri) => (
                        <tr key={ri} className={ri % 2 === 0 ? 'bg-white' : 'bg-surface-soft'}>
                          {row.map((cell, ci) => {
                            const isNum = /^[\d.,\s]+$/.test(cell.trim()) && cell.trim().length > 0;
                            return (
                              <td
                                key={ci}
                                className={`border-t border-r border-border-line/70 px-3 py-2 ${
                                  isNum ? 'text-right font-mono' : 'text-left'
                                }`}
                              >
                                {cell}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
