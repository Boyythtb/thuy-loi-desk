import { useEffect, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import mammoth from 'mammoth';
import {
  Copy,
  Download,
  FileSpreadsheet,
  FileText,
  Loader2,
  Paperclip,
  Send,
  Sparkles,
  Trash2,
  X,
} from 'lucide-react';
import type { AiSettings } from '../../types/app';
import { askAiWithFallback, extractMarkdownTables, type ChatMessage } from '../../lib/aiClient';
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
    'Chào bạn! Tôi là Trợ lý AI của ThủyLợi Desk.\n\n• Hỏi bất kỳ việc gì về công việc, xây dựng, thủy lợi, Excel, Word, PDF.\n• Bấm nút kẹp giấy để đính kèm file (.docx, .xlsx, .csv, .txt) nhờ tôi tóm tắt, kiểm tra hoặc viết lại.\n• Bấm "Xem & Xuất Word" hoặc "Xem & Xuất Excel" ngay dưới câu trả lời để xem trước trang A4 / bảng tính thật rồi mới tải về!',
  provider: 'Hệ thống',
  timestamp: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }),
};

const QUICK_PROMPTS = [
  'Soạn giúp tôi Biên bản bàn giao mặt bằng thi công kênh mương chuẩn Nghị định 30 để xuất Word.',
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

async function readAttachmentText(file: File): Promise<string> {
  const name = file.name.toLowerCase();
  if (name.endsWith('.docx')) {
    const buf = await file.arrayBuffer();
    const res = await mammoth.extractRawText({ arrayBuffer: buf });
    return res.value.slice(0, 12000);
  }
  if (/\.(xlsx|xls|csv)$/.test(name)) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const first = wb.SheetNames[0];
    const csv = first ? XLSX.utils.sheet_to_csv(wb.Sheets[first]) : '';
    return csv.slice(0, 12000);
  }
  const text = await file.text();
  return text.slice(0, 12000);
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

/** Render inline **bold** và *italic* cho bản xem trước A4 */
function renderInlineJsx(text: string) {
  const segments = text.split(/(\*\*[^*]+\*\*|\*[^*]+\*)/g);
  return segments.map((seg, i) => {
    if (seg.startsWith('**') && seg.endsWith('**')) {
      return <strong key={i}>{seg.slice(2, -2)}</strong>;
    }
    if (seg.startsWith('*') && seg.endsWith('*')) {
      return <em key={i}>{seg.slice(1, -1)}</em>;
    }
    return <span key={i}>{seg}</span>;
  });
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
  const [attachment, setAttachment] = useState<{ name: string; content: string } | null>(null);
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
      setAttachment({ name: file.name, content });
      notify(`Đã đính kèm "${file.name}". Gõ yêu cầu rồi bấm Gửi.`, 'info');
    } catch {
      notify('Chỉ hỗ trợ đọc nhanh file .docx, .xlsx, .xls, .csv, .txt.', 'warning');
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
      const res = await askAiWithFallback(aiSettings, nextHistory.filter((m) => m.id !== 'welcome_ai'));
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
    <div className="flex flex-col h-[calc(100vh-140px)] min-h-[540px] gap-3.5">
      {/* Header + gợi ý nhanh */}
      <section className="draft-card rounded-3xl p-4 space-y-3 shrink-0">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2.5">
            <span className="rounded-xl bg-hydro text-white p-2">
              <Sparkles className="w-5 h-5" />
            </span>
            <div>
              <h2 className="text-base font-extrabold text-ink">Trợ lý AI Công việc</h2>
              <p className="text-xs text-ink-muted">
                Tự lưu lịch sử chat · Ưu tiên miễn phí: <strong>Groq → Gemini</strong> (dự phòng <strong>DeepSeek</strong>).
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

        <div className="flex flex-wrap gap-1.5">
          {QUICK_PROMPTS.map((q, idx) => (
            <button
              key={idx}
              onClick={() => handleSend(q)}
              disabled={loading}
              className="rounded-xl border border-hydro/20 bg-hydro-light/55 hover:bg-hydro-light px-3 py-1.5 text-[11px] font-semibold text-hydro text-left transition-colors cursor-pointer disabled:opacity-50"
            >
              {q.length > 62 ? `${q.slice(0, 62)}...` : q}
            </button>
          ))}
        </div>
      </section>

      {/* Khung hội thoại */}
      <section className="draft-card rounded-3xl flex-1 overflow-y-auto p-4 sm:p-5 space-y-4">
        {messages.map((m) => {
          const isUser = m.role === 'user';
          const tableRows = !isUser ? extractMarkdownTables(m.content) : null;
          return (
            <div key={m.id} className={`flex ${isUser ? 'justify-end' : 'justify-start'}`}>
              <div
                className={`max-w-[92%] sm:max-w-[82%] rounded-2xl px-4 py-3 text-sm leading-relaxed space-y-2 ${
                  isUser
                    ? 'bg-hydro text-white rounded-br-md shadow-[0_2px_0_#0a4250]'
                    : 'bg-surface-soft border border-border-line text-ink rounded-bl-md'
                }`}
              >
                {m.attachmentName && (
                  <div className="inline-flex items-center gap-1.5 rounded-lg bg-white/20 px-2.5 py-1 text-xs font-bold">
                    <Paperclip className="w-3.5 h-3.5" />
                    <span>{m.attachmentName}</span>
                  </div>
                )}

                <div className="whitespace-pre-wrap break-words">{m.content}</div>

                <div
                  className={`flex flex-wrap items-center justify-between gap-2 pt-1.5 border-t text-[11px] ${
                    isUser ? 'border-white/20 text-white/75' : 'border-border-line/70 text-ink-muted'
                  }`}
                >
                  <span>
                    {m.provider ? `${m.provider} · ` : ''}
                    {m.timestamp}
                  </span>

                  {!isUser && m.id !== 'welcome_ai' && !m.content.startsWith('⚠️') && (
                    <div className="flex flex-wrap items-center gap-1.5">
                      <button
                        onClick={() => copyText(m.content)}
                        className="inline-flex items-center gap-1 rounded-lg bg-white border border-border-line px-2 py-1 font-bold text-ink hover:border-hydro cursor-pointer"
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
            </div>
          );
        })}

        {loading && (
          <div className="flex justify-start">
            <div className="rounded-2xl bg-surface-soft border border-border-line px-4 py-3 text-sm font-semibold text-ink-muted inline-flex items-center gap-2">
              <Loader2 className="w-4 h-4 animate-spin text-hydro" />
              <span>AI đang suy nghĩ và soạn nội dung...</span>
            </div>
          </div>
        )}
        <div ref={endRef} />
      </section>

      {/* Ô nhập câu hỏi */}
      <section className="draft-card rounded-3xl p-3 sm:p-4 space-y-2 shrink-0">
        {attachment && (
          <div className="inline-flex items-center gap-2 rounded-xl bg-amber-light border border-amber-brass/30 px-3 py-1.5 text-xs font-bold text-amber-dark">
            <Paperclip className="w-3.5 h-3.5" />
            <span>Đã đính kèm: {attachment.name}</span>
            <button onClick={() => setAttachment(null)} className="hover:text-brick cursor-pointer">
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        )}

        <div className="flex items-end gap-2">
          <input
            ref={fileRef}
            type="file"
            accept=".docx,.xlsx,.xls,.csv,.txt,.md"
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
            title="Đính kèm file (.docx, .xlsx, .csv, .txt)"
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
                    ? 'Xem trước file Word (.docx — chuẩn A4 Nghị định 30)'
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
