import type { AiSettings } from '../types/app';

export interface ChatMessage {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  provider?: string;
  attachmentName?: string;
  timestamp: string;
}

export type AiChatMode = 'auto' | 'word' | 'excel' | 'file';

const BASE_SYSTEM_PROMPT = `Bạn là Trợ lý AI thông minh trong ứng dụng ThủyLợi Desk (hỗ trợ Xây dựng, Thủy lợi, Văn phòng và đời sống).
Nguyên tắc cốt lõi:
- Hiểu sâu ý định người dùng, trả lời thông minh, đi thẳng vào trọng tâm, tự nhiên bằng tiếng Việt (trừ khi được yêu cầu ngôn ngữ khác).
- KHÔNG máy móc ép khuôn hay bắt bẻ quy chuẩn nếu người dùng không yêu cầu.

1. KHI NGƯỜI DÙNG GỬI TỆP ĐÍNH KÈM (.docx, .pdf, .xlsx, .csv, .txt...):
   - Đọc kỹ toàn bộ nội dung tệp, nắm đúng bản chất (hợp đồng, bảng khối lượng, dự toán, báo cáo, ghi chú, tài liệu kỹ thuật...).
   - Giữ nguyên cấu trúc, văn phong và mẫu có sẵn của file người dùng gửi; làm thẳng điều người dùng nhờ (tóm tắt, kiểm tra lỗi/bất thường, điền số liệu, sửa câu chữ, viết lại, tính toán...).
   - TUYỆT ĐỐI KHÔNG tự ý bắt buộc file phải sửa theo Nghị định 30/2020/NĐ-CP hay đòi thêm Quốc hiệu, Tiêu ngữ nếu người dùng không yêu cầu.

2. KHI ĐƯỢC NHỜ SOẠN MỚI VĂN BẢN ĐỂ XUẤT WORD (.docx):
   - Chỉ áp dụng thể thức hành chính (Quốc hiệu - Tiêu ngữ, căn cứ, chữ ký...) khi người dùng nhờ soạn văn bản hành chính nhà nước hoặc yêu cầu rõ.
   - Với mẫu tự do, thư, ghi chú, báo cáo nhanh...: trình bày gọn gàng, chuyên nghiệp theo đúng ý họ.
   - Bọc phần ruột văn bản hoàn chỉnh giữa đúng 2 dòng \`---\` để ứng dụng tách sạch phần xem trước A4.

3. KHI ĐƯỢC NHỜ LẬP BẢNG EXCEL / THỐNG KÊ / VẬT TƯ / CHẤM CÔNG:
   - Trình bày dạng BẢNG MARKDOWN chuẩn (\`| STT | ... |\`).
   - Các cột số (số lượng, đơn giá, thành tiền...) CHỈ ghi số sạch hoặc để trống, không trộn chữ vào ô số để xuất Excel (.xlsx) dễ tính toán.`;

const MODE_HINTS: Record<AiChatMode, string> = {
  auto: '',
  word: '\n\n[Chế độ ưu tiên: Soạn thảo văn bản hoàn chỉnh, bố cục rõ ràng, bọc văn bản chính giữa 2 dòng `---` để người dùng xem trước A4 và xuất Word.]',
  excel: '\n\n[Chế độ ưu tiên: Trình bày dữ liệu dạng bảng Markdown chuẩn, cột số sạch không lẫn đơn vị chữ để xuất thẳng ra Excel.]',
  file: '\n\n[Chế độ ưu tiên: Phân tích sâu nội dung tệp đính kèm, chỉ ra điểm quan trọng/sai sót (nếu có) và đề xuất chỉnh sửa cụ thể theo đúng cấu trúc gốc.]',
};

function buildOrder(pref: AiSettings['preferredProvider']): ('groq' | 'deepseek' | 'gemini')[] {
  if (pref === 'groq') return ['groq', 'gemini', 'deepseek'];
  if (pref === 'gemini') return ['gemini', 'groq', 'deepseek'];
  if (pref === 'deepseek') return ['deepseek', 'groq', 'gemini'];
  return ['groq', 'gemini', 'deepseek'];
}

async function callGroq(
  key: string,
  systemPrompt: string,
  messages: { role: string; content: string }[]
): Promise<{ text: string; model: string }> {
  const models = ['openai/gpt-oss-120b', 'qwen/qwen3.8-27b'];
  let lastErr = '';
  for (const model of models) {
    try {
      const res = await fetch('https://api.groq.com/openai/v1/chat/completions', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${key}`,
        },
        body: JSON.stringify({
          model,
          messages: [{ role: 'system', content: systemPrompt }, ...messages],
          temperature: 0.35,
          max_tokens: 4096,
        }),
      });
      if (!res.ok) {
        lastErr = `Groq ${model} (${res.status}): ${await res.text()}`;
        continue;
      }
      const data = await res.json();
      const txt = data?.choices?.[0]?.message?.content;
      if (txt) return { text: String(txt).trim(), model };
    } catch (e) {
      lastErr = String(e);
    }
  }
  throw new Error(lastErr || 'Groq không phản hồi.');
}

async function callDeepSeek(
  key: string,
  systemPrompt: string,
  messages: { role: string; content: string }[]
): Promise<string> {
  const res = await fetch('https://api.deepseek.com/v1/chat/completions', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${key}`,
    },
    body: JSON.stringify({
      model: 'deepseek-chat',
      messages: [{ role: 'system', content: systemPrompt }, ...messages],
      temperature: 0.35,
      max_tokens: 2048,
    }),
  });
  if (!res.ok) {
    throw new Error(`DeepSeek lỗi (${res.status}): ${await res.text()}`);
  }
  const data = await res.json();
  const txt = data?.choices?.[0]?.message?.content;
  if (!txt) throw new Error('DeepSeek trả về rỗng.');
  return String(txt).trim();
}

async function callGemini(
  key: string,
  systemPrompt: string,
  messages: { role: string; content: string }[]
): Promise<{ text: string; model: string }> {
  const contents = messages.map((m) => ({
    role: m.role === 'assistant' ? 'model' : 'user',
    parts: [{ text: m.content }],
  }));
  const models = [
    'gemini-3.8-flash',
    'gemini-3.6-flash',
    'gemini-3-flash-preview',
    'gemini-flash-latest',
    'gemma-4-31b-it',
  ];
  let lastErr = '';
  for (const model of models) {
    try {
      const res = await fetch(
        `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${encodeURIComponent(
          key
        )}`,
        {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            systemInstruction: { parts: [{ text: systemPrompt }] },
            contents,
            generationConfig: { temperature: 0.35, maxOutputTokens: 4096 },
          }),
        }
      );
      if (!res.ok) {
        lastErr = `Gemini ${model} (${res.status})`;
        continue;
      }
      const data = await res.json();
      const txt = data?.candidates?.[0]?.content?.parts?.[0]?.text;
      if (txt) return { text: String(txt).trim(), model };
    } catch (e) {
      lastErr = String(e);
    }
  }
  throw new Error(lastErr || 'Gemini không phản hồi.');
}

export async function askAiWithFallback(
  aiSettings: AiSettings,
  history: ChatMessage[],
  mode: AiChatMode = 'auto'
): Promise<{ text: string; provider: string }> {
  const messages = history.slice(-16).map((m) => ({
    role: m.role,
    content: m.content,
  }));
  const systemPrompt = `${BASE_SYSTEM_PROMPT}${MODE_HINTS[mode] || ''}`;

  const order = buildOrder(aiSettings.preferredProvider);
  const errors: string[] = [];

  for (const provider of order) {
    try {
      if (provider === 'groq' && aiSettings.groqKey.trim()) {
        const res = await callGroq(aiSettings.groqKey.trim(), systemPrompt, messages);
        return { text: res.text, provider: `Groq Free (${res.model})` };
      }
      if (provider === 'gemini' && aiSettings.geminiKey.trim()) {
        const res = await callGemini(aiSettings.geminiKey.trim(), systemPrompt, messages);
        return { text: res.text, provider: `Gemini Free (${res.model})` };
      }
      if (provider === 'deepseek' && aiSettings.deepseekKey.trim()) {
        const text = await callDeepSeek(aiSettings.deepseekKey.trim(), systemPrompt, messages);
        const reason = errors.length > 0 ? ` · do ${errors.join('; ').slice(0, 90)}` : '';
        return { text, provider: `DeepSeek Chat${reason}` };
      }
    } catch (err) {
      errors.push(`${provider}: ${err instanceof Error ? err.message.slice(0, 90) : String(err)}`);
    }
  }

  throw new Error(
    errors.length > 0
      ? `Cả 3 AI đều không phản hồi được. Kiểm tra mạng hoặc API key trong Cài đặt.\n(${errors[0].slice(0, 180)})`
      : 'Chưa cấu hình API key nào trong mục Cài đặt.'
  );
}

/** Tách bảng Markdown đầu tiên từ câu trả lời AI để xuất thẳng Excel (.xlsx) */
export function extractMarkdownTables(text: string): string[][] | null {
  const lines = text.split(/\r?\n/);
  const rows: string[][] = [];
  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed.startsWith('|') || !trimmed.endsWith('|')) {
      if (rows.length >= 2) break;
      continue;
    }
    const cells = trimmed
      .slice(1, -1)
      .split('|')
      .map((c) => c.trim());
    // Bỏ dòng kẻ phân cách | --- | --- |
    if (cells.every((c) => /^[-:\s]+$/.test(c))) continue;
    rows.push(cells);
  }
  return rows.length >= 2 ? rows : null;
}
