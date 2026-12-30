import type { AiSettings } from '../types/app';

export interface ChatMessage {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  provider?: string;
  attachmentName?: string;
  timestamp: string;
}

const SYSTEM_PROMPT = `Bạn là Trợ lý AI Công việc tích hợp trong ứng dụng ThủyLợi Desk (hỗ trợ công việc Xây dựng, Thủy lợi và Tin học văn phòng tại Việt Nam).
Hãy trả lời rõ ràng, ngắn gọn, chính xác bằng tiếng Việt.
- Khi được nhờ SOẠN VĂN BẢN (biên bản, báo cáo, công văn, tờ trình, phiếu đề nghị...):
  + Tuân thủ thể thức hành chính Việt Nam (Nghị định 30/2020/NĐ-CP): Quốc hiệu - Tiêu ngữ, tên văn bản IN HOA, căn cứ, thành phần, nội dung, kết luận, bảng chữ ký.
  + Bọc toàn bộ văn bản chính giữa đúng 2 dòng \`---\` để ứng dụng tách sạch khi xuất Word (.docx).
  + Dùng bảng Markdown chuẩn (\`| Cột 1 | Cột 2 |\`) cho danh mục hạng mục hoặc phần chữ ký.
- Khi được nhờ LẬP BẢNG EXCEL / THỐNG KÊ / VẬT TƯ / CHẤM CÔNG:
  + Trình bày dạng BẢNG MARKDOWN chuẩn (\`| STT | ... |\`).
  + Các cột số (số lượng, đơn giá, thành tiền...) CHỈ ghi số sạch hoặc để trống, không trộn chữ vào ô số để xuất Excel (.xlsx) dễ tính toán.`;

function buildOrder(pref: AiSettings['preferredProvider']): ('groq' | 'deepseek' | 'gemini')[] {
  if (pref === 'groq') return ['groq', 'gemini', 'deepseek'];
  if (pref === 'gemini') return ['gemini', 'groq', 'deepseek'];
  if (pref === 'deepseek') return ['deepseek', 'groq', 'gemini'];
  return ['groq', 'gemini', 'deepseek'];
}

async function callGroq(key: string, messages: { role: string; content: string }[]): Promise<{ text: string; model: string }> {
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
          messages: [{ role: 'system', content: SYSTEM_PROMPT }, ...messages],
          temperature: 0.35,
          max_tokens: 2048,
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

async function callDeepSeek(key: string, messages: { role: string; content: string }[]): Promise<string> {
  const res = await fetch('https://api.deepseek.com/v1/chat/completions', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${key}`,
    },
    body: JSON.stringify({
      model: 'deepseek-chat',
      messages: [{ role: 'system', content: SYSTEM_PROMPT }, ...messages],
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

async function callGemini(key: string, messages: { role: string; content: string }[]): Promise<{ text: string; model: string }> {
  const contents = messages.map((m) => ({
    role: m.role === 'assistant' ? 'model' : 'user',
    parts: [{ text: m.content }],
  }));
  const models = ['gemini-flash-latest', 'gemini-3-flash-preview', 'gemma-4-31b-it'];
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
            systemInstruction: { parts: [{ text: SYSTEM_PROMPT }] },
            contents,
            generationConfig: { temperature: 0.35, maxOutputTokens: 2048 },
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
  history: ChatMessage[]
): Promise<{ text: string; provider: string }> {
  const messages = history.slice(-10).map((m) => ({
    role: m.role,
    content: m.content,
  }));

  const order = buildOrder(aiSettings.preferredProvider);
  const errors: string[] = [];

  for (const provider of order) {
    try {
      if (provider === 'groq' && aiSettings.groqKey.trim()) {
        const res = await callGroq(aiSettings.groqKey.trim(), messages);
        return { text: res.text, provider: `Groq Free (${res.model})` };
      }
      if (provider === 'gemini' && aiSettings.geminiKey.trim()) {
        const res = await callGemini(aiSettings.geminiKey.trim(), messages);
        return { text: res.text, provider: `Gemini Free (${res.model})` };
      }
      if (provider === 'deepseek' && aiSettings.deepseekKey.trim()) {
        const text = await callDeepSeek(aiSettings.deepseekKey.trim(), messages);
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
