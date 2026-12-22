import type { ModuleType } from "@/types";

/**
 * 100% Offline Local AI client for VN-Office.
 * Strictly enforces loopback-only endpoints (`127.0.0.1`, `localhost`, `[::1]`)
 * compatible with Ollama (`/v1`) and `llama-server.exe` (`/v1`).
 * Zero cloud calls, zero telemetry, zero bundled multi-GB model weights.
 */

export type LocalAiProvider = "ollama" | "llama-server";

export interface LocalAiConfig {
  enabled: boolean;
  provider: LocalAiProvider;
  baseUrl: string;
  model: string;
  temperature: number;
  maxTokens: number;
}

export interface LocalAiChatMessage {
  role: "system" | "user" | "assistant";
  content: string;
}

export type LocalAiAction =
  | { type: "docx_insert"; label: string; content: string }
  | { type: "docx_replace_selection"; label: string; content: string }
  | { type: "xlsx_set_formula"; label: string; cell: string; formula: string }
  | {
      type: "xlsx_fill_table";
      label: string;
      startCell: string;
      rows: Array<Array<string | number>>;
    }
  | { type: "pdf_jump_page"; label: string; page: number }
  | { type: "pdf_add_note"; label: string; text: string };

const LS_KEY = "vn_office_local_ai_config_v1";

export const DEFAULT_LOCAL_AI_CONFIG: LocalAiConfig = {
  enabled: false,
  provider: "ollama",
  baseUrl: "http://127.0.0.1:11434/v1",
  model: "qwen2.5:7b",
  temperature: 0.25,
  maxTokens: 2048,
};

export function loadLocalAiConfig(): LocalAiConfig {
  if (typeof window === "undefined") return { ...DEFAULT_LOCAL_AI_CONFIG };
  try {
    const raw = window.localStorage.getItem(LS_KEY);
    if (!raw) return { ...DEFAULT_LOCAL_AI_CONFIG };
    const parsed = JSON.parse(raw) as Partial<LocalAiConfig>;
    return {
      ...DEFAULT_LOCAL_AI_CONFIG,
      ...parsed,
    };
  } catch {
    return { ...DEFAULT_LOCAL_AI_CONFIG };
  }
}

export function saveLocalAiConfig(config: LocalAiConfig): LocalAiConfig {
  const sanitized = {
    ...config,
    baseUrl: config.baseUrl.trim().replace(/\/+$/, ""),
    model: config.model.trim(),
  };
  if (typeof window !== "undefined") {
    try {
      window.localStorage.setItem(LS_KEY, JSON.stringify(sanitized));
    } catch {
      // Ignore quota errors
    }
  }
  return sanitized;
}

/**
 * Hard offline security boundary: rejects any non-loopback endpoint so document
 * content can never leave the user's machine.
 */
export function assertLoopbackUrl(rawUrl: string): string {
  let parsed: URL;
  try {
    parsed = new URL(rawUrl.trim());
  } catch {
    throw new Error("Địa chỉ máy chủ AI cục bộ không hợp lệ (ví dụ: http://127.0.0.1:11434/v1).");
  }
  if (parsed.protocol !== "http:" && parsed.protocol !== "https:") {
    throw new Error("Chỉ hỗ trợ giao thức HTTP nội bộ (http://127.0.0.1:...).");
  }
  const host = parsed.hostname.toLowerCase();
  const isLoopback = host === "127.0.0.1" || host === "localhost" || host === "[::1]";
  if (!isLoopback) {
    throw new Error(
      "Chế độ Offline 100% chỉ cho phép kết nối máy chủ AI cục bộ (127.0.0.1 hoặc localhost)."
    );
  }
  return parsed.toString().replace(/\/+$/, "");
}

export async function probeLocalAiServer(baseUrl: string): Promise<{
  ok: boolean;
  models: string[];
  error?: string;
}> {
  try {
    const cleanUrl = assertLoopbackUrl(baseUrl);
    const controller = new AbortController();
    const timer = window.setTimeout(() => controller.abort(), 4500);
    try {
      const res = await fetch(`${cleanUrl}/models`, {
        method: "GET",
        signal: controller.signal,
      });
      if (!res.ok) {
        return { ok: false, models: [], error: `Máy chủ phản hồi mã HTTP ${res.status}.` };
      }
      const data = (await res.json()) as {
        data?: Array<{ id?: string }>;
        models?: Array<{ name?: string; id?: string }>;
      };
      const ids = Array.isArray(data.data)
        ? data.data.map((m) => m.id).filter((id): id is string => Boolean(id))
        : Array.isArray(data.models)
          ? data.models
              .map((m) => m.id || m.name)
              .filter((id): id is string => Boolean(id))
          : [];
      return { ok: true, models: ids };
    } finally {
      window.clearTimeout(timer);
    }
  } catch (err) {
    const msg =
      err instanceof Error
        ? err.name === "AbortError"
          ? "Hết thời gian chờ (không tìm thấy Ollama hoặc llama-server đang chạy)."
          : err.message
        : "Không thể kết nối máy chủ AI cục bộ.";
    return { ok: false, models: [], error: msg };
  }
}

export async function streamLocalAiChat(
  config: LocalAiConfig,
  messages: LocalAiChatMessage[],
  opts: {
    onToken?: (chunk: string, fullText: string) => void;
    signal?: AbortSignal;
  } = {}
): Promise<string> {
  const cleanUrl = assertLoopbackUrl(config.baseUrl);
  const res = await fetch(`${cleanUrl}/chat/completions`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    signal: opts.signal,
    body: JSON.stringify({
      model: config.model || "qwen2.5:7b",
      messages,
      temperature: config.temperature,
      max_tokens: config.maxTokens,
      stream: true,
    }),
  });

  if (!res.ok) {
    const detail = await res.text().catch(() => "");
    throw new Error(
      `Máy chủ AI cục bộ trả về lỗi HTTP ${res.status}${detail ? `: ${detail.slice(0, 180)}` : ""}`
    );
  }

  // Fallback for servers ignoring `stream: true`
  const contentType = res.headers.get("content-type") ?? "";
  if (contentType.includes("application/json") || !res.body) {
    const json = (await res.json()) as {
      choices?: Array<{ message?: { content?: string } }>;
    };
    const text = json.choices?.[0]?.message?.content ?? "";
    opts.onToken?.(text, text);
    return text;
  }

  const reader = res.body.getReader();
  const decoder = new TextDecoder("utf-8");
  let buffer = "";
  let fullText = "";

  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    buffer += decoder.decode(value, { stream: true });
    const lines = buffer.split(/\r?\n/);
    buffer = lines.pop() ?? "";

    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line.startsWith("data:")) continue;
      const payload = line.slice(5).trim();
      if (!payload || payload === "[DONE]") continue;
      try {
        const parsed = JSON.parse(payload) as {
          choices?: Array<{ delta?: { content?: string } }>;
        };
        const delta = parsed.choices?.[0]?.delta?.content ?? "";
        if (delta) {
          fullText += delta;
          opts.onToken?.(delta, fullText);
        }
      } catch {
        // Ignore partial/malformed SSE chunk
      }
    }
  }

  return fullText;
}

const VALID_ACTION_TYPES = new Set([
  "docx_insert",
  "docx_replace_selection",
  "xlsx_set_formula",
  "xlsx_fill_table",
  "pdf_jump_page",
  "pdf_add_note",
]);

/** Extracts safe structured action payloads from fenced ```vn-office-action blocks. */
export function parseAiActionsFromResponse(text: string): LocalAiAction[] {
  const actions: LocalAiAction[] = [];
  const regex = /```vn-office-action\s*([\s\S]*?)```/gi;
  let match: RegExpExecArray | null;

  while ((match = regex.exec(text)) !== null) {
    const rawJson = (match[1] ?? "").trim();
    if (!rawJson) continue;
    try {
      const parsed = JSON.parse(rawJson) as unknown;
      const items = Array.isArray(parsed) ? parsed : [parsed];
      for (const item of items) {
        if (!item || typeof item !== "object") continue;
        const obj = item as Record<string, unknown>;
        const type = typeof obj.type === "string" ? obj.type : "";
        if (!VALID_ACTION_TYPES.has(type)) continue;
        const label =
          typeof obj.label === "string" && obj.label.trim()
            ? obj.label.trim()
            : "Áp dụng thay đổi";

        if (type === "docx_insert" && typeof obj.content === "string" && obj.content.trim()) {
          actions.push({ type, label, content: obj.content });
        } else if (
          type === "docx_replace_selection" &&
          typeof obj.content === "string" &&
          obj.content.trim()
        ) {
          actions.push({ type, label, content: obj.content });
        } else if (
          type === "xlsx_set_formula" &&
          typeof obj.cell === "string" &&
          /^[A-Za-z]+\d+$/.test(obj.cell.trim()) &&
          typeof obj.formula === "string" &&
          obj.formula.trim()
        ) {
          actions.push({
            type,
            label,
            cell: obj.cell.trim().toUpperCase(),
            formula: obj.formula.trim(),
          });
        } else if (
          type === "xlsx_fill_table" &&
          typeof obj.startCell === "string" &&
          /^[A-Za-z]+\d+$/.test(obj.startCell.trim()) &&
          Array.isArray(obj.rows) &&
          obj.rows.length > 0
        ) {
          const rows = obj.rows
            .filter(Array.isArray)
            .map((r) =>
              r.map((cell) =>
                typeof cell === "number" || typeof cell === "string"
                  ? cell
                  : String(cell ?? "")
              )
            );
          if (rows.length > 0) {
            actions.push({
              type,
              label,
              startCell: obj.startCell.trim().toUpperCase(),
              rows,
            });
          }
        } else if (
          type === "pdf_jump_page" &&
          typeof obj.page === "number" &&
          Number.isInteger(obj.page) &&
          obj.page >= 1
        ) {
          actions.push({ type, label, page: obj.page });
        } else if (
          type === "pdf_add_note" &&
          typeof obj.text === "string" &&
          obj.text.trim()
        ) {
          actions.push({ type, label, text: obj.text.trim() });
        }
      }
    } catch {
      // Silently skip malformed JSON blocks emitted by small local LLMs
    }
  }

  return actions;
}

export function buildModuleSystemPrompt(
  moduleType: ModuleType | null,
  contextText: string
): string {
  const base = [
    "Bạn là Trợ lý AI cục bộ chạy offline bên trong ứng dụng văn phòng VN-Office.",
    "Luôn trả lời bằng tiếng Việt ngắn gọn, rõ ràng, chuyên nghiệp, KHÔNG tự bịa số liệu hay tên riêng.",
    "Khi người dùng yêu cầu thực hiện thao tác trực tiếp trên tài liệu, hãy giải thích ngắn rồi xuất một khối lệnh JSON đúng định dạng ```vn-office-action ... ``` để người dùng bấm nút áp dụng an toàn.",
  ];

  if (moduleType === "docx") {
    base.push(
      'Các lệnh hỗ trợ cho Word (DOCX):',
      '- Chèn nội dung (sườn báo cáo, đoạn văn, bảng Markdown): ```vn-office-action\n{"type":"docx_insert","label":"Chèn sườn báo cáo","content":"# TIÊU ĐỀ\\n\\n## 1. ..."}\n```',
      '- Thay thế đoạn đang chọn: ```vn-office-action\n{"type":"docx_replace_selection","label":"Thay thế đoạn đang chọn","content":"..."}\n```'
    );
  } else if (moduleType === "xlsx") {
    base.push(
      "Các lệnh hỗ trợ cho Excel (XLSX):",
      '- Ghi công thức hoặc giá trị vào ô cụ thể (LUÔN dùng tên hàm Excel tiếng Anh: SUM, SUMIFS, AVERAGE, IF, COUNTIF, VLOOKUP, XLOOKUP, INDEX, MATCH): ```vn-office-action\n{"type":"xlsx_set_formula","label":"Điền =SUM(E2:E10) vào F11","cell":"F11","formula":"=SUM(E2:E10)"}\n```',
      '- Điền cả bảng dữ liệu từ ô bắt đầu: ```vn-office-action\n{"type":"xlsx_fill_table","label":"Tạo bảng theo dõi công việc","startCell":"A1","rows":[["STT","Công việc","Trạng thái"],[1,"Báo cáo quý","Đang làm"]]}\n```'
    );
  } else if (moduleType === "pdf") {
    base.push(
      "Các lệnh hỗ trợ cho PDF:",
      '- Chuyển đến trang: ```vn-office-action\n{"type":"pdf_jump_page","label":"Đi tới trang 2","page":2}\n```',
      '- Ghim ghi chú lên trang hiện tại: ```vn-office-action\n{"type":"pdf_add_note","label":"Ghim ghi chú tóm tắt","text":"..."}\n```'
    );
  }

  if (contextText.trim()) {
    base.push("\n--- NGỮ CẢNH TÀI LIỆU ĐANG MỞ ---\n" + contextText.slice(0, 3800));
  }

  return base.join("\n");
}

/**
 * Optional strict anti-hallucination OCR spelling/line polish via the user's
 * local LLM (never invents numbers, dates, names, or missing sentences).
 */
export async function polishVietnameseOcrWithLocalAi(
  rawText: string,
  config: LocalAiConfig
): Promise<string> {
  if (!config.enabled || !rawText.trim()) return rawText;
  const messages: LocalAiChatMessage[] = [
    {
      role: "system",
      content:
        "Bạn là bộ sửa lỗi chính tả OCR tiếng Việt. CHỈ sửa lỗi dấu thanh, chữ dính, lỗi ký tự (0/O, 1/l, d/đ). TUYỆT ĐỐI giữ nguyên 100% số liệu, ngày tháng, mã văn bản, tên riêng và thứ tự dòng. Chỉ trả về văn bản đã sửa, không giải thích.",
    },
    { role: "user", content: rawText.slice(0, 4000) },
  ];
  const result = await streamLocalAiChat(
    { ...config, temperature: 0.05 },
    messages
  );
  return result.trim() || rawText;
}
