import { describe, expect, it } from "vitest";
import { markdownToSafeDocxHtml } from "@/services/aiWorkspaceBridge";
import {
  assertLoopbackUrl,
  parseAiActionsFromResponse,
} from "@/services/localAiService";

describe("Chặng 2 — Local AI Offline Service & Bridge", () => {
  it("enforces strict loopback-only URLs (127.0.0.1 / localhost)", () => {
    expect(assertLoopbackUrl("http://127.0.0.1:11434/v1/")).toBe(
      "http://127.0.0.1:11434/v1"
    );
    expect(assertLoopbackUrl("http://localhost:8080/v1")).toBe(
      "http://localhost:8080/v1"
    );
    expect(() => assertLoopbackUrl("https://api.openai.com/v1")).toThrow();
    expect(() => assertLoopbackUrl("http://192.168.1.50:11434/v1")).toThrow();
    expect(() => assertLoopbackUrl("ftp://127.0.0.1:11434")).toThrow();
  });

  it("parses valid fenced vn-office-action blocks and ignores malformed JSON", () => {
    const response = [
      "Mình sẽ giúp bạn tính tổng cột E:",
      "```vn-office-action",
      '{"type":"xlsx_set_formula","label":"Điền tổng","cell":"f15","formula":"=SUM(E2:E14)"}',
      "```",
      "```vn-office-action",
      "{ invalid json }",
      "```",
      "```vn-office-action",
      '[{"type":"docx_insert","label":"Chèn sườn","content":"# BÁO CÁO"},{"type":"pdf_add_note","label":"Ghim ý chính","text":"Mục tiêu đạt 100%"}]',
      "```",
    ].join("\n");

    const actions = parseAiActionsFromResponse(response);
    expect(actions).toHaveLength(3);
    expect(actions[0]).toEqual({
      type: "xlsx_set_formula",
      label: "Điền tổng",
      cell: "F15",
      formula: "=SUM(E2:E14)",
    });
    expect(actions[1]).toEqual({
      type: "docx_insert",
      label: "Chèn sườn",
      content: "# BÁO CÁO",
    });
    expect(actions[2]).toEqual({
      type: "pdf_add_note",
      label: "Ghim ý chính",
      text: "Mục tiêu đạt 100%",
    });
  });

  it("converts AI Markdown to safe escaped HTML for Tiptap insertion", () => {
    const html = markdownToSafeDocxHtml(
      [
        "# BÁO CÁO <script>alert(1)</script>",
        "Nội dung **quan trọng** và *ghi chú*.",
        "- Ý thứ nhất",
        "- Ý thứ hai",
        "| Cột A | Cột B |",
        "| --- | --- |",
        "| 1 | Hoàn thành |",
      ].join("\n")
    );

    expect(html).toContain("<h1>BÁO CÁO &lt;script&gt;alert(1)&lt;/script&gt;</h1>");
    expect(html).not.toContain("<script>");
    expect(html).toContain("<strong>quan trọng</strong>");
    expect(html).toContain("<em>ghi chú</em>");
    expect(html).toContain("<ul><li>Ý thứ nhất</li><li>Ý thứ hai</li></ul>");
    expect(html).toContain("<table><tbody><tr><th>Cột A</th><th>Cột B</th></tr><tr><td>1</td><td>Hoàn thành</td></tr></tbody></table>");
  });
});
