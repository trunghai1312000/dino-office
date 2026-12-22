// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { Editor } from "@tiptap/core";
import StarterKit from "@tiptap/starter-kit";
import { DocxEquation } from "../tiptapExtensions";
import { sanitizeMathml } from "../sanitizeMathml";
import { ommlToMathML, latexToOmml } from "@/engines/docx-engine/math";

describe("MathML trong tài liệu Word", () => {
  it("không cho thuộc tính HTML ghi đè công thức đã lọc và lọc lại khi hiển thị", () => {
    const editor = new Editor({
      extensions: [StarterKit, DocxEquation],
      content: '<p><span data-docx-equation="true" mathml="untrusted"><math><mi onclick="alert(1)">x</mi></math></span></p>',
    });
    try {
      expect(editor.state.doc.nodeAt(1)?.attrs.mathml).toBe("<math><mi>x</mi></math>");
      editor.commands.setContent({
        type: "doc", content: [{ type: "paragraph", content: [{
          type: "docxEquation",
          attrs: { mathml: '<math><mi onclick="alert(1)">y</mi><mtext><img src=x onerror=alert(1)></mtext></math>' },
        }] }],
      });
      const equation = editor.view.dom.querySelector("[data-docx-equation]")!;
      expect(equation.querySelector("mi")?.textContent).toBe("y");
      expect(equation.querySelector("img, [onclick], [onerror]")).toBeNull();
    } finally {
      editor.destroy();
    }
  });

  it("giữ công thức và các thuộc tính được phép", () => {
    const input = '<math display="block"><semantics><mfrac linethickness="2px"><mi mathcolor="red">x</mi><mn>2</mn></mfrac></semantics></math>';
    expect(sanitizeMathml(input)).toBe(input);
    const generated = ommlToMathML("<m:oMath>" + latexToOmml("\\frac{a}{b}") + "</m:oMath>");
    expect(sanitizeMathml(generated)).toContain("<mfrac>");
  });

  it("loại bỏ ảnh, sự kiện, liên kết và thuộc tính ngoài danh sách", () => {
    const input = '<math><mtext><img src=x onerror=alert(1)></mtext><mi onclick="alert(1)" href="x" style="color:red" data-x="x" aria-label="x" mathvariant="bold">y</mi></math>';
    expect(sanitizeMathml(input)).toBe('<math><mtext></mtext><mi mathvariant="bold">y</mi></math>');
  });

  it("không giữ nội dung nhúng, kể cả sau khi trình duyệt phân tích lại", () => {
    const input = '<math><mi>x</mi><annotation-xml encoding="text/html"><svg onload="alert(1)"></svg></annotation-xml><mtext><a href="x">a</a><script>alert(1)</script><iframe></iframe><object></object><embed></mtext></math><img src=x>';
    const clean = sanitizeMathml(input);
    expect(clean).toContain("<mi>x</mi>");
    expect(clean).not.toMatch(/annotation|svg|iframe|object|embed|script|<a\b|img|alert|onload/i);
    expect(sanitizeMathml(clean)).toBe(clean);
    expect(sanitizeMathml("<div>HTML</div>")).toBe("");
  });
});
