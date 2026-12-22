import { describe, expect, it } from "vitest";
import {
  compareDocuments,
  diffText,
  hashProtectionPassword,
  parseDocx,
  saveDocx,
  verifyProtectionPassword,
  type CommentInfo,
} from "@/engines/docx-engine";
import { exportHtmlToDocxBytes } from "@/modules/docx/docxService";
import {
  simplifyStrokePoints,
  strokeHitTest,
  strokePathD,
  type InkStroke,
} from "@/modules/docx/features/inkEngine";
import {
  makeInitials,
  makeNextCommentId,
} from "@/modules/docx/features/reviewEngine";

describe("Phase 2C — Ink Drawing Engine", () => {
  it("builds smooth SVG paths and simplifies closely spaced points", () => {
    const raw = [
      { x: 0, y: 0 },
      { x: 0.5, y: 0.2 },
      { x: 10, y: 5 },
      { x: 20, y: 15 },
    ];
    const simplified = simplifyStrokePoints(raw, 1.5);
    expect(simplified.length).toBe(3);

    const d = strokePathD(simplified);
    expect(d).toMatch(/^M 0\.0 0\.0 Q 10\.0 5\.0 15\.0 10\.0 L 20\.0 15\.0$/);
  });

  it("hit-tests eraser coordinates accurately against strokes", () => {
    const stroke: InkStroke = {
      id: "s1",
      kind: "pen",
      color: "#0F172A",
      width: 4,
      points: [
        { x: 10, y: 10 },
        { x: 100, y: 10 },
      ],
    };
    expect(strokeHitTest(stroke, { x: 50, y: 14 }, 6)).toBe(true);
    expect(strokeHitTest(stroke, { x: 50, y: 40 }, 6)).toBe(false);
  });
});

describe("Phase 2C — Review Helpers & Document Protection", () => {
  it("generates sequential comment ids and Vietnamese initials", () => {
    const list: CommentInfo[] = [
      { id: "1", author: "Nguyễn Trung Hải", text: "A" },
      { id: "5", author: "Lê Minh", text: "B" },
    ];
    expect(makeNextCommentId(list)).toBe("6");
    expect(makeInitials("Nguyễn Trung Hải")).toBe("TH");
  });

  it("hashes and verifies Word documentProtection passwords via WebCrypto SHA-512", async () => {
    const hashed = await hashProtectionPassword("mat-khau-123", 1000);
    const protection = {
      edit: "readOnly",
      enforced: true,
      ...hashed,
    };
    expect(await verifyProtectionPassword("mat-khau-123", protection)).toBe(true);
    expect(await verifyProtectionPassword("sai-mat-khau", protection)).toBe(false);
  });

  it("persists comments and protection directly in OOXML via saveDocx round-trip", async () => {
    const bytes = await exportHtmlToDocxBytes("<p>Nội dung gốc cần duyệt.</p>");
    const parsed = await parseDocx(bytes);
    const saved = await saveDocx(
      parsed,
      parsed.blocks.map((b) =>
        b.docxIndex !== null
          ? { kind: "original" as const, docxIndex: b.docxIndex }
          : { kind: "generated" as const, block: { type: "paragraph" as const, runs: [{ text: "" }] } }
      ),
      {
        comments: [
          {
            id: "1",
            author: "VN-Office Reviewer",
            initials: "VR",
            date: "2026-12-21T04:00:00.000Z",
            text: "Cần rà soát lại số liệu.",
            done: false,
          },
        ],
        protection: { edit: "comments", enforced: true },
      }
    );

    const reopened = await parseDocx(saved);
    expect(reopened.comments?.some((c) => c.text === "Cần rà soát lại số liệu.")).toBe(true);
    expect(reopened.protection?.enforced).toBe(true);
    expect(reopened.protection?.edit).toBe("comments");
  });
});

describe("Phase 2C — Document Compare Engine", () => {
  it("detects Vietnamese text insertions and deletions via diffText", () => {
    const left = "Báo cáo tiến độ quý III";
    const right = "Báo cáo tiến độ quý IV năm 2026";
    const chunks = diffText(left, right);
    expect(
      chunks.some((c) => c.kind === "del" && c.left && left.slice(c.left[0], c.left[1]).includes("III"))
    ).toBe(true);
    expect(
      chunks.some((c) => c.kind === "ins" && c.right && right.slice(c.right[0], c.right[1]).includes("IV"))
    ).toBe(true);
  });

  it("compares two .docx binaries via docx-engine compareDocuments", async () => {
    const origBytes = await exportHtmlToDocxBytes("<p>Phiên bản đầu tiên của báo cáo.</p>");
    const revBytes = await exportHtmlToDocxBytes("<p>Phiên bản cập nhật của báo cáo năm 2026.</p>");
    const orig = await parseDocx(origBytes);
    const rev = await parseDocx(revBytes);
    const result = await compareDocuments(orig, rev, { author: "Kiểm duyệt viên" });

    expect(result.bytes.byteLength).toBeGreaterThan(1000);
    expect(result.summary.insertions + result.summary.deletions).toBeGreaterThan(0);
  });
});
