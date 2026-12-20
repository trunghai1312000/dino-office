import type { DocumentTemplate } from "@/types";

export const BUILTIN_TEMPLATES: DocumentTemplate[] = [
  {
    id: "nd30-cong-van",
    title: "Công văn hành chính",
    description:
      "Mẫu công văn chuẩn Quốc hiệu, Tiêu ngữ, Số/Ký hiệu, Nơi nhận và khối chữ ký.",
    moduleType: "docx",
    category: "Hành chính - NĐ30",
    standardBadge: "Chuẩn NĐ 30/2020/NĐ-CP",
    previewSnippet:
      "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc\n\nSố: .../CV-...\nV/v: ...",
    isBuiltin: true,
  },
  {
    id: "nd30-to-trinh",
    title: "Tờ trình đề xuất",
    description:
      "Bố cục chuẩn trình lãnh đạo phê duyệt chủ trương, kế hoạch hoặc kinh phí.",
    moduleType: "docx",
    category: "Hành chính - NĐ30",
    standardBadge: "Chuẩn NĐ 30/2020/NĐ-CP",
    previewSnippet:
      "TỜ TRÌNH\nV/v đề xuất ...\n\nKính gửi: Ban Giám đốc\nI. Căn cứ pháp lý\nII. Nội dung đề xuất",
    isBuiltin: true,
  },
  {
    id: "nd30-quyet-dinh",
    title: "Quyết định nội bộ",
    description:
      "Mẫu quyết định ban hành quy chế, nhân sự hoặc thành lập tổ công tác.",
    moduleType: "docx",
    category: "Hành chính - NĐ30",
    standardBadge: "Chuẩn NĐ 30/2020/NĐ-CP",
    previewSnippet:
      "QUYẾT ĐỊNH\nVề việc ...\n\nĐiều 1. ...\nĐiều 2. ...\nĐiều 3. Hiệu lực thi hành",
    isBuiltin: true,
  },
  {
    id: "nd30-bien-ban-hop",
    title: "Biên bản cuộc họp",
    description:
      "Ghi nhận thành phần tham dự, nội dung thảo luận, kết luận và phân công.",
    moduleType: "docx",
    category: "Văn bản nội bộ",
    standardBadge: "Chuẩn nội bộ",
    previewSnippet:
      "BIÊN BẢN HỌP\nThời gian: ... giờ ... ngày ...\nĐịa điểm: ...\nChủ trì: ...\nThư ký: ...",
    isBuiltin: true,
  },
  {
    id: "nd30-ban-kiem-diem",
    title: "Bản kiểm điểm cá nhân",
    description:
      "Mẫu kiểm điểm chuẩn Đảng bộ/Chi bộ không viền, Tab Stop căn thẳng và phân cấp A→I→1→a).",
    moduleType: "docx",
    category: "Hành chính - NĐ30",
    standardBadge: "Mẫu Đảng / NĐ30",
    previewSnippet:
      "ĐẢNG BỘ ...\nCHI BỘ ...\nĐẢNG CỘNG SẢN VIỆT NAM\nBẢN KIỂM ĐIỂM CÁ NHÂN",
    isBuiltin: true,
  },
  {
    id: "nd30-bao-cao",
    title: "Báo cáo tổng kết",
    description:
      "Mẫu báo cáo kết quả thực hiện nhiệm vụ công tác với mục I, II, III rõ ràng.",
    moduleType: "docx",
    category: "Hành chính - NĐ30",
    standardBadge: "Chuẩn NĐ 30/2020/NĐ-CP",
    previewSnippet:
      "BÁO CÁO\nKết quả thực hiện ...\nI. Đặc điểm tình hình\nII. Kết quả thực hiện",
    isBuiltin: true,
  },
  {
    id: "xlsx-du-toan",
    title: "Bảng dự toán kinh phí",
    description:
      "Mẫu bảng tính dự toán hạng mục, đơn giá, số lượng và tổng cộng tự động.",
    moduleType: "xlsx",
    category: "Bảng tính",
    standardBadge: "Mẫu Excel nội bộ",
    previewSnippet:
      "STT | Nội dung chi | ĐVT | Số lượng | Đơn giá | Thành tiền | Ghi chú",
    isBuiltin: true,
  },
];

export const DEFAULT_APP_SETTINGS = {
  defaultSaveDir: "",
  autoSaveEnabled: true,
  autoSaveIntervalMinutes: 3,
  createBackupBeforeOverwrite: true,
  compactSidebarByDefault: false,
};

export function findTemplateById(id?: string): DocumentTemplate | undefined {
  if (!id) return undefined;
  return BUILTIN_TEMPLATES.find((t) => t.id === id);
}
