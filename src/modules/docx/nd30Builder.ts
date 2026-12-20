import {
  DEFAULT_ND30_MARGINS,
  type PageMarginsMm,
} from "@/modules/docx/types";

export type { PageMarginsMm };
export { DEFAULT_ND30_MARGINS };

export type Nd30TemplateKind =
  | "nd30-cong-van"
  | "nd30-to-trinh"
  | "nd30-quyet-dinh"
  | "nd30-bien-ban-hop"
  | "nd30-thong-bao"
  | "nd30-bao-cao"
  | "nd30-ban-kiem-diem";

export interface Nd30FormFields {
  governingOrg: string;
  issuingOrg: string;
  docNumber: string;
  location: string;
  dateStr: string;
  subject: string;
  recipient: string;
  recipientsList: string;
  signerTitle: string;
  signerName: string;
}

export interface MarginPreset {
  id: "nd30" | "nd30-15" | "normal" | "narrow";
  label: string;
  description: string;
  margins: PageMarginsMm;
}

export const PAGE_MARGIN_PRESETS: MarginPreset[] = [
  {
    id: "nd30",
    label: "Chuẩn NĐ 30/2020 (20/20/30/20)",
    description: "Trên 20 · Dưới 20 · Trái 30 · Phải 20 mm",
    margins: { top: 20, bottom: 20, left: 30, right: 20 },
  },
  {
    id: "nd30-15",
    label: "Chuẩn NĐ 30/2020 (20/20/30/15)",
    description: "Trên 20 · Dưới 20 · Trái 30 · Phải 15 mm",
    margins: { top: 20, bottom: 20, left: 30, right: 15 },
  },
  {
    id: "normal",
    label: "Bình thường",
    description: "Đều bốn lề 25 mm",
    margins: { top: 25, bottom: 25, left: 25, right: 25 },
  },
  {
    id: "narrow",
    label: "Lề hẹp",
    description: "Đều bốn lề 15 mm",
    margins: { top: 15, bottom: 15, left: 15, right: 15 },
  },
];

export const ND30_TEMPLATE_OPTIONS: Array<{
  kind: Nd30TemplateKind;
  label: string;
  shortDesc: string;
}> = [
  {
    kind: "nd30-cong-van",
    label: "Công văn hành chính",
    shortDesc: "Quốc hiệu, số ký hiệu, V/v, nơi nhận & chữ ký",
  },
  {
    kind: "nd30-to-trinh",
    label: "Tờ trình đề xuất",
    shortDesc: "Trình phê duyệt chủ trương, kế hoạch, kinh phí",
  },
  {
    kind: "nd30-quyet-dinh",
    label: "Quyết định nội bộ",
    shortDesc: "Ban hành quy chế, nhân sự hoặc phân công",
  },
  {
    kind: "nd30-bien-ban-hop",
    label: "Biên bản cuộc họp",
    shortDesc: "Thành phần, nội dung, kết luận & phân công",
  },
  {
    kind: "nd30-bao-cao",
    label: "Báo cáo tổng kết",
    shortDesc: "Bố cục báo cáo công tác chuẩn I, II, III",
  },
  {
    kind: "nd30-ban-kiem-diem",
    label: "Bản kiểm điểm cá nhân",
    shortDesc: "Tiêu đề Đảng bộ, Tab Stop căn thẳng, A→I→1→a)",
  },
  {
    kind: "nd30-thong-bao",
    label: "Thông báo nội bộ",
    shortDesc: "Thông báo lịch làm việc, quy định hoặc sự kiện",
  },
];

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function getTodayVietnameseDate(): string {
  const now = new Date();
  const dd = String(now.getDate()).padStart(2, "0");
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const yyyy = now.getFullYear();
  return `ngày ${dd} tháng ${mm} năm ${yyyy}`;
}

export function getDefaultNd30Fields(kind: Nd30TemplateKind): Nd30FormFields {
  const dateStr = getTodayVietnameseDate();
  const common = {
    governingOrg: "TÊN CƠ QUAN CHỦ QUẢN",
    issuingOrg: "TÊN CƠ QUAN, ĐƠN VỊ",
    location: "TP. Hồ Chí Minh",
    dateStr,
    recipientsList: "- Như trên;\n- Lưu: VT.",
    signerTitle: "GIÁM ĐỐC",
    signerName: "Nguyễn Văn A",
  };

  switch (kind) {
    case "nd30-cong-van":
      return {
        ...common,
        docNumber: ".../CV-VP",
        subject: "phối hợp triển khai kế hoạch công tác năm",
        recipient: "Các phòng ban, đơn vị trực thuộc",
      };
    case "nd30-to-trinh":
      return {
        ...common,
        docNumber: ".../TTr-VP",
        subject: "đề xuất phê duyệt kế hoạch mua sắm trang thiết bị",
        recipient: "Ban Giám đốc",
      };
    case "nd30-quyet-dinh":
      return {
        ...common,
        docNumber: ".../QĐ-VP",
        subject: "ban hành quy chế làm việc nội bộ",
        recipient: "Toàn thể cán bộ, nhân viên",
      };
    case "nd30-bien-ban-hop":
      return {
        ...common,
        docNumber: ".../BB-VP",
        subject: "cuộc họp giao ban định kỳ",
        recipient: "Các thành viên tham dự",
        signerTitle: "CHỦ TRÌ CUỘC HỌP",
      };
    case "nd30-bao-cao":
      return {
        ...common,
        docNumber: ".../BC-Đ1",
        subject: "kết quả thực hiện nhiệm vụ công tác năm",
        recipient: "Ban Lãnh đạo đơn vị",
      };
    case "nd30-ban-kiem-diem":
      return {
        ...common,
        governingOrg: "ĐẢNG BỘ PHÒNG KỸ THUẬT NGHIỆP VỤ",
        issuingOrg: "CHI BỘ 5",
        docNumber: "",
        subject: "BẢN KIỂM ĐIỂM CÁ NHÂN NĂM " + new Date().getFullYear(),
        recipient: "Chi bộ 5",
        signerTitle: "NGƯỜI TỰ KIỂM ĐIỂM",
        signerName: "Nguyễn Trung Hải",
        recipientsList: "- Chi bộ lưu hồ sơ;\n- Cá nhân lưu.",
      };
    case "nd30-thong-bao":
      return {
        ...common,
        docNumber: ".../TB-VP",
        subject: "lịch nghỉ lễ và phân công trực văn phòng",
        recipient: "Toàn thể cán bộ, nhân viên",
      };
  }
}

function shortDividerHtml(widthPx = 140): string {
  return `<div data-docx-shape="true" data-shape-type="line-short" data-width="${widthPx}" data-height="10" data-fill="transparent" data-stroke="#0F172A" data-stroke-width="1" data-align="center" data-offset-x="0" data-label=""></div>`;
}

export function buildNd30QuocHieuBlock(fields?: Partial<Nd30FormFields>): string {
  const gov = escapeHtml(fields?.governingOrg?.trim() || "TÊN CƠ QUAN CHỦ QUẢN");
  const org = escapeHtml(fields?.issuingOrg?.trim() || "TÊN CƠ QUAN, ĐƠN VỊ");
  const num = escapeHtml(fields?.docNumber?.trim() || ".../...");
  const loc = escapeHtml(fields?.location?.trim() || "TP. Hồ Chí Minh");
  const dateStr = escapeHtml(fields?.dateStr?.trim() || getTodayVietnameseDate());

  return `<table data-layout="nd30-header">
  <tbody>
    <tr>
      <td style="width: 39%">
        <p style="text-align: center"><span style="font-size: 12pt">${gov}</span></p>
        <p style="text-align: center"><strong><span style="font-size: 12pt">${org}</span></strong></p>
        ${shortDividerHtml(96)}
        <p style="text-align: center"><span style="font-size: 12pt">Số: ${num}</span></p>
      </td>
      <td style="width: 61%">
        <p style="text-align: center"><strong><span style="font-size: 12pt">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</span></strong></p>
        <p style="text-align: center"><strong><span style="font-size: 13pt">Độc lập - Tự do - Hạnh phúc</span></strong></p>
        ${shortDividerHtml(165)}
        <p style="text-align: center"><em><span style="font-size: 12pt">${loc}, ${dateStr}</span></em></p>
      </td>
    </tr>
  </tbody>
</table>`;
}

export function buildNd30DangBoBlock(fields?: Partial<Nd30FormFields>): string {
  const gov = escapeHtml(
    fields?.governingOrg?.trim() || "ĐẢNG BỘ PHÒNG KỸ THUẬT NGHIỆP VỤ"
  );
  const org = escapeHtml(fields?.issuingOrg?.trim() || "CHI BỘ 5");
  const loc = escapeHtml(fields?.location?.trim() || "TP. Hồ Chí Minh");
  const dateStr = escapeHtml(fields?.dateStr?.trim() || getTodayVietnameseDate());

  return `<table data-layout="nd30-header">
  <tbody>
    <tr>
      <td style="width: 44%">
        <p style="text-align: center"><span style="font-size: 12pt">${gov}</span></p>
        <p style="text-align: center"><strong><span style="font-size: 12pt">${org}</span></strong></p>
        ${shortDividerHtml(86)}
      </td>
      <td style="width: 56%">
        <p style="text-align: center"><strong><span style="font-size: 13pt">ĐẢNG CỘNG SẢN VIỆT NAM</span></strong></p>
        ${shortDividerHtml(158)}
        <p style="text-align: center"><em><span style="font-size: 12pt">${loc}, ${dateStr}</span></em></p>
      </td>
    </tr>
  </tbody>
</table>`;
}

export function buildNd30SignatureBlock(fields?: Partial<Nd30FormFields>): string {
  const recipientLines = (fields?.recipientsList || "- Như trên;\n- Lưu: VT.")
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)
    .map((line) => `<p><span style="font-size: 11pt">${escapeHtml(line)}</span></p>`)
    .join("\n        ");

  const signerTitle = escapeHtml(fields?.signerTitle?.trim() || "GIÁM ĐỐC");
  const signerName = escapeHtml(fields?.signerName?.trim() || "Nguyễn Văn A");

  return `<table data-layout="nd30-footer">
  <tbody>
    <tr>
      <td style="width: 48%">
        <p><strong><em><span style="font-size: 12pt">Nơi nhận:</span></em></strong></p>
        ${recipientLines}
      </td>
      <td style="width: 52%">
        <p style="text-align: center"><strong><span style="font-size: 13pt">${signerTitle}</span></strong></p>
        <p style="text-align: center"><em><span style="font-size: 11pt">(Ký, ghi rõ họ tên và đóng dấu)</span></em></p>
        <p><br></p>
        <p><br></p>
        <p style="text-align: center"><strong><span style="font-size: 13pt">${signerName}</span></strong></p>
      </td>
    </tr>
  </tbody>
</table>`;
}

export function buildNd30Html(
  kind: Nd30TemplateKind,
  fields: Nd30FormFields
): string {
  const subject = escapeHtml(fields.subject.trim() || "...");
  const recipient = escapeHtml(fields.recipient.trim() || "Ban Giám đốc");
  const header =
    kind === "nd30-ban-kiem-diem"
      ? buildNd30DangBoBlock(fields)
      : buildNd30QuocHieuBlock(fields);
  const footer = buildNd30SignatureBlock(fields);

  switch (kind) {
    case "nd30-cong-van":
      return `${header}
<p><span style="font-size: 12pt">V/v ${subject}</span></p>
<p><br></p>
<p style="text-align: center"><strong>Kính gửi:</strong> ${recipient}.</p>
<p><br></p>
<p style="text-align: justify; text-indent: 36pt">Thực hiện kế hoạch công tác đã được phê duyệt, đơn vị kính đề nghị Quý cơ quan/phòng ban phối hợp triển khai các nội dung sau:</p>
<ol>
  <li><p style="text-align: justify">Nội dung thứ nhất: ...</p></li>
  <li><p style="text-align: justify">Nội dung thứ hai: ...</p></li>
</ol>
<p style="text-align: justify; text-indent: 36pt">Đề nghị Quý cơ quan/phòng ban quan tâm phối hợp thực hiện và phản hồi kết quả trước ngày .../.../20...</p>
<p style="text-align: justify; text-indent: 36pt">Trân trọng./.</p>
<p><br></p>
${footer}`;

    case "nd30-to-trinh":
      return `${header}
<p style="text-align: center"><strong><span style="font-size: 14pt">TỜ TRÌNH</span></strong></p>
<p style="text-align: center"><strong>V/v ${subject}</strong></p>
<p><br></p>
<p style="text-align: center"><strong>Kính gửi:</strong> ${recipient}.</p>
<p><br></p>
<p><strong>I. CĂN CỨ ĐỀ XUẤT</strong></p>
<ul>
  <li><p style="text-align: justify">Căn cứ chức năng, nhiệm vụ của đơn vị;</p></li>
  <li><p style="text-align: justify">Căn cứ nhu cầu thực tế triển khai công việc.</p></li>
</ul>
<p><strong>II. NỘI DUNG ĐỀ XUẤT</strong></p>
<p style="text-align: justify; text-indent: 36pt">Trình bày chi tiết nội dung, tiến độ thực hiện và dự toán kinh phí (nếu có).</p>
<p><strong>III. KIẾN NGHỊ</strong></p>
<p style="text-align: justify; text-indent: 36pt">Kính trình ${recipient} xem xét, phê duyệt để đơn vị tổ chức triển khai thực hiện./.</p>
<p><br></p>
${footer}`;

    case "nd30-quyet-dinh":
      return `${header}
<p style="text-align: center"><strong><span style="font-size: 14pt">QUYẾT ĐỊNH</span></strong></p>
<p style="text-align: center"><strong>Về việc ${subject}</strong></p>
${shortDividerHtml(110)}
<p style="text-align: center"><strong>${escapeHtml(fields.signerTitle.trim() || "GIÁM ĐỐC")}</strong></p>
<p><br></p>
<p style="text-align: justify; text-indent: 36pt"><em>Căn cứ điều lệ tổ chức và hoạt động của cơ quan, đơn vị;</em></p>
<p style="text-align: justify; text-indent: 36pt"><em>Xét đề nghị của Trưởng phòng Hành chính - Tổng hợp,</em></p>
<p style="text-align: center"><strong>QUYẾT ĐỊNH:</strong></p>
<p style="text-align: justify; text-indent: 36pt"><strong>Điều 1.</strong> Nội dung quyết định về việc ${subject}.</p>
<p style="text-align: justify; text-indent: 36pt"><strong>Điều 2.</strong> Trách nhiệm thi hành của các phòng ban, đơn vị và cá nhân có liên quan.</p>
<p style="text-align: justify; text-indent: 36pt"><strong>Điều 3.</strong> Quyết định này có hiệu lực kể từ ngày ký. ${recipient} chịu trách nhiệm thi hành Quyết định này./.</p>
<p><br></p>
${footer}`;

    case "nd30-bien-ban-hop":
      return `${header}
<p style="text-align: center"><strong><span style="font-size: 14pt">BIÊN BẢN CUỘC HỌP</span></strong></p>
<p style="text-align: center"><strong>V/v ${subject}</strong></p>
<p><br></p>
<p><strong>1. Thời gian, địa điểm:</strong></p>
<ul>
  <li><p>Thời gian: ... giờ ..., ${escapeHtml(fields.dateStr.trim() || getTodayVietnameseDate())}</p></li>
  <li><p>Địa điểm: Phòng họp ...</p></li>
</ul>
<p><strong>2. Thành phần tham dự:</strong></p>
<ul>
  <li><p>Chủ trì: ...</p></li>
  <li><p>Thư ký: ...</p></li>
  <li><p>Thành viên: ${recipient}</p></li>
</ul>
<p><strong>3. Nội dung thảo luận:</strong></p>
<p style="text-align: justify; text-indent: 36pt">Ghi nhận các ý kiến phát biểu, đề xuất và giải pháp của các thành viên tham dự cuộc họp.</p>
<p><strong>4. Kết luận và phân công thực hiện:</strong></p>
<table>
  <tbody>
    <tr>
      <th><p><strong>STT</strong></p></th>
      <th><p><strong>Nội dung công việc</strong></p></th>
      <th><p><strong>Người phụ trách</strong></p></th>
      <th><p><strong>Hạn hoàn thành</strong></p></th>
    </tr>
    <tr>
      <td><p>1</p></td>
      <td><p>...</p></td>
      <td><p>...</p></td>
      <td><p>.../.../20...</p></td>
    </tr>
  </tbody>
</table>
<p style="text-align: justify; text-indent: 36pt">Cuộc họp kết thúc vào lúc ... giờ ... cùng ngày./.</p>
<p><br></p>
${footer}`;

    case "nd30-bao-cao":
      return `${header}
<p style="text-align: center"><strong><span style="font-size: 14pt">BÁO CÁO</span></strong></p>
<p style="text-align: center"><strong>${subject}</strong></p>
${shortDividerHtml(110)}
<p style="text-align: justify; text-indent: 36pt">Kính gửi: ${recipient}.</p>
<p><strong>I. ĐẶC ĐIỂM TÌNH HÌNH</strong></p>
<p style="text-align: justify; text-indent: 36pt">Trình bày bối cảnh, thuận lợi và khó khăn trong quá trình triển khai nhiệm vụ được giao.</p>
<p><strong>II. KẾT QUẢ THỰC HIỆN</strong></p>
<p style="text-align: justify; text-indent: 36pt">1. Công tác chuyên môn: ...</p>
<p style="text-align: justify; text-indent: 36pt">2. Công tác phối hợp nội bộ và chuyển đổi số: ...</p>
<p><strong>III. PHƯƠNG HƯỚNG, KIẾN NGHỊ</strong></p>
<p style="text-align: justify; text-indent: 36pt">Đề xuất các giải pháp trọng tâm và kiến nghị lãnh đạo đơn vị xem xét chỉ đạo./.</p>
<p><br></p>
${footer}`;

    case "nd30-ban-kiem-diem":
      return `${header}
<p style="text-align: center"><strong><span style="font-size: 14pt">${subject}</span></strong></p>
<p style="text-align: center"><em><span style="font-size: 12pt">(Dùng cho cán bộ, chiến sĩ, đảng viên kiểm điểm, đánh giá, xếp loại cuối năm)</span></em></p>
<p><br></p>
<p data-tab-stops='[{"posCm":9.5,"align":"left","leader":"dot"}]'>Họ và tên: <strong>${escapeHtml(fields.signerName || "Nguyễn Văn A")}</strong><span data-tab-stop="true" data-leader="dot" data-pos-cm="9.5" class="vn-tab-stop vn-tab-leader-dot" style="min-width: 3.2cm">\t</span>Ngày sinh: 13/01/2000</p>
<p>Quê quán: Xã Thiên Nhẫn, tỉnh Nghệ An</p>
<p data-tab-stops='[{"posCm":9.5,"align":"left","leader":"dot"}]'>Cấp bậc: Thiếu úy<span data-tab-stop="true" data-leader="dot" data-pos-cm="9.5" class="vn-tab-stop vn-tab-leader-dot" style="min-width: 3.2cm">\t</span>Hệ số lương: 4.2</p>
<p>Chi bộ: ${escapeHtml(fields.issuingOrg || "Chi bộ 5")}</p>
<p>Đơn vị công tác: ${escapeHtml(fields.governingOrg || "Phòng Kỹ thuật nghiệp vụ")}</p>
<p>Chức vụ đoàn thể: Đoàn viên</p>
<p><br></p>
<p><strong>A. NỘI DUNG KIỂM ĐIỂM</strong></p>
<p><strong>I. Ưu điểm, kết quả đạt được</strong></p>
<p style="text-align: justify; text-indent: 36pt"><strong>1. Về tư tưởng chính trị; phẩm chất đạo đức, lối sống; ý thức tổ chức kỷ luật</strong></p>
<p style="text-align: justify; text-indent: 36pt">a) Luôn giữ vững bản lĩnh chính trị, chấp hành nghiêm chủ trương, đường lối của Đảng, chính sách pháp luật của Nhà nước và điều lệnh nội bộ.</p>
<p style="text-align: justify; text-indent: 36pt">b) Giữ gìn phẩm chất đạo đức trong sáng, lối sống giản dị, trung thực, đoàn kết với đồng chí, đồng đội.</p>
<p style="text-align: justify; text-indent: 36pt"><strong>2. Về thực hiện chức trách, nhiệm vụ được giao</strong></p>
<p style="text-align: justify; text-indent: 36pt">Hoàn thành tốt các chỉ tiêu công tác chuyên môn, chủ động tham mưu và ứng dụng chuyển đổi số trong quản lý hồ sơ nghiệp vụ.</p>
<p><strong>II. Hạn chế, khuyết điểm và nguyên nhân</strong></p>
<p style="text-align: justify; text-indent: 36pt">1. Hạn chế, khuyết điểm: Đôi lúc sắp xếp tiến độ công việc phát sinh còn chưa thật sự khoa học.</p>
<p style="text-align: justify; text-indent: 36pt">2. Nguyên nhân: Khối lượng nhiệm vụ chuyên môn tăng cao trong các đợt cao điểm.</p>
<p><strong>III. Phương hướng, biện pháp khắc phục hạn chế, khuyết điểm</strong></p>
<p style="text-align: justify; text-indent: 36pt">Xây dựng kế hoạch làm việc tuần/tháng chi tiết, chủ động tự học nâng cao trình độ nghiệp vụ và kỹ năng công nghệ thông tin.</p>
<p><strong>B. TỰ ĐÁNH GIÁ, XẾP LOẠI CHẤT LƯỢNG</strong></p>
<p style="text-indent: 36pt">Hoàn thành tốt nhiệm vụ.</p>
<p><br></p>
${footer}`;

    case "nd30-thong-bao":
      return `${header}
<p style="text-align: center"><strong><span style="font-size: 14pt">THÔNG BÁO</span></strong></p>
<p style="text-align: center"><strong>Về việc ${subject}</strong></p>
${shortDividerHtml(110)}
<p><br></p>
<p style="text-align: justify; text-indent: 36pt">Kính gửi: ${recipient}.</p>
<p style="text-align: justify; text-indent: 36pt">Đơn vị xin thông báo nội dung chi tiết như sau:</p>
<ol>
  <li><p style="text-align: justify">Thời gian áp dụng: ...</p></li>
  <li><p style="text-align: justify">Nội dung thực hiện: ...</p></li>
  <li><p style="text-align: justify">Đầu mối liên hệ hỗ trợ: ...</p></li>
</ol>
<p style="text-align: justify; text-indent: 36pt">Đề nghị các phòng ban, cá nhân nghiêm túc triển khai thực hiện./.</p>
<p><br></p>
${footer}`;
  }
}

export function isNd30TemplateKind(id?: string): id is Nd30TemplateKind {
  return (
    id === "nd30-cong-van" ||
    id === "nd30-to-trinh" ||
    id === "nd30-quyet-dinh" ||
    id === "nd30-bien-ban-hop" ||
    id === "nd30-thong-bao" ||
    id === "nd30-bao-cao" ||
    id === "nd30-ban-kiem-diem"
  );
}

export function getStarterHtmlForTemplateId(templateId?: string): string {
  if (isNd30TemplateKind(templateId)) {
    return buildNd30Html(templateId, getDefaultNd30Fields(templateId));
  }
  return "<p></p>";
}
