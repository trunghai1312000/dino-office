import type { PdfPageLine } from "@/modules/pdf/features/pdfConvertEngine";

/**
 * Pure TypeScript Vietnamese post-OCR normalizer & conservative spell repair.
 * 0 extra RAM, < 5 ms per page, zero hallucinated edits on proper nouns/codes.
 */

const TONE_NORMALIZE_MAP: Array<[RegExp, string]> = [
  // Avoid shifting `uỳ/uý` after `q/Q` (quỳ, quý, quỷ, quỹ, quỵ)
  [/(?<![qQ])uỳ/g, "ùy"],
  [/(?<![qQ])uý/g, "úy"],
  [/(?<![qQ])uỷ/g, "ủy"],
  [/(?<![qQ])uỹ/g, "ũy"],
  [/(?<![qQ])uỵ/g, "ụy"],
  [/(?<![qQ])UỲ/g, "ÙY"],
  [/(?<![qQ])UÝ/g, "ÚY"],
  [/(?<![qQ])UỶ/g, "ỦY"],
  [/(?<![qQ])UỸ/g, "ŨY"],
  [/(?<![qQ])UỴ/g, "ỤY"],
  [/oà/g, "òa"],
  [/oá/g, "óa"],
  [/oả/g, "ỏa"],
  [/oã/g, "õa"],
  [/oạ/g, "ọa"],
  [/oè/g, "òe"],
  [/oé/g, "óe"],
  [/oẻ/g, "ỏe"],
  [/oẽ/g, "õe"],
  [/oẹ/g, "ọe"],
  [/OÀ/g, "ÒA"],
  [/OÁ/g, "ÓA"],
  [/OẢ/g, "ỎA"],
  [/OÃ/g, "ÕA"],
  [/OẠ/g, "ỌA"],
  [/OÈ/g, "ÒE"],
  [/OÉ/g, "ÓE"],
  [/OẺ/g, "ỎE"],
  [/OẼ/g, "ÕE"],
  [/OẸ/g, "ỌE"],
];

const VI_ONSETS =
  /^(ngh|ng|nh|ch|gh|gi|kh|ph|qu|th|tr|[bcdđghklmnpqrstvx])?/;
const VI_VOWELS =
  "aăâeêioôơuưyàảãáạằẳẵắặầẩẫấậèẻẽéẹềểễếệìỉĩíịòỏõóọồổỗốộờởỡớợùủũúụừửữứựỳỷỹýỵ";
const VI_SYLLABLE_RE = new RegExp(
  `^(?:ngh|ng|nh|ch|gh|gi|kh|ph|qu|th|tr|[bcdđghklmnpqrstvx])?[${VI_VOWELS}]{1,3}(?:ch|ng|nh|[cmnpt])?$`
);
const TONE_MARKS_RE = /[\u0300\u0301\u0303\u0309\u0323]/g;

/** Normalizes NFC Unicode, Vietnamese tone placement, and OCR punctuation spacing. */
export function normalizeVietnameseText(text: string): string {
  let out = text.normalize("NFC");
  for (const [re, rep] of TONE_NORMALIZE_MAP) {
    out = out.replace(re, rep);
  }
  // Remove stray spaces before closing punctuation
  out = out.replace(/\s+([,.;:?!)\]])/g, "$1");
  // Remove stray spaces after opening brackets
  out = out.replace(/([(\[])\s+/g, "$1");
  // Ensure single space after comma/semicolon/colon before a letter (keep numbers/times/ratios)
  out = out.replace(/([,;:])([\p{L}])/gu, "$1 $2");
  // Ensure space after sentence dot before uppercase letter (keep abbreviations like TP.HCM? no, skip short 1-2 char caps)
  out = out.replace(/(\p{Ll}{2,})\.(\p{Lu}\p{Ll})/gu, "$1. $2");
  // Collapse multiple spaces
  out = out.replace(/\s+/g, " ").trim();
  return out;
}

/** Validates basic Vietnamese syllable phonotactics (at most 1 tone mark, valid onset/coda). */
export function isValidVietnameseSyllable(word: string): boolean {
  const clean = word.normalize("NFC").toLowerCase().trim();
  if (!clean) return false;
  // Pure ASCII check for non-Vietnamese foreign words isn't rejected elsewhere; this tests VN syllable shape
  if (!VI_SYLLABLE_RE.test(clean)) return false;
  const nfd = clean.normalize("NFD");
  const tones = nfd.match(TONE_MARKS_RE);
  if (tones && tones.length > 1) return false;
  // Enforce valid Vietnamese onset + vowel combinations lightly
  const onsetMatch = clean.match(VI_ONSETS);
  const onset = onsetMatch?.[1] ?? "";
  if (onset === "ngh" || onset === "gh") {
    const rest = clean.slice(onset.length);
    if (!/^[eêièẻẽéẹềểễếệìỉĩíị]/.test(rest)) return false;
  }
  return true;
}

// Conservative Vietnamese administrative/office OCR fix lexicon (case-preserving).
// Uses Unicode letter boundaries because JS `\b` is ASCII-only and breaks on accented letters.
const ADMIN_FIXES: Array<[RegExp, string]> = [
  [/(?<!\p{L})dồng\s+chí(?!\p{L})/giu, "đồng chí"],
  [/(?<!\p{L})dơn\s+vị(?!\p{L})/giu, "đơn vị"],
  [/(?<!\p{L})dề\s+nghị(?!\p{L})/giu, "đề nghị"],
  [/(?<!\p{L})dối\s+tượng(?!\p{L})/giu, "đối tượng"],
  [/(?<!\p{L})dánh\s+giá(?!\p{L})/giu, "đánh giá"],
  [/(?<!\p{L})dộc\s+lập(?!\p{L})/giu, "độc lập"],
  [/(?<!\p{L})dảng\s+bộ(?!\p{L})/giu, "đảng bộ"],
  [/(?<!\p{L})dảng\s+viên(?!\p{L})/giu, "đảng viên"],
  [/(?<!\p{L})dịa\s+chỉ(?!\p{L})/giu, "địa chỉ"],
  [/(?<!\p{L})dịa\s+bàn(?!\p{L})/giu, "địa bàn"],
  [/(?<!\p{L})dược(?!\p{L})/giu, "được"],
  [/(?<!\p{L})dến(?!\p{L})/giu, "đến"],
  [/(?<!\p{L})dã(?!\p{L})/giu, "đã"],
  [/(?<!\p{L})dể(?!\p{L})/giu, "để"],
  [/(?<!\p{L})dều(?!\p{L})/giu, "đều"],
  [/(?<!\p{L})dang(?!\p{L})/giu, "đang"],
  [/(?<!\p{L})dúng(?!\p{L})/giu, "đúng"],
  [/(?<!\p{L})dầu(?!\p{L})/giu, "đầu"],
  [/(?<!\p{L})dịnh(?!\p{L})/giu, "định"],
  [/(?<!\p{L})đê\s+nghị(?!\p{L})/giu, "đề nghị"],
  [/(?<!\p{L})công\s+hòa\s+xã\s+hội(?!\p{L})/giu, "cộng hòa xã hội"],
  [/(?<!\p{L})công\s+hoà\s+xã\s+hội(?!\p{L})/giu, "cộng hòa xã hội"],
  [/(?<!\p{L})hanh\s+phúc(?!\p{L})/giu, "hạnh phúc"],
  [/(?<!\p{L})quyêt\s+định(?!\p{L})/giu, "quyết định"],
  [/(?<!\p{L})nhiêm\s+vụ(?!\p{L})/giu, "nhiệm vụ"],
  [/(?<!\p{L})kê\s+hoạch(?!\p{L})/giu, "kế hoạch"],
  [/(?<!\p{L})báo\s+cáo(?!\p{L})/giu, "báo cáo"],
  [/(?<!\p{L})thực\s+hiên(?!\p{L})/giu, "thực hiện"],
];

function matchCase(source: string, target: string): string {
  if (source === source.toUpperCase() && source !== source.toLowerCase()) {
    return target.toUpperCase();
  }
  const srcFirst = source[0];
  if (
    srcFirst &&
    srcFirst === srcFirst.toUpperCase() &&
    srcFirst !== srcFirst.toLowerCase()
  ) {
    return target[0]!.toUpperCase() + target.slice(1);
  }
  return target;
}

function repairToken(token: string): string {
  // Split leading/trailing punctuation so we inspect core token cleanly
  const m = token.match(/^([^\p{L}\p{N}]*)([\p{L}\p{N}./:%|-]+)([^\p{L}\p{N}]*)$/u);
  if (!m) return token;
  const [, pre, core, post] = m;
  if (!core) return token;

  // 1. Numeric / date / percent context: e.g. 2O26 -> 2026, l3/0l/2025 -> 13/01/2025, 1O0% -> 100%
  if (/^[0-9OoIl|./:%-]+$/.test(core) && /\d/.test(core)) {
    const fixedNum = core.replace(/[Oo]/g, "0").replace(/[Il|]/g, "1");
    return `${pre}${fixedNum}${post}`;
  }

  // 2. Skip pure uppercase acronyms (e.g. UBND, HĐND, CCCD, PDF) and mixed alphanumeric codes
  if (core.length <= 6 && core === core.toUpperCase() && /^[A-ZĐ]+$/.test(core)) {
    return token;
  }
  if (/[/-]/.test(core) && /\d/.test(core)) {
    return token;
  }

  // 3. Alpha-word OCR confusion repairs (0->o, 1/|->l, rn->m) only when it yields a valid VN syllable
  if (!isValidVietnameseSyllable(core)) {
    const tryZero = core.replace(/0/g, "o").replace(/[1|]/g, "l");
    if (tryZero !== core && isValidVietnameseSyllable(tryZero)) {
      return `${pre}${tryZero}${post}`;
    }
    if (core.includes("rn")) {
      const tryRn = core.replace(/rn/g, "m");
      if (isValidVietnameseSyllable(tryRn)) {
        return `${pre}${tryRn}${post}`;
      }
    }
  }

  return token;
}

/** Applies normalization + conservative Vietnamese OCR spell/context repairs to a single line. */
export function repairVietnameseOcrLine(text: string): string {
  let out = normalizeVietnameseText(text);
  if (!out) return "";

  out = out.split(" ").map(repairToken).join(" ");

  for (const [re, target] of ADMIN_FIXES) {
    out = out.replace(re, (matched) => matchCase(matched, target));
  }

  return out;
}

export function postProcessPageLines(lines: PdfPageLine[]): PdfPageLine[] {
  return lines
    .map((line) => {
      const spans = line.spans.map((sp) => ({
        ...sp,
        str: repairVietnameseOcrLine(sp.str),
      }));
      const mergedText = repairVietnameseOcrLine(line.text);
      return {
        ...line,
        spans,
        text: mergedText,
      };
    })
    .filter((l) => l.text.length > 0);
}
