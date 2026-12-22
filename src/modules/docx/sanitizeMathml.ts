import DOMPurify from "dompurify";

const elements = [
  "math", "mrow", "mi", "mn", "mo", "mtext", "mfrac", "msqrt", "mroot",
  "msub", "msup", "msubsup", "munder", "mover", "munderover", "mtable",
  "mtr", "mtd", "mspace", "mstyle", "mfenced", "menclose", "mpadded",
  "mphantom", "semantics",
];

const attributes = [
  "display", "mathvariant", "mathsize", "mathcolor", "fence", "separators",
  "stretchy", "lspace", "rspace", "linethickness", "columnalign", "rowalign",
];

export function sanitizeMathml(html: string): string {
  if (!html || !DOMPurify.isSupported) return "";
  const fragment = DOMPurify.sanitize(html, {
    ALLOWED_TAGS: elements,
    ALLOWED_ATTR: attributes,
    ALLOW_DATA_ATTR: false,
    ALLOW_ARIA_ATTR: false,
    ADD_FORBID_CONTENTS: ["a", "annotation-xml", "embed", "object"],
    RETURN_DOM_FRAGMENT: true,
  });
  if (!fragment) return "";
  // HTML parsing can move malformed content outside the MathML root.
  return Array.from(fragment.children)
    .filter((el) => el.localName === "math" && el.namespaceURI === "http://www.w3.org/1998/Math/MathML")
    .map((el) => el.outerHTML)
    .join("");
}
