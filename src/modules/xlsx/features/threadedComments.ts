/// Offline threaded comments model + Excel `.xlsx` extractor.

import JSZip from "jszip";

export interface ThreadReply {
  readonly id: string;
  readonly author: string;
  readonly createdAt: string;
  readonly text: string;
}

export interface CellThread {
  readonly id: string;
  readonly sheetId: string;
  readonly cellRef: string;
  readonly author: string;
  readonly createdAt: string;
  readonly text: string;
  readonly resolved: boolean;
  readonly replies: readonly ThreadReply[];
}

export type ThreadFilter = "all" | "open" | "resolved";

const genId = (prefix: string) =>
  `${prefix}-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;

export function createThread(
  sheetId: string,
  cellRef: string,
  text: string,
  author = "Người dùng nội bộ"
): CellThread {
  return {
    id: genId("tc"),
    sheetId,
    cellRef: cellRef.toUpperCase(),
    author,
    createdAt: new Date().toISOString(),
    text: text.trim(),
    resolved: false,
    replies: [],
  };
}

export function addThreadReply(
  threads: readonly CellThread[],
  threadId: string,
  text: string,
  author = "Người dùng nội bộ"
): CellThread[] {
  const reply: ThreadReply = {
    id: genId("tr"),
    author,
    createdAt: new Date().toISOString(),
    text: text.trim(),
  };
  return threads.map((t) =>
    t.id === threadId ? { ...t, replies: [...t.replies, reply] } : t
  );
}

export function editThreadText(
  threads: readonly CellThread[],
  threadId: string,
  text: string,
  replyId?: string
): CellThread[] {
  const next = text.trim();
  return threads.map((t) => {
    if (t.id !== threadId) return t;
    if (!replyId) return { ...t, text: next };
    return {
      ...t,
      replies: t.replies.map((r) => (r.id === replyId ? { ...r, text: next } : r)),
    };
  });
}

export function toggleThreadResolved(
  threads: readonly CellThread[],
  threadId: string
): CellThread[] {
  return threads.map((t) =>
    t.id === threadId ? { ...t, resolved: !t.resolved } : t
  );
}

export function deleteThreadItem(
  threads: readonly CellThread[],
  threadId: string,
  replyId?: string
): CellThread[] {
  if (!replyId) return threads.filter((t) => t.id !== threadId);
  return threads.map((t) =>
    t.id === threadId
      ? { ...t, replies: t.replies.filter((r) => r.id !== replyId) }
      : t
  );
}

export function filterThreads(
  threads: readonly CellThread[],
  sheetId: string,
  filter: ThreadFilter
): CellThread[] {
  return threads.filter((t) => {
    if (t.sheetId !== sheetId) return false;
    if (filter === "open") return !t.resolved;
    if (filter === "resolved") return t.resolved;
    return true;
  });
}

function unescapeXml(s: string): string {
  return s
    .replaceAll("&amp;", "&")
    .replaceAll("&lt;", "<")
    .replaceAll("&gt;", ">")
    .replaceAll("&quot;", '"')
    .replaceAll("&apos;", "'");
}

/**
 * Extracts existing Excel threaded comments from `xl/threadedComments/*.xml`
 * when opening an `.xlsx` file. Returns `[]` cleanly when none exist.
 */
export async function extractThreadedCommentsFromXlsx(
  bytes: Uint8Array,
  defaultSheetId: string
): Promise<CellThread[]> {
  try {
    const zip = await JSZip.loadAsync(bytes);
    const persons = new Map<string, string>();

    const personFile = zip.file("xl/persons/person.xml");
    if (personFile) {
      const pXml = await personFile.async("string");
      const pRe = /<(?:\w+:)?person\b([^>]*?)\/?>/g;
      let pm: RegExpExecArray | null;
      while ((pm = pRe.exec(pXml)) !== null) {
        const attrs = pm[1] ?? "";
        const id = /id="([^"]*)"/.exec(attrs)?.[1];
        const displayName = /displayName="([^"]*)"/.exec(attrs)?.[1];
        if (id && displayName) persons.set(id, unescapeXml(displayName));
      }
    }

    const files = Object.keys(zip.files).filter((name) =>
      /^xl\/threadedComments\/threadedComment\d*\.xml$/i.test(name)
    );
    const out: CellThread[] = [];
    for (const name of files) {
      const xml = await zip.file(name)!.async("string");
      const tcRe = /<(?:\w+:)?threadedComment\b([^>]*?)>([\s\S]*?)<\/(?:\w+:)?threadedComment>/g;
      let m: RegExpExecArray | null;
      const parents = new Map<string, CellThread>();
      while ((m = tcRe.exec(xml)) !== null) {
        const attrs = m[1] ?? "";
        const body = m[2] ?? "";
        const id = /id="([^"]*)"/.exec(attrs)?.[1] ?? genId("tc");
        const ref = /ref="([^"]*)"/.exec(attrs)?.[1] ?? "A1";
        const dT = /dT="([^"]*)"/.exec(attrs)?.[1] ?? new Date().toISOString();
        const personId = /personId="([^"]*)"/.exec(attrs)?.[1];
        const parentId = /parentId="([^"]*)"/.exec(attrs)?.[1];
        const done = /done="1"/.test(attrs);
        const text = unescapeXml(
          /<(?:\w+:)?text\b[^>]*>([\s\S]*?)<\/(?:\w+:)?text>/.exec(body)?.[1] ?? ""
        ).trim();
        const author = (personId && persons.get(personId)) || "Excel User";
        if (parentId && parents.has(parentId)) {
          const parent = parents.get(parentId)!;
          parents.set(parentId, {
            ...parent,
            replies: [
              ...parent.replies,
              { id, author, createdAt: dT, text },
            ],
          });
        } else {
          parents.set(id, {
            id,
            sheetId: defaultSheetId,
            cellRef: ref,
            author,
            createdAt: dT,
            text,
            resolved: done,
            replies: [],
          });
        }
      }
      out.push(...parents.values());
    }
    return out;
  } catch {
    return [];
  }
}
