import JSZip from "jszip";

export interface OutlineItem {
  id: string;
  level: number; // 1..6
  text: string;
  normalized: string;
  paraIndex: number;
}

export interface CommentItem {
  id: string;
  author: string;
  initials: string;
  date: string;
  text: string;
  anchorText: string;
  done: boolean;
  parentId?: string;
}

export interface RevisionItem {
  id: string;
  type: "ins" | "del";
  author: string;
  date: string;
  text: string;
  context: string;
  domIndex: number; // index among all ins or del elements in document order
}

export interface DocMeta {
  title: string;
  author: string;
  lastModifiedBy: string;
  modified: string;
  cjkChars: number;
  latinWords: number;
  totalWordsApprox: number;
  paragraphs: number;
  tables: number;
  images: number;
  footnotes: number;
}

export interface DocAnalysis {
  outline: OutlineItem[];
  comments: CommentItem[];
  revisions: RevisionItem[];
  meta: DocMeta;
}

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

function localName(node: Node): string {
  const el = node as Element;
  return el.localName || (el.nodeName ? el.nodeName.replace(/^.*:/, "") : "");
}

function getAttr(el: Element, name: string): string {
  return (
    el.getAttributeNS(W_NS, name) ||
    el.getAttribute(`w:${name}`) ||
    el.getAttribute(name) ||
    ""
  );
}

function getDirectChildren(parent: Element, name: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const n = parent.childNodes[i];
    if (n.nodeType === 1 && localName(n) === name) {
      out.push(n as Element);
    }
  }
  return out;
}

function getFirstDirectChild(parent: Element, name: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const n = parent.childNodes[i];
    if (n.nodeType === 1 && localName(n) === name) {
      return n as Element;
    }
  }
  return null;
}

function extractText(el: Element, includeDeleted = false): string {
  let out = "";
  const walk = (node: Node) => {
    if (node.nodeType !== 1) return;
    const elem = node as Element;
    const ln = localName(elem);
    if (ln === "del" && !includeDeleted) return;
    if (ln === "t" || (includeDeleted && ln === "delText")) {
      out += elem.textContent || "";
      return;
    }
    if (ln === "tab") {
      out += " ";
      return;
    }
    if (ln === "br" || ln === "cr") {
      out += "\n";
      return;
    }
    for (let i = 0; i < elem.childNodes.length; i++) {
      walk(elem.childNodes[i]);
    }
  };
  walk(el);
  return out;
}

export function normalizeText(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function detectHeadingLevelFromName(name: string): number | null {
  const s = name.trim().toLowerCase();
  if (!s) return null;
  if (s === "title" || s === "标题") return 1;
  const m =
    s.match(/^heading\s*([1-6])$/) ||
    s.match(/^heading([1-6])$/) ||
    s.match(/^h([1-6])$/) ||
    s.match(/^标题\s*([1-6])$/) ||
    s.match(/^toc\s*heading$/);
  if (m) {
    return m[1] ? parseInt(m[1], 10) : 1;
  }
  return null;
}

function formatIsoDate(raw: string): string {
  if (!raw) return "";
  const d = new Date(raw);
  if (Number.isNaN(d.getTime())) return raw.slice(0, 16);
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  const hh = String(d.getHours()).padStart(2, "0");
  const mi = String(d.getMinutes()).padStart(2, "0");
  return `${yyyy}-${mm}-${dd} ${hh}:${mi}`;
}

export async function analyzeDocx(buffer: ArrayBuffer): Promise<DocAnalysis> {
  const empty: DocAnalysis = {
    outline: [],
    comments: [],
    revisions: [],
    meta: {
      title: "",
      author: "",
      lastModifiedBy: "",
      modified: "",
      cjkChars: 0,
      latinWords: 0,
      totalWordsApprox: 0,
      paragraphs: 0,
      tables: 0,
      images: 0,
      footnotes: 0,
    },
  };

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch {
    return empty;
  }

  const parser = new DOMParser();
  const readXml = async (entryPath: string): Promise<Document | null> => {
    const f = zip.file(entryPath);
    if (!f) return null;
    try {
      const txt = await f.async("string");
      const doc = parser.parseFromString(txt, "application/xml");
      if (doc.querySelector("parsererror")) return null;
      return doc;
    } catch {
      return null;
    }
  };

  // Count media images
  let images = 0;
  zip.forEach((relPath, file) => {
    if (!file.dir && /^word\/media\//i.test(relPath)) {
      images++;
    }
  });

  // 1. Parse docProps/core.xml
  const coreDoc = await readXml("docProps/core.xml");
  let title = "";
  let author = "";
  let lastModifiedBy = "";
  let modified = "";
  if (coreDoc) {
    const findTag = (tag: string) => {
      const els = coreDoc.getElementsByTagName("*");
      for (let i = 0; i < els.length; i++) {
        if (localName(els[i]) === tag) {
          return (els[i].textContent || "").trim();
        }
      }
      return "";
    };
    title = findTag("title");
    author = findTag("creator");
    lastModifiedBy = findTag("lastModifiedBy");
    modified = formatIsoDate(findTag("modified"));
  }

  // 2. Parse word/styles.xml to resolve styleId -> heading level
  const styleHeadingMap = new Map<string, number>();
  const stylesDoc = await readXml("word/styles.xml");
  if (stylesDoc) {
    const allEls = stylesDoc.getElementsByTagName("*");
    for (let i = 0; i < allEls.length; i++) {
      const el = allEls[i];
      if (localName(el) !== "style") continue;
      const styleId = getAttr(el, "styleId");
      if (!styleId) continue;

      let lvl = detectHeadingLevelFromName(styleId);
      const nameEl = getFirstDirectChild(el, "name");
      if (!lvl && nameEl) {
        lvl = detectHeadingLevelFromName(getAttr(nameEl, "val"));
      }
      const pPr = getFirstDirectChild(el, "pPr");
      if (!lvl && pPr) {
        const outlineLvlEl = getFirstDirectChild(pPr, "outlineLvl");
        if (outlineLvlEl) {
          const val = parseInt(getAttr(outlineLvlEl, "val"), 10);
          if (!Number.isNaN(val) && val >= 0 && val <= 5) {
            lvl = val + 1;
          }
        }
      }
      if (lvl) {
        styleHeadingMap.set(styleId, lvl);
      }
    }
  }

  // 3. Parse footnotes count
  let footnotes = 0;
  const fnDoc = await readXml("word/footnotes.xml");
  if (fnDoc) {
    const all = fnDoc.getElementsByTagName("*");
    for (let i = 0; i < all.length; i++) {
      if (localName(all[i]) === "footnote") {
        const type = getAttr(all[i], "type");
        if (type !== "separator" && type !== "continuationSeparator") {
          footnotes++;
        }
      }
    }
  }

  // 4. Parse commentsExtended.xml for resolved state
  const commentDoneByParaId = new Map<string, boolean>();
  const commentParentByParaId = new Map<string, string>();
  const commentsExDoc = await readXml("word/commentsExtended.xml");
  if (commentsExDoc) {
    const all = commentsExDoc.getElementsByTagName("*");
    for (let i = 0; i < all.length; i++) {
      if (localName(all[i]) === "commentEx") {
        const paraId =
          all[i].getAttribute("w15:paraId") || all[i].getAttribute("paraId") || "";
        const doneAttr =
          all[i].getAttribute("w15:done") || all[i].getAttribute("done") || "0";
        const parentPara =
          all[i].getAttribute("w15:paraIdParent") ||
          all[i].getAttribute("paraIdParent") ||
          "";
        if (paraId) {
          commentDoneByParaId.set(paraId, doneAttr === "1" || doneAttr === "true");
          if (parentPara) commentParentByParaId.set(paraId, parentPara);
        }
      }
    }
  }

  // 5. Parse word/document.xml for outline, comment anchors, revisions, and word counts
  const docXml = await readXml("word/document.xml");
  const outline: OutlineItem[] = [];
  const revisions: RevisionItem[] = [];
  const commentAnchors = new Map<string, string>();

  let paragraphs = 0;
  let tables = 0;
  let cjkChars = 0;
  let latinWords = 0;

  if (docXml) {
    // Track active comment ranges across the entire body stream
    const activeCommentIds = new Set<string>();
    const appendToActiveComments = (text: string) => {
      if (!text || activeCommentIds.size === 0) return;
      for (const cid of activeCommentIds) {
        const prev = commentAnchors.get(cid) || "";
        if (prev.length < 240) {
          commentAnchors.set(cid, prev + text);
        }
      }
    };

    let insCounter = 0;
    let delCounter = 0;

    const walkBodyForComments = (node: Node) => {
      if (node.nodeType !== 1) return;
      const el = node as Element;
      const ln = localName(el);
      if (ln === "commentRangeStart") {
        const cid = getAttr(el, "id");
        if (cid) activeCommentIds.add(cid);
        return;
      }
      if (ln === "commentRangeEnd") {
        const cid = getAttr(el, "id");
        if (cid) activeCommentIds.delete(cid);
        return;
      }
      if (ln === "t") {
        appendToActiveComments(el.textContent || "");
        return;
      }
      if (ln === "p" && activeCommentIds.size > 0) {
        for (let i = 0; i < el.childNodes.length; i++) {
          walkBodyForComments(el.childNodes[i]);
        }
        appendToActiveComments(" ");
        return;
      }
      for (let i = 0; i < el.childNodes.length; i++) {
        walkBodyForComments(el.childNodes[i]);
      }
    };

    const bodyEls = docXml.getElementsByTagName("*");
    let bodyNode: Element | null = null;
    for (let i = 0; i < bodyEls.length; i++) {
      if (localName(bodyEls[i]) === "body") {
        bodyNode = bodyEls[i];
        break;
      }
    }

    if (bodyNode) {
      walkBodyForComments(bodyNode);

      const allNodes = bodyNode.getElementsByTagName("*");
      for (let i = 0; i < allNodes.length; i++) {
        const el = allNodes[i];
        const ln = localName(el);

        if (ln === "tbl") {
          tables++;
          continue;
        }

        if (ln === "p") {
          const text = normalizeText(extractText(el, false));
          if (text) {
            paragraphs++;
            const cjkMatches = text.match(/[\u4E00-\u9FFF\u3400-\u4DBF\uF900-\uFAFF]/g);
            if (cjkMatches) cjkChars += cjkMatches.length;
            const nonCjk = text.replace(/[\u4E00-\u9FFF\u3400-\u4DBF\uF900-\uFAFF]/g, " ");
            const latinMatches = nonCjk.match(/[A-Za-z0-9]+(?:['’-][A-Za-z0-9]+)*/g);
            if (latinMatches) latinWords += latinMatches.length;
          }

          // Check heading level
          const pPr = getFirstDirectChild(el, "pPr");
          let lvl: number | null = null;
          if (pPr) {
            const pStyle = getFirstDirectChild(pPr, "pStyle");
            if (pStyle) {
              const sid = getAttr(pStyle, "val");
              lvl = styleHeadingMap.get(sid) ?? detectHeadingLevelFromName(sid);
            }
            if (!lvl) {
              const outlineLvl = getFirstDirectChild(pPr, "outlineLvl");
              if (outlineLvl) {
                const v = parseInt(getAttr(outlineLvl, "val"), 10);
                if (!Number.isNaN(v) && v >= 0 && v <= 5) {
                  lvl = v + 1;
                }
              }
            }
          }

          if (lvl && text && text.length <= 220) {
            outline.push({
              id: `h-${outline.length}`,
              level: Math.min(Math.max(lvl, 1), 6),
              text,
              normalized: text.toLowerCase(),
              paraIndex: paragraphs - 1,
            });
          }
          continue;
        }

        if (ln === "ins" || ln === "del") {
          const isDel = ln === "del";
          const domIndex = isDel ? delCounter++ : insCounter++;
          const revText = normalizeText(extractText(el, isDel));
          if (!revText) continue;

          // Find enclosing paragraph for context
          let parent: Node | null = el.parentNode;
          while (parent && parent.nodeType === 1 && localName(parent) !== "p") {
            parent = parent.parentNode;
          }
          const context =
            parent && parent.nodeType === 1
              ? normalizeText(extractText(parent as Element, true)).slice(0, 140)
              : revText;

          revisions.push({
            id: `rev-${revisions.length}`,
            type: isDel ? "del" : "ins",
            author: getAttr(el, "author") || "Unknown",
            date: formatIsoDate(getAttr(el, "date")),
            text: revText,
            context,
            domIndex,
          });
        }
      }
    }
  }

  // 6. Parse word/comments.xml
  const comments: CommentItem[] = [];
  const commentsDoc = await readXml("word/comments.xml");
  if (commentsDoc) {
    const paraIdToCommentId = new Map<string, string>();
    const rawComments: Array<{
      id: string;
      author: string;
      initials: string;
      date: string;
      text: string;
      paraIds: string[];
    }> = [];

    const all = commentsDoc.getElementsByTagName("*");
    for (let i = 0; i < all.length; i++) {
      const el = all[i];
      if (localName(el) !== "comment") continue;
      const cid = getAttr(el, "id");
      const ps = getDirectChildren(el, "p");
      const paraTexts: string[] = [];
      const paraIds: string[] = [];
      for (const p of ps) {
        const pid = p.getAttribute("w14:paraId") || p.getAttribute("paraId") || "";
        if (pid) {
          paraIds.push(pid);
          paraIdToCommentId.set(pid, cid);
        }
        const t = normalizeText(extractText(p, false));
        if (t) paraTexts.push(t);
      }
      rawComments.push({
        id: cid,
        author: getAttr(el, "author") || "Reviewer",
        initials: getAttr(el, "initials") || "",
        date: formatIsoDate(getAttr(el, "date")),
        text: paraTexts.join("\n"),
        paraIds,
      });
    }

    for (const rc of rawComments) {
      let done = false;
      let parentId: string | undefined;
      for (const pid of rc.paraIds) {
        if (commentDoneByParaId.get(pid)) done = true;
        const pParent = commentParentByParaId.get(pid);
        if (pParent && paraIdToCommentId.has(pParent)) {
          parentId = paraIdToCommentId.get(pParent);
        }
      }
      comments.push({
        id: rc.id,
        author: rc.author,
        initials: rc.initials,
        date: rc.date,
        text: rc.text || "(空批注)",
        anchorText: normalizeText(commentAnchors.get(rc.id) || ""),
        done,
        parentId,
      });
    }
  }

  return {
    outline,
    comments,
    revisions,
    meta: {
      title,
      author,
      lastModifiedBy,
      modified,
      cjkChars,
      latinWords,
      totalWordsApprox: cjkChars + latinWords,
      paragraphs,
      tables,
      images,
      footnotes,
    },
  };
}
