// @ts-check
/**
 * The guide as one web page (File > Save as web page). It is made from the program's own view of the guide (preview.js), so the page shows what the screen shows,
 * and written as one file: its style sheet and its pictures are inside it. src/guide-html.mjs does the work; this part gets the guide, the program's own icons and
 * gives the file to the author.
 */
import { frontPagesModel, grayTree, guideToHtml } from "../../src/guide-html.mjs";
import { checkWorkbookFiles, workbookEntries, workbookPaper } from "../../src/workbook-print.mjs";
import { NO_RIGHTS_NOTE, frontOfGuide } from "../../src/guide-docx.mjs";
import { lookWithFront } from "../../src/guide-looks.mjs";
import { previewStyles } from "../../src/guide-styles-edit.mjs";
import { describeGuide } from "./preview.js";
import { downloadFile, downloadedTail, safeFileName, savedAs, savedNote } from "./word-files.js";
import { postForFile } from "./api.js";

const parseXml = (/** @type {string} */ xml) => new DOMParser().parseFromString(xml, "application/xml");
const ICON_DIR = "/assets/icons-doc/";
const ICON_PATH = /^\/assets\/icons-doc\/[A-Za-z0-9_-]+\.png$/;

/** @param {Uint8Array} bytes */
function toBase64(bytes) {
  let out = "";
  for (let i = 0; i < bytes.length; i += 0x8000) out += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(out);
}

/** The program's own icons the tree names by a path, each fetched once from the program and made a data address. @param {any[]} nodes */
async function iconPictures(nodes) {
  /** @type {Set<string>} */
  const wanted = new Set();
  const walk = (/** @type {any} */ n) => {
    if (n?.tag === "img" && ICON_PATH.test(String(n.attrs?.src ?? ""))) wanted.add(n.attrs.src);
    for (const c of n?.children ?? []) walk(c);
  };
  nodes.forEach(walk);
  /** @type {Map<string, string>} */
  const found = new Map();
  for (const src of wanted) {
    try {
      const file = src.slice(ICON_DIR.length);
      const res = await fetch(`${ICON_DIR}${file}`);
      if (res.ok) found.set(src, `data:image/png;base64,${toBase64(new Uint8Array(await res.arrayBuffer()))}`);
    } catch {
      /* an icon that cannot be fetched is left out: the words beside it say the same */
    }
  }
  return found;
}

/**
 * The guide's web page as text: the same page File > Save as web page saves and File > Save as PDF has printed.
 * @param {any} guide the guide's document @param {string} name
 */
/**
 * The title page and the copyright page the author turned on under Appearance, as the Word file has them (src/guide-docx.mjs, frontOfGuide), and the guide's
 * paragraphs to put after them: without the guide's own title paragraph when the title page now says it, as in the Word file.
 * @param {any} state the guide's exported state @param {string} name @param {any} [frontChoices] the Facilitator guide screen's front page choices
 * @returns {{ front: any, paragraphs: any[] }}
 */
export function frontOfPage(state, name, frontChoices = null) {
  const look = lookWithFront(state.look ?? "", frontChoices);
  const paragraphs = state.paragraphs ?? [];
  if (!look.titlePage && !look.copyrightPage) return { front: null, paragraphs };
  const made = frontOfGuide(paragraphs, { title: String(state.title || name), titlePage: look.titlePage, copyrightPage: look.copyrightPage, look, date: new Date() });
  return {
    front: { words: made.words, titlePage: look.titlePage, copyrightPage: look.copyrightPage, titleHeading: made.entries.length < paragraphs.length, missingNote: NO_RIGHTS_NOTE },
    paragraphs: made.entries,
  };
}

/**
 * The title page and the copyright page for the window's own print (File > Print): an element shown only when printing (program/style.css, .print-front),
 * or null when neither page is chosen. Words go in as text, never as markup.
 * @param {Document} doc @param {any} guide @param {string} name @returns {HTMLElement | null}
 */
export function frontPagesForPrint(doc, guide, name) {
  const pages = frontPagesModel(frontOfPage(guide.exportState(), name).front);
  if (!pages.length) return null;
  const box = doc.createElement("div");
  box.className = "print-front";
  for (const p of pages) {
    const section = doc.createElement("section");
    section.className = p.cls;
    section.setAttribute("aria-label", p.label);
    for (const l of p.lines) {
      const line = doc.createElement(l.tag);
      if (l.cls) line.className = l.cls;
      line.textContent = l.text;
      section.append(line);
    }
    box.append(section);
  }
  return box;
}

/**
 * The paper the facilitator guide is made on, from the Facilitator guide tool: Letter or A4, and color or black and white. Anything else is the usual.
 * @param {any} paper @returns {{ size: "Letter" | "A4", gray: boolean } | null}
 */
export function cleanPaper(paper) {
  if (!paper || typeof paper !== "object") return null;
  return { size: paper.size === "A4" ? "A4" : "Letter", gray: paper.gray === true };
}

/** @param {any} guide @param {string} name @param {{ size: string, gray: boolean } | null} [paper] @param {any} [frontChoices] */
async function webPageText(guide, name, paper = null, frontChoices = null) {
  const state = guide.exportState();
  const { front, paragraphs } = frontOfPage(state, name, frontChoices);
  let nodes = describeGuide(paragraphs, parseXml, { media: (/** @type {string} */ id) => guide.mediaOf(id), styles: previewStyles(guide.styleEdits(), guide.listStyles()) });
  if (!nodes.length) throw new Error("This guide is empty, so there is nothing to make a page or a PDF of yet.");
  if (paper?.gray) nodes = grayTree(nodes);
  const icons = await iconPictures(nodes);
  return guideToHtml({ nodes, title: String(state.title || name), picture: (src) => icons.get(src) ?? null, front, paper });
}

/**
 * The participant workbook's print version, from the files the workbook tool built and checked (src/workbook-print.mjs): the same paragraphs, tables,
 * pictures and front pages as its Word file, on the workbook's paper and in its colors.
 * @param {{ files: any, workbookTitle: string, effective: any, language?: string, front?: any }} built
 */
async function workbookPageText(built) {
  const { entries, marks, media } = workbookEntries(checkWorkbookFiles(built?.files), { DOMParserClass: DOMParser, SerializerClass: XMLSerializer });
  const paper = workbookPaper(built.effective);
  let nodes = describeGuide(entries, parseXml, { media }).map((n) => {
    const m = marks[n.index];
    // A lesson's line in the contents sits in from its module's, as in the Word file.
    const tocLevel = /^toc ([2-9])$/i.exec(String(entries[n.index]?.style ?? ""))?.[1];
    const extra = [m?.newPage ? "g-newpage" : "", m?.landscape ? "g-landscape" : "", tocLevel ? `g-toc-${tocLevel}` : ""].filter(Boolean).join(" ");
    return extra ? { ...n, cls: [n.cls, extra].filter(Boolean).join(" ") } : n;
  });
  if (!nodes.length) throw new Error("The workbook has nothing in it to print.");
  if (paper.gray) nodes = grayTree(nodes);
  const icons = await iconPictures(nodes);
  const lang = /^[a-z]{2,3}(-[A-Za-z0-9]{2,8})?$/.test(String(built.language ?? "")) ? String(built.language) : "en";
  const front = built.front && typeof built.front === "object" ? built.front : null;
  return guideToHtml({ nodes, title: String(built.workbookTitle || "Participant workbook"), lang, picture: (src) => icons.get(src) ?? null, front, paper });
}

/**
 * The participant workbook as a PDF, as base64, for the Workbook tool's PDF choice. A refusal is worded as the program's, so the tool shows it whole.
 * @param {{ files: any, workbookTitle: string, effective: any, language?: string, front?: any }} built
 */
export async function workbookPdfBase64(built) {
  try {
    const made = await postForFile("pdf", { html: await workbookPageText(built) });
    return base64Of(made.bytes);
  } catch (e) {
    throw new Error(`The program could not make the workbook's PDF. ${/** @type {Error} */ (e).message} You can make it as a Word file instead.`);
  }
}

/** @param {Uint8Array} bytes */
function base64Of(bytes) {
  let out = "";
  for (let i = 0; i < bytes.length; i += 0x8000) out += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(out);
}

/**
 * The guide as a PDF, as base64, for the Review screen's own button. A refusal is worded as the program's (it starts "The program"), so the screen shows it whole.
 * @param {any} guide the guide's document @param {string} name
 */
export async function pdfBase64(guide, name) {
  try {
    const made = await postForFile("pdf", { html: await webPageText(guide, name) });
    return base64Of(made.bytes);
  } catch (e) {
    throw new Error(`The program could not make the PDF. ${/** @type {Error} */ (e).message} You can save the Word file (File > Save as Word file) and make the PDF in Word.`);
  }
}

/**
 * File > Save as PDF: the guide's web page is printed to a PDF on this computer (scripts/pdf-maker.mjs, with Edge), and the PDF is given to the author. The
 * server says whether the PDF it got is tagged for screen readers, and the message says what it said.
 * @param {Document} doc @param {any} guide the guide's document @param {{ name: string, say: (message: string, bad?: boolean) => void, paper?: any, front?: any }} opts
 */
export async function savePdfFile(doc, guide, { name, say, paper = null, front = null }) {
  try {
    const html = await webPageText(guide, name, cleanPaper(paper), front);
    say("Making the PDF. This takes a few seconds.");
    const made = await postForFile("pdf", { html });
    const file = `${safeFileName(name)}.pdf`;
    const got = await downloadFile(doc, made.bytes, file, "application/pdf");
    if (got.how === "cancelled") return say(savedNote(got));
    const tagged = made.header("X-Pdf-Tagged") === "yes";
    const bookmarks = made.header("X-Pdf-Outlined") === "yes" ? " Its bookmarks follow the headings." : "";
    say(
      tagged
        ? `${savedAs(got, file)} is the guide as a PDF. It is tagged: its headings, paragraphs and tables are marked for screen readers, and it names its language and its title.${bookmarks} It holds the whole guide, including the facilitator's notes and answer keys: for learners, make the workbook. Run your PDF reader's accessibility check on it before you rely on it.${downloadedTail(got)}`
        : `${savedAs(got, file)} is the guide as a PDF, but it is NOT tagged for screen readers. For a tagged PDF, save the Word file and make the PDF in Word.${downloadedTail(got)}`,
      !tagged,
    );
  } catch (e) {
    say(/** @type {Error} */ (e).message, true);
  }
}

/**
 * @param {Document} doc @param {any} guide the guide's document @param {{ name: string, say: (message: string, bad?: boolean) => void, paper?: any, front?: any }} opts
 */
export async function saveWebPage(doc, guide, { name, say, paper = null, front = null }) {
  try {
    const html = await webPageText(guide, name, cleanPaper(paper), front);
    const file = `${safeFileName(name)}.html`;
    const got = await downloadFile(doc, new TextEncoder().encode(html), file, "text/html");
    if (got.how === "cancelled") return say(savedNote(got));
    say(`${savedAs(got, file)} is the guide as one web page. Its pictures are inside it, so it opens in any browser with nothing beside it. It holds the whole guide, including the facilitator's notes and answer keys: for learners, make the workbook.${downloadedTail(got)}`);
  } catch (e) {
    say(/** @type {Error} */ (e).message, true);
  }
}
