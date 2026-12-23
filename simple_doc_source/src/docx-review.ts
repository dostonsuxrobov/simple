/**
 * Comments and tracked changes of a Word file, which the editor engine neither reads nor writes.
 *
 * Reading: the prepared copy of the file (docx-package.ts) gets tokens in its text: a short
 * number between two characters the document does not use. The engine carries them through
 * its import like any text, so they come out at the right place in the editor's document,
 * whatever it splits or joins. adoptReview() takes them out again and returns the comments
 * and suggestions they stood for.
 *
 * Writing goes the same way back: markForExport() puts tokens into a copy of the document,
 * the engine writes it, and writeReview() replaces them with Word's own markup and adds the
 * comment parts.
 */
import {
  alternateBranch, attribute, child, collect, contains, element, elements, escapeAttribute, isElement, loadZip, mainPart, parseXmlTree,
  relationshipsPath, resolveTarget, STORY_PART, TEXTLESS, writeXmlTree, type StoryKind, type XmlElement, type XmlNode,
} from "./docx-package.ts";
import { authorDisplayName, authorIdentity, type AuthorIdentity } from "./ui/author.ts";
import { parseRelationships } from "./ui-guards.js";

// ---- The parts of the editor's model this file uses -------------------------------

export type Style = Record<string, unknown> & { sdtPath?: string[]; fieldId?: string };
export type Run = { text: string; style: Style };
type Common = { id: string; revision: number; sdtPath?: string[]; fieldId?: string };
export type Paragraph = Common & { kind: "paragraph"; runs: Run[]; style: Record<string, unknown> };
export type Cell = { id: string; blocks: Block[]; rowSpan?: number; colSpan?: number };
export type Row = { cells: Cell[]; props?: unknown };
export type Table = Common & { kind: "table"; rows: Row[] };
type ShapeLike = { text?: { blocks: Paragraph[] }; group?: { children: Array<{ shape: ShapeLike }> } };
export type Shape = Common & ShapeLike & { kind: "shape" };
type Other = Common & { kind: "image" | "equation" | "custom" };
export type Block = Paragraph | Table | Shape | Other;
export type Doc = { blocks: Block[]; section: Record<string, unknown>; footnotes?: Record<string, Paragraph[]>; endnotes?: Record<string, Paragraph[]> };
export type Position = { blockId: string; offset: number };
export type Anchor = { start: Position; end: Position };
/** What the file said about an item, kept so that a save writes the same again. */
type FileDetails = { author: string; date?: string; initials?: string; xml?: string; text?: string; paraId?: string; durableId?: string; dateUtc?: string };
export type Structural = {
  op: { type: string } & Record<string, unknown>;
  inverse: { type: string } & Record<string, unknown>;
  blockId: string;
  /** Not applied to the document yet: accepting it does that. */
  pending?: boolean;
  /** A cell of the table row it is about (row numbers change while editing). */
  cellId?: string;
};
export type Suggestion = {
  id: string; kind: "insert" | "delete" | "format" | "structural"; anchor: Anchor; author: AuthorIdentity; createdAt: number;
  patch?: Record<string, unknown>; inverse?: Record<string, unknown>; structural?: Structural; groupId?: string; docx?: FileDetails;
};
export type Comment = { id: string; author: AuthorIdentity; body: Run[]; createdAt: number; mentions?: unknown[]; docx?: FileDetails };
export type Thread = { id: string; anchor: Anchor; status: "open" | "resolved"; comments: Comment[] };
export type Review = { docId: string; baseVersion: number; suggestions: Suggestion[]; threads: Thread[] };

const BANDS = ["header", "footer", "headerFirst", "headerEven", "footerFirst", "footerEven"];
export const textOf = (paragraph: Paragraph) => paragraph.runs.map((run) => run.text).join("");

/** A list of blocks and where it lies. */
export type Place = {
  blocks: Block[];
  where: string;
  /** The editor can edit paragraphs here (not in a table inside a cell, nor in a text box inside a cell or a group). */
  editable: boolean;
  table?: Table; row?: number; cell?: Cell; shape?: Shape; noteId?: string;
};

/** Every list of blocks in the document, outer lists first. */
export function forEachList(doc: Doc, visit: (place: Place) => void) {
  const shapeText = (shape: ShapeLike, place: Place, editable: boolean, owner: Shape) => {
    if (shape.text) walk({ blocks: shape.text.blocks, where: place.where, editable, shape: owner });
    for (const member of shape.group?.children ?? []) shapeText(member.shape, place, false, owner);
  };
  const walk = (place: Place) => {
    visit(place);
    for (const block of [...place.blocks]) {
      if (block.kind === "table") {
        block.rows.forEach((row, index) => {
          for (const cell of row.cells) walk({ blocks: cell.blocks, where: place.where, editable: place.editable && !place.cell && !place.shape, table: block, row: index, cell });
        });
      } else if (block.kind === "shape") shapeText(block, place, place.editable && !place.cell && !place.shape, block);
    }
  };
  walk({ blocks: doc.blocks, where: "body", editable: true });
  for (const band of BANDS) if (Array.isArray(doc.section[band])) walk({ blocks: doc.section[band] as Block[], where: band, editable: true });
  for (const [where, notes] of [["footnotes", doc.footnotes], ["endnotes", doc.endnotes]] as const) {
    for (const [noteId, blocks] of Object.entries(notes ?? {})) walk({ blocks, where, editable: true, noteId });
  }
}

/** The number of every block, table row and cell in reading order: what a table holds comes where the table is. */
function readingOrder(doc: Doc) {
  const order = new Map<string, number>();
  const walk = (blocks: Block[]) => {
    for (const block of blocks) {
      order.set(block.id, order.size);
      if (block.kind === "table") for (const row of block.rows) for (const cell of row.cells) { order.set(cell.id, order.size); walk(cell.blocks); }
      if (block.kind === "shape" && block.text) walk(block.text.blocks);
    }
  };
  forEachList(doc, (place) => { if (!place.cell && !place.shape) walk(place.blocks); });
  return order;
}

const same = (left: unknown, right: unknown) => left === right || JSON.stringify(left) === JSON.stringify(right);

/** What changes from one character style to another, and back. */
function differences(from: Style, to: Style) {
  const patch: Record<string, unknown> = {};
  const inverse: Record<string, unknown> = {};
  for (const key of new Set([...Object.keys(from), ...Object.keys(to)])) {
    if (same(from[key], to[key])) continue;
    patch[key] = to[key];
    inverse[key] = from[key];
  }
  return { patch, inverse };
}
const sameStyle = (from: Style, to: Style) => Object.keys(differences(from, to).patch).length === 0;

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
const unescapeXml = (text: string) => text.replace(/&(?:#x([\da-f]+)|#(\d+)|(amp|lt|gt|quot|apos));/gi, (_whole, hex: string, decimal: string, name: string) =>
  name ? ENTITIES[name.toLowerCase()] : String.fromCodePoint(hex ? parseInt(hex, 16) : Number(decimal)));
// XML 1.0 cannot hold these characters; one of them would make the file unreadable.
const xmlSafe = (text: string) => text.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\u{fffe}\u{ffff}\p{Cs}]/gu, "");
const escapeText = (text: string) => xmlSafe(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const quoted = (text: string) => escapeAttribute(xmlSafe(text));
const attributeText = (node: XmlElement, name: string) => { const raw = attribute(node, name); return raw === undefined ? undefined : unescapeXml(raw); };

/** Two characters that occur nowhere in these texts. */
function unusedPair(texts: string[]): [string, string] {
  for (let code = 0xe0a0; code < 0xf8fe; code += 2) {
    const pair: [string, string] = [String.fromCharCode(code), String.fromCharCode(code + 1)];
    const reference = new RegExp(`&#(?:x0*(?:${code.toString(16)}|${(code + 1).toString(16)})|0*(?:${code}|${code + 1}));`, "i");
    if (!texts.some((text) => text.includes(pair[0]) || text.includes(pair[1]) || reference.test(text))) return pair;
  }
  throw new Error("The document leaves no characters free for its comments and changes.");
}
const tokenText = (pair: [string, string], index: number) => `${pair[0]}${index}${pair[1]}`;
const tokenPattern = (pair: [string, string]) => new RegExp(`${pair[0]}(\\d+)${pair[1]}`, "g");

// ---- Reading: tokens in the prepared copy -----------------------------------------

type Change = { kind: "insert" | "delete"; author: string; date?: string };
type Token = (
  | { type: "commentStart" | "commentEnd"; comment: string }
  | { type: "start" | "end" | "mark" | "row"; change: number }
  | { type: "formatStart" | "formatEnd"; format: number }
  | { type: "shadow"; shadow: number; side: "old" | "new" }
) & {
  /** The place is behind the n-th object after the token's paragraph; negative: before the n-th object ahead of it. */
  place?: number;
  /** The paragraph is there for its tokens only: the place is before the n-th object ahead of it; 0: behind the last. */
  alone?: number;
  /** The paragraph has no text; "hidden": its own mark is hidden text. */
  empty?: "shown" | "hidden";
};
type FileComment = { id: string; parent?: string; done: boolean; details: FileDetails };
type Marked = XmlElement & { token?: number };
type Leaf = { parent: XmlElement; node: Marked; kind: "text" | "break" | "object" | "equation" | "token" };
type Segment = { afterBreak: boolean; text: boolean; tokens: Leaf[]; start: Leaf | null; end: Leaf | null };
type Context = { editable: boolean; tables: number; shape: boolean; row?: Change[] };

const HAS_REVIEW = /<w:(?:ins|del|moveFrom|moveTo|rPrChange|commentRangeStart|commentRangeEnd|commentReference)[\s/>]/;
const FORMAT_CHANGE = /<w:(?:pPrChange|sectPrChange|tblPrChange|tblPrExChange|tblGridChange|trPrChange|tcPrChange|numberingChange|cellIns|cellDel|cellMerge)[\s/>]/g;
const CHANGE_KIND: Record<string, Change["kind"]> = { "w:ins": "insert", "w:moveTo": "insert", "w:del": "delete", "w:moveFrom": "delete" };
const BLOCK_CONTAINER = /^(?:w:(?:document|body|hdr|ftr|footnotes|footnote|endnotes|endnote|tbl|tr|tc|sdt|sdtContent|customXml|txbxContent)|mc:(?:AlternateContent|Choice|Fallback))$/;
const INLINE_CONTAINER = /^w:(?:hyperlink|sdt|sdtContent|smartTag|customXml|bdo|dir|fldSimple)$/;
const TEXT_CONTENT = /^w:(?:tab|ptab|sym|noBreakHyphen|footnoteReference|endnoteReference|cr|br|ruby|fldChar)$/;
const OBJECT_CONTENT = new Set(["w:drawing", "w:pict", "w:object"]);

const plainText = (node: XmlElement) => unescapeXml(node.kids.filter((kid): kid is string => typeof kid === "string").join(""));

/** The text of a comment, a line for every paragraph. */
function commentText(comment: XmlElement) {
  const text = (node: XmlElement): string => elements(node).map((kid) => {
    if (kid.name === "w:t") return plainText(kid);
    if (kid.name === "w:tab") return "\t";
    if (kid.name === "w:br" || kid.name === "w:cr") return "\n";
    return /^w:(?:del|pPr|rPr)$/.test(kid.name) ? "" : text(kid);
  }).join("");
  return collect(comment, "w:p").map(text).join("\n");
}

export type ReviewParts = { comments?: string | null; commentsExtended?: string | null; commentsIds?: string | null; commentsExtensible?: string | null };

function readComments(parts: ReviewParts) {
  const comments = new Map<string, FileComment>();
  const root = parts.comments ? child(parseXmlTree(parts.comments), "w:comments") : undefined;
  const entries = (xml: string | null | undefined, name: string) => (xml ? collect(parseXmlTree(xml), name) : []);
  const key = (node: XmlElement | undefined, name: string) => (node && attribute(node, name)?.toUpperCase()) || "";
  const extended = new Map(entries(parts.commentsExtended, "w15:commentEx").map((entry) => [key(entry, "w15:paraId"), entry]));
  const durable = new Map(entries(parts.commentsIds, "w16cid:commentId").map((entry) => [key(entry, "w16cid:paraId"), key(entry, "w16cid:durableId")]));
  const utc = new Map(entries(parts.commentsExtensible, "w16cex:commentExtensible").map((entry) => [key(entry, "w16cex:durableId"), attribute(entry, "w16cex:dateUtc")]));
  const byParagraph = new Map<string, string>();
  for (const comment of root ? elements(root) : []) {
    const id = attribute(comment, "w:id");
    if (comment.name !== "w:comment" || id === undefined || comments.has(id)) continue;
    const paraId = key(collect(comment, "w:p").at(-1), "w14:paraId");
    if (paraId) byParagraph.set(paraId, id);
    const durableId = durable.get(paraId) || undefined;
    comments.set(id, {
      id,
      done: /^(?:1|true|on)$/i.test(key(extended.get(paraId), "w15:done")),
      details: {
        author: attributeText(comment, "w:author") ?? "", date: attribute(comment, "w:date"), initials: attributeText(comment, "w:initials"),
        xml: writeXmlTree(comment), text: commentText(comment), paraId: paraId || undefined, durableId, dateUtc: durableId && utc.get(durableId),
      },
    });
  }
  for (const comment of comments.values()) {
    const parent = byParagraph.get(key(extended.get(comment.details.paraId ?? ""), "w15:paraIdParent"));
    if (parent && parent !== comment.id) comment.parent = parent;
  }
  return comments;
}

/** The comment a conversation starts with. Answers that point in a circle count as separate comments. */
function firstComment(comments: Map<string, FileComment>, id: string) {
  const seen = new Set<string>();
  let at = id;
  while (true) {
    seen.add(at);
    const parent = comments.get(at)?.parent;
    if (!parent || !comments.has(parent)) return at;
    if (seen.has(parent)) return id;
    at = parent;
  }
}

/** Neighbouring pieces of one change as one element: Word cuts a change at every run. */
function joinChanges(kids: XmlNode[]): XmlNode[] {
  const out: XmlNode[] = [];
  let open: XmlElement | null = null;
  let between: XmlNode[] = [];
  const key = (node: XmlElement) => `${node.name} ${attribute(node, "w:author")} ${attribute(node, "w:date")}`;
  for (const kid of kids) {
    if (isElement(kid) && CHANGE_KIND[kid.name] && kid.kids.length) {
      if (open && key(open) === key(kid)) open.kids.push(...between, ...kid.kids);
      else {
        open = { ...kid, kids: [...kid.kids] };
        out.push(...between, open);
      }
      between = [];
    } else if (open && (!isElement(kid) || /^w:(?:bookmarkStart|bookmarkEnd|proofErr|permStart|permEnd)$/.test(kid.name))) between.push(kid);
    else {
      out.push(...between, kid);
      open = null;
      between = [];
    }
  }
  return [...out, ...between];
}

const renamed = (names: Record<string, string>) => {
  const rename = (kids: XmlNode[]): XmlNode[] => kids.map((kid) => {
    if (!isElement(kid) || kid.name === "w:txbxContent") return kid;
    const name = names[kid.name];
    return { ...kid, name: name ?? kid.name, attrs: name && !kid.attrs.includes("xml:space") ? `${kid.attrs} xml:space="preserve"` : kid.attrs, kids: rename(kid.kids) };
  });
  return rename;
};
const deletedToText = renamed({ "w:delText": "w:t", "w:delInstrText": "w:instrText" });
const textToDeleted = renamed({ "w:t": "w:delText", "w:instrText": "w:delInstrText" });

/** Whether the fields that begin in this change also end in it. */
function holdsWholeFields(change: XmlElement) {
  let depth = 0;
  let code = false;
  let whole = true;
  const walk = (node: XmlElement) => {
    for (const kid of elements(node)) {
      if (kid.name === "w:fldChar") {
        const type = attribute(kid, "w:fldCharType");
        if (type === "begin") depth += 1;
        else if (type === "end") depth -= 1;
        if (depth < 0 || (type === "separate" && !depth)) whole = false;
        code = type === "begin";
      } else if (/^w:(?:instrText|delInstrText)$/.test(kid.name) && !(depth && code)) whole = false;
      else if (kid.name !== "w:txbxContent") walk(kid);
    }
  };
  walk(change);
  return whole && depth === 0;
}

const continuesMerge = (cell: XmlElement) => {
  const merge = child(child(cell, "w:tcPr"), "w:vMerge");
  return Boolean(merge) && attribute(merge!, "w:val") !== "restart";
};

/** Puts the tokens into the prepared copy of a file (prepareDocxForEditor calls it for every story). */
export class ReviewReader {
  comments = new Map<string, FileComment>();
  changes: Change[] = [];
  tokens: Token[] = [];
  formats: Array<{ author: string; date?: string; shadow: number }> = [];
  /** Changes that are shown as accepted: how many of formatting, and how many others. */
  unkept = { formatting: 0, other: 0 };
  pair: [string, string] = ["", ""];
  private shadows = new Map<string, number>();
  private shadowParagraphs: XmlNode[] = [];
  private fields: string[] = [];
  private ranged = new Set<string>();
  private kind: StoryKind = "body";
  private paragraphStyle = "";

  open(parts: ReviewParts, stories: string[]) {
    this.comments = readComments(parts);
    this.pair = unusedPair(stories);
    for (const story of stories) this.unkept.formatting += story.match(FORMAT_CHANGE)?.length ?? 0;
  }

  wants(xml: string) { return HAS_REVIEW.test(xml); }

  get hasShadows() { return this.shadowParagraphs.length > 0; }

  mark(tree: XmlElement, kind: StoryKind) {
    this.kind = kind;
    this.fields = [];
    this.ranged = new Set(collect(tree, "w:commentRangeStart").map((node) => attribute(node, "w:id") ?? ""));
    this.placeRanges(tree);
    this.blocks(tree, { editable: true, tables: 0, shape: false });
  }

  /** The document with, at its end, the paragraphs that show the engine the styles before a formatting change. */
  finish(document: string) {
    const tree = parseXmlTree(document);
    const body = child(child(tree, "w:document"), "w:body");
    if (!body) return document;
    const section = body.kids.findIndex((kid) => isElement(kid) && kid.name === "w:sectPr");
    body.kids.splice(section < 0 ? body.kids.length : section, 0, ...this.shadowParagraphs);
    return writeXmlTree(tree);
  }

  private token(token: Token, properties: XmlNode[] = []): Marked {
    this.tokens.push(token);
    const index = this.tokens.length - 1;
    // Hidden text, because the engine takes a paragraph with visible text for the start of a section.
    return { ...element("w:r", "", [element("w:rPr", "", [...properties, element("w:vanish")]), element("w:t", 'xml:space="preserve"', [tokenText(this.pair, index)])]), token: index };
  }

  private changeOf(node: XmlElement): Change {
    return { kind: CHANGE_KIND[node.name], author: attributeText(node, "w:author") ?? "", date: attribute(node, "w:date") };
  }

  private add(change: Change) { return this.changes.push(change) - 1; }

  /** Comment ranges that begin or end between paragraphs move into the paragraph next to them. */
  private placeRanges(tree: XmlElement) {
    let starting: XmlNode[] = [];
    let last: XmlElement | null = null;
    const walk = (node: XmlElement) => {
      node.kids = node.kids.flatMap((kid): XmlNode[] => {
        if (!isElement(kid)) return [kid];
        if (kid.name === "w:p") {
          if (starting.length) {
            kid.kids.splice(kid.kids.findIndex((inner) => isElement(inner) && inner.name === "w:pPr") + 1, 0, ...starting);
            kid.closed = false;
            starting = [];
          }
          last = kid;
          return [kid];
        }
        if (kid.name === "w:commentRangeStart" || (kid.name === "w:commentRangeEnd" && !last)) { starting.push(kid); return []; }
        if (kid.name === "w:commentRangeEnd") { last!.kids.push(kid); last!.closed = false; return []; }
        const branch = kid.name === "mc:AlternateContent" ? alternateBranch(kid, false) : null;
        if (branch) {
          const part = { ...kid, kids: branch };
          walk(part);
          return part.kids;
        }
        if (BLOCK_CONTAINER.test(kid.name)) walk(kid);
        return [kid];
      });
    };
    walk(tree);
    if (starting.length && last) { (last as XmlElement).kids.push(...starting); (last as XmlElement).closed = false; }
  }

  private blocks(node: XmlElement, context: Context) {
    node.kids = node.kids.flatMap((kid): XmlNode[] => {
      if (!isElement(kid)) return [kid];
      if (kid.name === "w:p") return this.paragraph(kid, context);
      if (CHANGE_KIND[kid.name] && kid.kids.length) {
        // Around whole blocks: not something Word writes.
        this.unkept.other += 1;
        if (CHANGE_KIND[kid.name] === "delete") return [];
        const part = { ...kid };
        this.blocks(part, context);
        return part.kids;
      }
      if (kid.name === "w:tr") this.row(kid, context);
      else if (kid.name === "w:tbl") this.blocks(kid, { ...context, tables: context.tables + 1, editable: context.editable && (!context.tables || context.shape || this.kind === "notes") });
      else if (BLOCK_CONTAINER.test(kid.name)) this.blocks(kid, context);
      return [kid];
    });
  }

  private row(row: XmlElement, context: Context) {
    const marks = elements(child(row, "w:trPr") ?? element("")).filter((kid) => CHANGE_KIND[kid.name]);
    let inner = context;
    if (marks.length) {
      const tracked = context.editable && context.tables === 1 && !context.shape && this.kind !== "notes";
      const home = tracked ? elements(row).filter((cell) => cell.name === "w:tc" && !continuesMerge(cell)).map((cell) => child(cell, "w:p")).find(Boolean) : undefined;
      if (home) {
        const changes = marks.map((mark) => this.changeOf(mark));
        inner = { ...context, row: changes };
        home.kids.splice(home.kids.findIndex((kid) => isElement(kid) && kid.name === "w:pPr") + 1, 0, ...changes.map((change) => this.token({ type: "row", change: this.add(change) })));
        home.closed = false;
      } else this.unkept.other += 1;
    }
    this.blocks(row, inner);
  }

  /** Follows the fields through the story; true when the paragraph belongs to a table of contents. */
  private inContents(paragraph: XmlElement) {
    const contents = () => this.fields.some((code) => /^\s*TOC\b/.test(code));
    let found = contents();
    const walk = (node: XmlElement) => {
      for (const kid of elements(node)) {
        if (kid.name === "w:fldChar") {
          const type = attribute(kid, "w:fldCharType");
          if (type === "begin") this.fields.push("");
          else if (type === "end") this.fields.pop();
        } else if (/^w:(?:instrText|delInstrText)$/.test(kid.name)) {
          if (this.fields.length) this.fields[this.fields.length - 1] += plainText(kid);
          found ||= contents();
        } else if (kid.name !== "w:txbxContent") walk(kid);
      }
    };
    walk(paragraph);
    return found;
  }

  private paragraph(paragraph: XmlElement, context: Context): XmlNode[] {
    const properties = child(paragraph, "w:pPr");
    const contents = this.inContents(paragraph);
    const editable = context.editable && !contents;
    const outerStyle = this.paragraphStyle;
    this.paragraphStyle = attribute(child(properties, "w:pStyle") ?? element(""), "w:val") ?? "";
    paragraph.kids = this.inline(paragraph.kids, context, editable);
    for (const mark of elements(child(properties, "w:rPr") ?? element(""))) {
      if (!CHANGE_KIND[mark.name] || this.sameAsRow(this.changeOf(mark), context)) continue;
      if (editable) paragraph.kids.push(this.token({ type: "mark", change: this.add(this.changeOf(mark)) }));
      else this.unkept.other += 1;
    }
    this.paragraphStyle = outerStyle;
    if (paragraph.kids.length) paragraph.closed = false;
    return this.placeTokens(paragraph, properties, contents);
  }

  private sameAsRow(change: Change, context: Context) { return Boolean(context.row?.some((row) => row.kind === change.kind && row.author === change.author)); }

  private inline(kids: XmlNode[], context: Context, editable: boolean): XmlNode[] {
    const out: XmlNode[] = [];
    for (const kid of joinChanges(kids)) {
      if (!isElement(kid) || (kid as Marked).token !== undefined) out.push(kid);
      else if (CHANGE_KIND[kid.name]) {
        const change = this.changeOf(kid);
        const inner = change.kind === "delete" ? deletedToText(kid.kids) : kid.kids;
        if (editable && this.sameAsRow(change, context)) out.push(...this.inline(inner, context, editable));
        else if (editable && holdsWholeFields(kid)) {
          const index = this.add(change);
          out.push(this.token({ type: "start", change: index }), ...this.inline(inner, context, editable), this.token({ type: "end", change: index }));
        } else if (kid.kids.length) {
          this.unkept.other += 1;
          if (change.kind === "insert") out.push(...this.inline(inner, context, editable));
        }
      } else if (kid.name === "w:commentRangeStart" || kid.name === "w:commentRangeEnd") {
        const comment = attribute(kid, "w:id") ?? "";
        // An answer has the range of the comment it answers.
        if (this.comments.has(comment) && firstComment(this.comments, comment) === comment) out.push(this.token({ type: kid.name === "w:commentRangeStart" ? "commentStart" : "commentEnd", comment }));
      } else if (kid.name === "w:r") out.push(...this.run(kid, context, editable));
      else if (kid.name === "mc:AlternateContent" && alternateBranch(kid, false)) out.push(...this.inline(alternateBranch(kid, false)!, context, editable));
      else if (INLINE_CONTAINER.test(kid.name)) {
        const next = this.inline(kid.kids, context, editable);
        out.push({ ...kid, kids: next, closed: kid.closed && !next.length });
      } else out.push(kid);
    }
    return out;
  }

  private run(run: XmlElement, context: Context, editable: boolean): XmlNode[] {
    const out: XmlNode[] = [];
    for (const reference of elements(run).filter((kid) => kid.name === "w:commentReference")) {
      const comment = attribute(reference, "w:id") ?? "";
      if (!this.comments.has(comment) || this.ranged.has(comment) || firstComment(this.comments, comment) !== comment) continue;
      out.push(this.token({ type: "commentStart", comment }), this.token({ type: "commentEnd", comment }));
    }
    this.textBoxes(run, context, false);
    const properties = child(run, "w:rPr");
    const change = child(properties, "w:rPrChange");
    if (!change) return [...out, run];
    if (!editable) {
      this.unkept.formatting += 1;
      return [...out, run];
    }
    const format = this.formats.push({ author: attributeText(change, "w:author") ?? "", date: attribute(change, "w:date"), shadow: this.shadow(properties!, change) }) - 1;
    return [...out, this.token({ type: "formatStart", format }), run, this.token({ type: "formatEnd", format })];
  }

  private shadow(properties: XmlElement, change: XmlElement) {
    const styles = [child(change, "w:rPr")?.kids ?? [], properties.kids.filter((kid) => kid !== change)];
    const key = [this.paragraphStyle, ...styles.map((kids) => kids.map(writeXmlTree).join(""))].join("|");
    const known = this.shadows.get(key);
    if (known !== undefined) return known;
    const shadow = this.shadows.size;
    this.shadows.set(key, shadow);
    this.shadowParagraphs.push(element("w:p", "", [
      element("w:pPr", "", this.paragraphStyle ? [element("w:pStyle", `w:val="${this.paragraphStyle}"`)] : []),
      this.token({ type: "shadow", shadow, side: "old" }, styles[0]),
      this.token({ type: "shadow", shadow, side: "new" }, styles[1]),
    ]));
    return shadow;
  }

  private textBoxes(node: XmlElement, context: Context, grouped: boolean) {
    for (const kid of elements(node)) {
      if (kid.name === "w:txbxContent") {
        const { fields } = this;
        this.fields = [];
        this.blocks(kid, { editable: context.editable && !context.tables && !context.shape && !grouped && this.kind !== "notes", tables: 0, shape: true });
        this.fields = fields;
      } else if (kid.name === "mc:AlternateContent") {
        const read = alternateBranch(kid, true) ? child(kid, "mc:Fallback") : child(kid, "mc:Choice") ?? child(kid, "mc:Fallback");
        if (read) this.textBoxes(read, context, grouped);
      } else this.textBoxes(kid, context, grouped || kid.name.startsWith("wpg:"));
    }
  }

  /**
   * The engine splits a paragraph at pictures, text boxes and page breaks. A token with no
   * text beside it would become a paragraph of its own there, so it moves to the nearest text
   * and remembers how many objects lie in between.
   */
  private placeTokens(paragraph: XmlElement, properties: XmlElement | undefined, contents: boolean): XmlNode[] {
    if (!collect(paragraph, "w:r").some((run) => (run as Marked).token !== undefined)) return [paragraph];
    const equation = child(paragraph, "m:oMathPara") && elements(paragraph).every((kid) => TEXTLESS.has(kid.name) || (kid as Marked).token !== undefined);
    if (equation) {
      const own: XmlNode[] = [];
      paragraph.kids = paragraph.kids.filter((kid) => {
        if (!isElement(kid) || (kid as Marked).token === undefined) return true;
        this.tokens[(kid as Marked).token!].alone = elements(paragraph).slice(elements(paragraph).indexOf(kid)).filter((other) => other.name === "m:oMathPara").length;
        own.push(kid);
        return false;
      });
      return [paragraph, element("w:p", "", own)];
    }

    const leaves: Leaf[] = [];
    const gather = (node: XmlElement) => {
      node.kids = node.kids.flatMap((kid) => (isElement(kid) && kid.name === "w:r" && (kid as Marked).token === undefined ? splitRun(kid) : [kid]));
      for (const kid of elements(node) as Marked[]) {
        if (kid.token !== undefined) leaves.push({ parent: node, node: kid, kind: "token" });
        else if (kid.name === "w:r") { const kind = runKind(kid); if (kind) leaves.push({ parent: node, node: kid, kind }); }
        else if (kid.name === "m:oMath" || kid.name === "m:oMathPara") leaves.push({ parent: node, node: kid, kind: "text" });
        else if (INLINE_CONTAINER.test(kid.name)) gather(kid);
      }
    };
    gather(paragraph);
    const take = (leaf: Leaf) => leaf.parent.kids.splice(leaf.parent.kids.indexOf(leaf.node), 1);
    const insert = (leaf: Leaf, beside: Leaf, after: number) => {
      take(leaf);
      leaf.parent = beside.parent;
      leaf.parent.kids.splice(leaf.parent.kids.indexOf(beside.node) + after, 0, leaf.node);
    };
    const tokens = leaves.filter((leaf) => leaf.kind === "token");
    if (contents) {
      // The engine reads the end of an entry as its page number, so tokens go to the front.
      tokens.forEach(take);
      paragraph.kids.splice(paragraph.kids.findIndex((kid) => isElement(kid) && kid.name === "w:pPr") + 1, 0, ...tokens.map((leaf) => leaf.node));
      return [paragraph];
    }

    const segments: Segment[] = [{ afterBreak: false, text: false, tokens: [], start: null, end: null }];
    const separators: Leaf[] = [];
    for (const leaf of leaves) {
      const segment = segments[segments.length - 1];
      if (leaf.kind === "object" || leaf.kind === "break") {
        separators.push(leaf);
        segments.push({ afterBreak: leaf.kind === "break", text: false, tokens: [], start: null, end: null });
        continue;
      }
      if (leaf.kind === "token") segment.tokens.push(leaf);
      else segment.text = true;
      segment.start ??= leaf;
      segment.end = leaf;
    }
    // The engine makes a paragraph of it: it has text, or it is the first thing after a page break.
    const bearing = (index: number) => segments[index].text || (segments[index].afterBreak && separators[index]?.kind !== "break");
    const objects = (from: number, to: number) => separators.slice(from, to).filter((leaf) => leaf.kind === "object").length;
    const alone: Leaf[] = [];
    segments.forEach((segment, index) => {
      if (bearing(index) || !segment.tokens.length) return;
      const moved = segment.tokens;
      segment.tokens = [];
      if (separators[index]?.kind === "break") {
        const next = segments[index + 1];
        let beside = separators[index];
        for (const leaf of moved) { insert(leaf, beside, 1); beside = leaf; }
        next.tokens.unshift(...moved);
        next.start = moved[0];
        next.end ??= moved[moved.length - 1];
        return;
      }
      for (let left = index - 1; left >= 0; left -= 1) {
        if (!bearing(left)) continue;
        for (const leaf of moved) {
          insert(leaf, segments[left].end ?? separators[left - 1], 1);
          segments[left].end = leaf;
          segments[left].tokens.push(leaf);
          this.tokens[leaf.node.token!].place = objects(left, index);
        }
        return;
      }
      for (let right = index + 1; right < segments.length; right += 1) {
        const beside = segments[right].start;
        if (!bearing(right) || !beside) continue;
        for (const leaf of moved) {
          insert(leaf, beside, 0);
          segments[right].tokens.push(leaf);
          this.tokens[leaf.node.token!].place = -objects(index, right);
        }
        return;
      }
      // (Without an object it is an empty paragraph, which stays.)
      if (separators.length) for (const leaf of moved) this.tokens[leaf.node.token!].alone = objects(index, separators.length);
      alone.push(...moved);
    });
    for (const leaf of alone) {
      take(leaf);
      paragraph.kids.push(leaf.node);
    }
    // A paragraph without text has the style of its mark.
    const mark = (child(properties, "w:rPr")?.kids ?? []).filter((kid) => !isElement(kid) || !(CHANGE_KIND[kid.name] || kid.name === "w:rPrChange"));
    const hidden = mark.some((kid) => isElement(kid) && kid.name === "w:vanish" && !/^(?:0|false|off)$/.test(attribute(kid, "w:val") ?? ""));
    for (const leaf of [...alone, ...segments.filter((segment) => !segment.text).flatMap((segment) => segment.tokens)]) {
      this.tokens[leaf.node.token!].empty = hidden ? "hidden" : "shown";
      leaf.node.kids[0] = element("w:rPr", "", [...mark.filter((kid) => !isElement(kid) || kid.name !== "w:vanish"), element("w:vanish")]);
    }
    return [paragraph];
  }
}

function contentKind(node: XmlElement): Leaf["kind"] | null {
  if (OBJECT_CONTENT.has(node.name)) return "object";
  if (node.name === "mc:AlternateContent") return contains(node, OBJECT_CONTENT) ? "object" : "text";
  if (node.name === "w:br" && /^(?:page|column)$/.test(attribute(node, "w:type") ?? "")) return "break";
  if (node.name === "w:t") return node.kids.length ? "text" : null;
  return TEXT_CONTENT.test(node.name) ? "text" : null;
}
const runKind = (run: XmlElement) => {
  const kinds = elements(run).map(contentKind);
  return kinds.find((kind) => kind === "object" || kind === "break") ?? kinds.find(Boolean) ?? null;
};

/** A run whose pictures and page breaks each stand in a run of their own. */
function splitRun(run: XmlElement): XmlNode[] {
  const kinds = elements(run).map(contentKind).filter(Boolean);
  if (kinds.length < 2 || !kinds.some((kind) => kind === "object" || kind === "break")) return [run];
  const properties = child(run, "w:rPr");
  const parts: XmlNode[][] = [[]];
  for (const kid of run.kids) {
    if (kid === properties) continue;
    const kind = isElement(kid) ? contentKind(kid) : null;
    if (kind === "object" || kind === "break") parts.push([kid], []);
    else parts[parts.length - 1].push(kid);
  }
  return parts.filter((kids) => kids.length).map((kids) => ({ ...run, closed: false, kids: properties ? [properties, ...kids] : kids }));
}

// ---- Reading: from tokens to comments and suggestions -----------------------------

type Spot = { place: Place; block: Block; offset: number; order: number };

/** Word writes local time and calls it UTC. */
const localTime = (date: string | undefined) => { const time = date ? Date.parse(date.replace(/(?:Z|[+-]\d\d:?\d\d)$/, "")) : NaN; return Number.isFinite(time) ? time : 0; };

const COMMENT_STYLE: Style = { fontFamily: "Calibri, Carlito, sans-serif", fontSizePx: 14, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" };
const LOCAL_AUTHOR_ID = "local-user";
const NO_NAME = "Unknown author";

const startOf = (block: Block): Position => ({ blockId: block.id, offset: 0 });
const structural = (type: string, block: Block, details: Partial<Structural> = {}): Pick<Suggestion, "kind" | "anchor" | "structural"> => ({
  kind: "structural",
  anchor: { start: startOf(block), end: startOf(block) },
  structural: { op: { type }, inverse: { type }, blockId: block.id, ...details },
});

/** Whether all text of the paragraph is covered by suggestions of one kind (an empty paragraph is). */
export function coveredBy(kind: "insert" | "delete", paragraph: Paragraph, suggestions: Suggestion[]) {
  const length = textOf(paragraph).length;
  const ranges = suggestions.filter((item) => item.kind === kind && item.anchor.start.blockId === paragraph.id && item.anchor.end.blockId === paragraph.id)
    .map((item) => [item.anchor.start.offset, item.anchor.end.offset]).sort((left, right) => left[0] - right[0]);
  let reached = 0;
  for (const [start, end] of ranges) if (start <= reached) reached = Math.max(reached, end);
  return reached >= length;
}

/**
 * Takes the tokens out of the imported document (which is changed in place) and returns
 * what they stood for. Throws when a deletion lost one of its ends: its text would turn
 * into ordinary text.
 */
export function adoptReview(document: unknown, reader: ReviewReader, localAuthor = ""): Review {
  const doc = document as Doc;
  const pattern = tokenPattern(reader.pair);
  const spots = new Map<number, Spot>();
  const styles = new Map<number, Style>();
  const extra: Array<[Block[], Block]> = [];
  let order = 0;
  forEachList(doc, (place) => {
    const { blocks } = place;
    blocks.forEach((block, index) => {
      if (block.kind !== "paragraph" || !block.runs.some((run) => run.text.includes(reader.pair[0]))) return;
      const found: Array<{ token: number; offset: number }> = [];
      const runs: Run[] = [];
      let offset = 0;
      let cut = false;
      let first: Style | null = null;
      const keep = (text: string, style: Style) => {
        const last = runs[runs.length - 1];
        if (!text) return;
        if (cut && last && sameStyle(last.style, style)) last.text += text;
        else runs.push({ text, style });
        cut = false;
        offset += text.length;
      };
      for (const run of block.runs) {
        let at = 0;
        for (const match of run.text.matchAll(pattern)) {
          keep(run.text.slice(at, match.index), run.style);
          at = match.index + match[0].length;
          found.push({ token: Number(match[1]), offset });
          styles.set(Number(match[1]), run.style);
          first ??= run.style;
          cut = true;
        }
        keep(run.text.slice(at), run.style);
      }
      const tokens = found.map((item) => ({ ...item, details: reader.tokens[item.token] }));
      if (!runs.length) {
        const style = { ...first! };
        if (tokens.some((item) => item.details.empty === "hidden")) style.hidden = true;
        else delete style.hidden;
        runs.push({ text: "", style });
      }
      block.runs = runs;
      const only = tokens.some((item) => item.details.alone !== undefined || item.details.type === "shadow");
      let used = false;
      for (const item of tokens) {
        const { place: behind = 0, alone } = item.details;
        const target = alone !== undefined ? blocks[index - Math.max(alone, 1)] : blocks[index + behind];
        const isObject = target && target.kind !== "paragraph" && target.kind !== "table";
        order += 1;
        if (isObject && (alone !== undefined || behind)) spots.set(item.token, { place, block: target, offset: alone ? 0 : alone === 0 || behind > 0 ? 1 : 0, order });
        else {
          spots.set(item.token, { place, block, offset: item.offset, order });
          used ||= item.details.type !== "shadow";
        }
      }
      if (only && !used && !block.style.sectionBreak) extra.push([blocks, block]);
    });
  });
  for (const [blocks, block] of extra) if (blocks.length > 1) blocks.splice(blocks.indexOf(block), 1);

  const identity = (name: string) => authorIdentity(name || NO_NAME, localAuthor && name === localAuthor ? LOCAL_AUTHOR_ID : `docx:${name}`);
  const suggestions: Suggestion[] = [];
  const suggest = (author: string, date: string | undefined, item: Pick<Suggestion, "kind" | "anchor"> & Partial<Suggestion>) => {
    suggestions.push({ id: `docx-change-${suggestions.length}`, author: identity(author), createdAt: localTime(date), docx: { author, date }, ...item });
  };
  const unkept = (kind: "formatting" | "other") => { reader.unkept[kind] += 1; };
  const byType = (type: Token["type"], key: "change" | "format", number: number) => tokenIndex.get(`${type} ${key} ${number}`);
  const tokenIndex = new Map<string, number>();
  reader.tokens.forEach((token, index) => {
    if ("change" in token) tokenIndex.set(`${token.type} change ${token.change}`, index);
    if ("format" in token) tokenIndex.set(`${token.type} format ${token.format}`, index);
  });
  const spotOf = (type: Token["type"], key: "change" | "format", number: number) => spots.get(byType(type, key, number) ?? -1);

  /** The text ranges and objects between two places of one list. */
  const between = (start: Spot, end: Spot) => {
    const { blocks } = start.place;
    const [first, last] = [blocks.indexOf(start.block), blocks.indexOf(end.block)];
    const texts: Array<{ block: Paragraph; from: number; to: number }> = [];
    const objects: Block[] = [];
    if (start.place.blocks !== end.place.blocks) return { texts, objects };
    for (let index = first; index <= last && index >= 0; index += 1) {
      const block = blocks[index];
      if (block.kind === "paragraph") {
        const from = index === first ? start.offset : 0;
        const to = index === last ? end.offset : textOf(block).length;
        if (to > from) texts.push({ block, from, to });
      } else if ((index !== first || start.offset === 0) && (index !== last || end.offset === 1)) objects.push(block);
    }
    return { texts, objects };
  };

  reader.changes.forEach((change, number) => {
    const start = spotOf("start", "change", number);
    const end = spotOf("end", "change", number);
    if (byType("start", "change", number) === undefined) return;
    if (!start || !end) {
      if (change.kind === "delete" && (start || end)) throw new Error("A deleted passage could not be placed.");
      unkept("other");
      return;
    }
    if (!start.place.editable) { if (change.kind === "delete") throw new Error("A deleted passage lies where it cannot be edited."); unkept("other"); return; }
    const { texts, objects } = between(start, end);
    for (const { block, from, to } of texts) {
      const last = suggestions[suggestions.length - 1];
      // Word cuts a change at every link, bookmark and comment.
      if (last?.kind === change.kind && last.docx!.author === change.author && last.docx!.date === change.date && last.anchor.end.blockId === block.id && last.anchor.end.offset === from) last.anchor = { start: last.anchor.start, end: { blockId: block.id, offset: to } };
      else suggest(change.author, change.date, { kind: change.kind, anchor: { start: { blockId: block.id, offset: from }, end: { blockId: block.id, offset: to } } });
    }
    for (const block of objects) suggest(change.author, change.date, change.kind === "insert" ? structural("insertBlock", block) : structural("removeBlock", block, { pending: true }));
  });

  reader.formats.forEach(({ author, date, shadow }, number) => {
    const start = spotOf("formatStart", "format", number);
    const end = spotOf("formatEnd", "format", number);
    const [before, after] = (["old", "new"] as const).map((side) => styles.get(reader.tokens.findIndex((token) => token.type === "shadow" && token.shadow === shadow && token.side === side)));
    const changed = before && after ? differences(before, after) : { patch: {}, inverse: {} };
    const texts = start && end && start.place.editable ? between(start, end).texts : [];
    if (!texts.length || !Object.keys(changed.patch).length) { if (!start || texts.length) unkept("formatting"); return; }
    for (const { block, from, to } of texts) {
      const last = suggestions[suggestions.length - 1];
      if (last?.kind === "format" && last.docx!.author === author && last.docx!.date === date && last.anchor.end.blockId === block.id && last.anchor.end.offset === from && same(last.patch, changed.patch) && same(last.inverse, changed.inverse)) last.anchor = { start: last.anchor.start, end: { blockId: block.id, offset: to } };
      else suggest(author, date, { kind: "format", anchor: { start: { blockId: block.id, offset: from }, end: { blockId: block.id, offset: to } }, ...changed });
    }
  });

  const rows = new Map<Table, Array<{ change: Change; cellId: string; row: number }>>();
  reader.changes.forEach((change, number) => {
    const spot = spotOf("row", "change", number);
    if (byType("row", "change", number) === undefined) return;
    const { table, row, cell } = spot?.place ?? {};
    if (!table || !cell || row === undefined) unkept("other");
    else rows.set(table, [...(rows.get(table) ?? []), { change, cellId: cell.id, row }]);
  });
  for (const [table, changed] of rows) {
    const [{ change }] = changed;
    if (new Set(changed.map((item) => item.row)).size === table.rows.length && changed.every((item) => item.change.kind === change.kind && item.change.author === change.author)) {
      suggest(change.author, change.date, change.kind === "insert" ? structural("insertBlock", table) : structural("removeBlock", table, { pending: true }));
    } else {
      for (const { change: { kind, author, date }, cellId } of changed) suggest(author, date, kind === "insert" ? structural("insertTableRow", table, { cellId }) : structural("removeTableRow", table, { cellId, pending: true }));
    }
  }

  // Paragraph marks: what they join or part depends on the block after them, so the last come first.
  const added = new Set<Block>();
  [...reader.changes.entries()].reverse().forEach(([number, change]) => {
    const spot = spotOf("mark", "change", number);
    if (byType("mark", "change", number) === undefined) return;
    if (!spot || !spot.place.editable) { unkept("other"); return; }
    if (spot.block.kind !== "paragraph") return; // Its picture or equation has a suggestion of its own.
    const { blocks } = spot.place;
    // Blocks that come or go with the same decision do not part two paragraphs.
    const passed = change.kind === "insert" ? "insertBlock" : "removeBlock";
    let at = blocks.indexOf(spot.block) + 1;
    while (at < blocks.length && blocks[at].kind !== "paragraph" && suggestions.some((item) => item.structural?.blockId === blocks[at].id && item.structural.op.type === passed)) at += 1;
    const next = blocks[at];
    // The last mark in a cell is the end of the cell; it goes with the row.
    const atCellEnd = !next && Boolean(spot.place.cell);
    if (change.kind === "insert") {
      if (next?.kind === "paragraph" && !added.has(next)) suggest(change.author, change.date, structural("splitParagraph", next));
      else if (blocks.length > 1 && coveredBy("insert", spot.block, suggestions)) { added.add(spot.block); suggest(change.author, change.date, structural("insertBlock", spot.block)); }
      else if (!atCellEnd) unkept("other");
    } else if (!atCellEnd || (blocks.length > 1 && coveredBy("delete", spot.block, suggestions))) suggest(change.author, change.date, structural("mergeParagraphs", spot.block, { pending: true }));
  });

  const threads: Thread[] = [];
  const byThread = new Map<string, FileComment[]>();
  for (const comment of reader.comments.values()) {
    const root = firstComment(reader.comments, comment.id);
    byThread.set(root, [...(byThread.get(root) ?? []), comment]);
  }
  for (const [root, comments] of byThread) {
    const ends = (type: "commentStart" | "commentEnd") => reader.tokens.flatMap((token, index) => (token.type === type && token.comment === root ? [index] : []));
    const [starts, stops] = [ends("commentStart"), ends("commentEnd")];
    if (!starts.length && !stops.length) continue; // Word does not show a comment without a place either.
    const top: Spot = { place: { blocks: doc.blocks, where: "body", editable: true }, block: doc.blocks[0], offset: 0, order: 0 };
    const start = starts.map((index) => spots.get(index)).find(Boolean) ?? stops.map((index) => spots.get(index)).find(Boolean) ?? top;
    const stop = stops.map((index) => spots.get(index)).filter(Boolean).at(-1) ?? start;
    const end = stop.order < start.order ? start : stop;
    comments.sort((left, right) => Number(right.id === root) - Number(left.id === root));
    threads.push({
      id: `docx-comment-${root}`,
      anchor: { start: { blockId: start.block.id, offset: start.offset }, end: { blockId: end.block.id, offset: end.offset } },
      status: comments[0].done ? "resolved" : "open",
      comments: comments.map(({ id, details }) => ({
        id: `docx-comment-${root}-${id}`, author: identity(details.author), body: [{ text: details.text ?? "", style: COMMENT_STYLE }],
        createdAt: details.dateUtc && Number.isFinite(Date.parse(details.dateUtc)) ? Date.parse(details.dateUtc) : localTime(details.date), docx: details,
      })),
    });
  }
  const numbers = readingOrder(doc);
  const at = (item: Suggestion | Thread) => numbers.get(("structural" in item && item.structural?.cellId) || item.anchor.start.blockId) ?? 0;
  const offset = (item: Suggestion | Thread) => ("structural" in item && item.structural?.op.type === "mergeParagraphs" ? Infinity : item.anchor.start.offset);
  const inOrder = (left: Suggestion | Thread, right: Suggestion | Thread) => at(left) - at(right) || (offset(left) < offset(right) ? -1 : Number(offset(left) > offset(right)));
  return { docId: "local", baseVersion: 0, suggestions: suggestions.sort(inOrder), threads: threads.sort(inOrder) };
}

// ---- Writing: tokens in a copy of the document ------------------------------------

type Author = { author: string; date?: string };
/** "whole": of a whole block or row; changes of single words in it have their own. */
type Mark = { kind: Change["kind"]; whole?: boolean } & Author;
type ExportToken =
  | { type: "commentStart" | "commentEnd"; thread: number }
  | { type: "start" | "end" | "mark" | "row"; change: number }
  | { type: "format"; change: number; shadow: number } | { type: "formatEnd" }
  | { type: "shadow"; shadow: number }
  | { type: "empty" }
  /** Stands before a picture, text box or equation: what to put before and after it, and what happened to it. */
  | { type: "object"; before: number[]; after: number[]; changes: number[] };
export type ReviewPlan = { pair: [string, string]; tokens: ExportToken[]; changes: Mark[]; formats: Author[]; threads: Thread[]; /** Suggestions that no Word markup exists for. */ unsaved: number };

const nameOf = (author: AuthorIdentity, details?: FileDetails) => details?.author ?? authorDisplayName(author);
const two = (number: number) => String(number).padStart(2, "0");
/** Local time that calls itself UTC, as Word writes it. */
const wordDate = (time: number) => { const date = new Date(time); return `${date.getFullYear()}-${two(date.getMonth() + 1)}-${two(date.getDate())}T${two(date.getHours())}:${two(date.getMinutes())}:${two(date.getSeconds())}Z`; };
const dateOf = (createdAt: number, details?: FileDetails) => (details ? details.date : wordDate(createdAt));
const PAGE_TOKEN = /\{(?:page(?::(?:roman|Roman|alpha|Alpha))?|pages)\}/g;
const NOT_TEXT = ["link", "equation", "symbol", "footnoteRef", "endnoteRef", "fieldId", "hidden", "runBorder"];
const plain = (style: Style): Style => { const next = { ...style }; for (const key of NOT_TEXT) delete next[key]; return next; };

/** The document with its comments and suggestions as tokens in the text; null when it has none. */
export function markForExport(document: unknown, review: Review): { document: Doc; plan: ReviewPlan } | null {
  const doc = document as Doc;
  if (!review.suggestions.length && !review.threads.length) return null;
  const places = new Map<string, { place: Place; index: number }>();
  const texts: string[] = [];
  forEachList(doc, (place) => place.blocks.forEach((block, index) => {
    if (!places.has(block.id)) places.set(block.id, { place, index });
    if (block.kind === "paragraph") texts.push(textOf(block));
  }));
  const order = readingOrder(doc);

  const plan: ReviewPlan = { pair: unusedPair(texts), tokens: [], changes: [], formats: [], threads: [], unsaved: 0 };
  const token = (item: ExportToken) => plan.tokens.push(item) - 1;
  const change = (kind: Change["kind"], item: Suggestion) => plan.changes.push({ kind, author: nameOf(item.author, item.docx), date: dateOf(item.createdAt, item.docx) }) - 1;
  /** Tokens by place. Ends come before starts, so that neighbours do not overlap. */
  const points = new Map<string, Array<{ offset: number; rank: number; token: number }>>();
  const objects = new Map<string, Extract<ExportToken, { type: "object" }>>();
  const put = (block: Block, offset: number, rank: number, item: ExportToken) => {
    if (block.kind === "paragraph") points.set(block.id, [...(points.get(block.id) ?? []), { offset: Math.min(Math.max(0, offset), textOf(block).length), rank, token: token(item) }]);
    else objectOf(block)[offset ? "after" : "before"].push(token(item));
  };
  const objectOf = (block: Block) => {
    let known = objects.get(block.id);
    if (!known) objects.set(block.id, known = { type: "object", before: [], after: [], changes: [] });
    return known;
  };
  const range = (block: Paragraph, from: number, to: number, index: number) => {
    if (to <= from) return;
    put(block, from, 3, { type: "start", change: index });
    put(block, to, 0, { type: "end", change: index });
  };
  const markOf = (block: Paragraph, index: number) => put(block, textOf(block).length, 4, { type: "mark", change: index });
  const rowMark = (row: Row, index: number) => {
    const home = row.cells.flatMap((cell) => cell.blocks).find((block) => block.kind === "paragraph");
    if (home) put(home, 0, 4, { type: "row", change: index });
    else plan.unsaved += 1;
    for (const cell of row.cells) for (const block of cell.blocks) cover(block, index);
  };
  const cover = (block: Block, index: number) => {
    plan.changes[index].whole = true;
    if (block.kind === "paragraph") {
      range(block, 0, textOf(block).length, index);
      markOf(block, index);
    } else if (block.kind === "table") block.rows.forEach((row) => rowMark(row, index));
    else objectOf(block).changes.push(index);
  };
  /** The parts of an anchor, one for every paragraph it touches. */
  const parts = (anchor: Anchor) => {
    const [start, end] = [places.get(anchor.start.blockId), places.get(anchor.end.blockId)];
    if (!start || !end || start.place.blocks !== end.place.blocks) return [];
    return start.place.blocks.slice(start.index, end.index + 1).flatMap((block, index, all) => (block.kind === "paragraph"
      ? [{ block, from: index ? 0 : anchor.start.offset, to: index === all.length - 1 ? anchor.end.offset : textOf(block).length }] : []));
  };

  const shadows: Style[] = [];
  for (const item of review.suggestions) {
    if (item.kind === "insert" || item.kind === "delete") {
      const index = change(item.kind, item);
      for (const { block, from, to } of parts(item.anchor)) range(block, from, to, index);
    } else if (item.kind === "format" && item.inverse) {
      const index = plan.formats.push({ author: nameOf(item.author, item.docx), date: dateOf(item.createdAt, item.docx) }) - 1;
      for (const { block, from, to } of parts(item.anchor)) {
        let at = 0;
        for (const run of block.runs) {
          const [first, last] = [Math.max(from, at), Math.min(to, at + run.text.length)];
          at += run.text.length;
          if (last <= first) continue;
          const before = plain({ ...run.style, ...item.inverse });
          const known = shadows.findIndex((style) => sameStyle(style, before));
          put(block, first, 2, { type: "format", change: index, shadow: known < 0 ? shadows.push(before) - 1 : known });
          put(block, last, 1, { type: "formatEnd" });
        }
      }
    } else if (item.structural) {
      const { op, blockId, pending, cellId } = item.structural;
      const known = places.get(blockId);
      const block = known?.place.blocks[known.index];
      const table = block?.kind === "table" ? block : undefined;
      let before = (known?.index ?? 0) - 1;
      while (known && before >= 0 && review.suggestions.some((entry) => entry.structural?.op.type === "insertBlock" && entry.structural.blockId === known.place.blocks[before].id)) before -= 1;
      const previous = known?.place.blocks[before];
      const row = table?.rows.find((entry) => entry.cells.some((cell) => cell.id === cellId));
      if (op.type === "splitParagraph" && previous?.kind === "paragraph") markOf(previous, change("insert", item));
      else if (op.type === "mergeParagraphs" && pending && block?.kind === "paragraph") markOf(block, change("delete", item));
      else if (op.type === "insertBlock" && block) cover(block, change("insert", item));
      else if (op.type === "removeBlock" && pending && block) cover(block, change("delete", item));
      else if (op.type === "insertTableRow" && row) rowMark(row, change("insert", item));
      else if (op.type === "removeTableRow" && pending && row) rowMark(row, change("delete", item));
      else plan.unsaved += 1;
    } else plan.unsaved += 1;
  }

  // Comments. Word has none in headers and footers; those go to the start of the text.
  const paragraphs = (blocks: Block[]): Paragraph[] => blocks.flatMap((block) => (block.kind === "paragraph" ? [block] : block.kind === "table" ? block.rows.flatMap((row) => row.cells.flatMap((cell) => paragraphs(cell.blocks))) : []));
  const place = (position: Position, end: boolean): Position => {
    const known = places.get(position.blockId);
    const body = paragraphs(doc.blocks);
    if (known && BANDS.includes(known.place.where)) return { blockId: (body[0] ?? doc.blocks[0]).id, offset: 0 };
    const block = known?.place.blocks[known.index];
    if (block?.kind === "table") { const inside = paragraphs([block]); return end ? { blockId: inside.at(-1)!.id, offset: Infinity } : { blockId: inside[0].id, offset: 0 }; }
    return known ? position : { blockId: (body.at(-1) ?? doc.blocks[0]).id, offset: Infinity };
  };
  for (const thread of review.threads) {
    if (!thread.comments.length) continue;
    let [start, end] = [place(thread.anchor.start, false), place(thread.anchor.end, true)];
    const [from, to] = [places.get(start.blockId)!, places.get(end.blockId)!];
    if (order.get(start.blockId)! > order.get(end.blockId)! || (from === to && start.offset > end.offset)) [start, end] = [end, start];
    const index = plan.threads.push(thread) - 1;
    const point = start.blockId === end.blockId && start.offset === end.offset;
    const block = (position: Position) => { const { place: { blocks }, index: at } = places.get(position.blockId)!; return blocks[at]; };
    put(block(start), start.offset, point ? 1.5 : 2.5, { type: "commentStart", thread: index });
    put(block(end), end.offset, point ? 1.5 : 0.5, { type: "commentEnd", thread: index });
  }

  const tokenRun = (index: number, style: Style, sdtPath?: string[]): Run => {
    const next = plain(style);
    delete next.sdtPath;
    if (sdtPath?.length) next.sdtPath = sdtPath;
    return { text: tokenText(plan.pair, index), style: next };
  };
  const withTokens = (block: Paragraph, band: boolean): Paragraph => {
    const list = points.get(block.id);
    if (!list) return block;
    const text = textOf(block);
    if (!text && !block.runs.some((run) => run.style.footnoteRef || run.style.endnoteRef)) {
      const style = block.runs[0]?.style ?? COMMENT_STYLE;
      const items = [...list].sort((left, right) => left.rank - right.rank).map((item) => item.token);
      return { ...block, runs: [...items, token({ type: "empty" })].map((index) => ({ text: tokenText(plan.pair, index), style })) };
    }
    // Places the engine cannot split: note numbers, symbols, equations, fields and page numbers.
    const solid: Array<[number, number]> = [];
    let at = 0;
    block.runs.forEach((run, index) => {
      const field = run.style.fieldId;
      if (field && block.runs[index - 1]?.style.fieldId === field && solid.length) solid[solid.length - 1][1] = at + run.text.length;
      else if (field || run.style.footnoteRef || run.style.endnoteRef || run.style.symbol || run.style.equation) solid.push([at, at + run.text.length]);
      else if (band) for (const match of run.text.matchAll(PAGE_TOKEN)) solid.push([at + match.index, at + match.index + match[0].length]);
      at += run.text.length;
    });
    const items = list.map((item) => {
      const inside = solid.find(([start, end]) => item.offset > start && item.offset < end);
      return inside ? { ...item, offset: item.rank >= 1.5 ? inside[0] : inside[1] } : item;
    }).sort((left, right) => left.offset - right.offset || left.rank - right.rank || left.token - right.token);
    const runs: Run[] = [];
    const shared = (left?: string[], right?: string[]) => { const common: string[] = []; while (left && right && common.length < left.length && left[common.length] === right[common.length]) common.push(left[common.length]); return common; };
    let next = 0;
    let path: string[] | undefined;
    at = 0;
    for (const run of block.runs) {
      let from = 0;
      while (next < items.length && items[next].offset < at + run.text.length) {
        const cut = items[next].offset - at;
        if (cut > from) runs.push({ ...run, text: run.text.slice(from, cut) });
        from = cut;
        runs.push(tokenRun(items[next].token, run.style, shared(cut ? run.style.sdtPath : path, run.style.sdtPath)));
        next += 1;
      }
      if (run.text.length > from || !run.text) runs.push(from ? { ...run, text: run.text.slice(from) } : run);
      at += run.text.length;
      path = run.style.sdtPath;
    }
    for (; next < items.length; next += 1) runs.push(tokenRun(items[next].token, block.runs[block.runs.length - 1].style));
    return { ...block, runs };
  };

  const base: Style = plain(paragraphs(doc.blocks)[0]?.runs[0]?.style ?? COMMENT_STYLE);
  const paragraph = (runs: Run[], beside?: Block): Paragraph => ({
    kind: "paragraph", id: `review-${plan.tokens.length}`, revision: 0, runs,
    style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
    ...(beside?.sdtPath ? { sdtPath: beside.sdtPath } : {}), ...(beside?.fieldId ? { fieldId: beside.fieldId } : {}),
  });
  const copy = (blocks: Block[], band: boolean): Block[] => blocks.flatMap((block): Block[] => {
    if (block.kind === "paragraph") return [withTokens(block, band)];
    if (block.kind === "table") return [{ ...block, rows: block.rows.map((row) => ({ ...row, cells: row.cells.map((cell) => ({ ...cell, blocks: copy(cell.blocks, band) })) })) }];
    const shape = block.kind === "shape" ? shapeCopy(block, band) : block;
    const object = objects.get(block.id);
    return object ? [paragraph([tokenRun(token(object), base)], block), shape] : [shape];
  });
  const shapeCopy = <T extends ShapeLike>(shape: T, band: boolean): T => ({
    ...shape,
    ...(shape.text ? { text: { ...shape.text, blocks: copy(shape.text.blocks, band) as Paragraph[] } } : {}),
    ...(shape.group ? { group: { ...shape.group, children: shape.group.children.map((member) => ({ ...member, shape: shapeCopy(member.shape, band) })) } } : {}),
  });
  const notes = (from?: Record<string, Paragraph[]>) => from && Object.fromEntries(Object.entries(from).map(([id, blocks]) => [id, copy(blocks, false) as Paragraph[]]));
  const section = { ...doc.section };
  for (const band of BANDS) if (Array.isArray(section[band])) section[band] = copy(section[band] as Block[], true);
  const blocks = copy(doc.blocks, false);
  if (shadows.length) blocks.push(paragraph(shadows.map((style, shadow) => ({ text: tokenText(plan.pair, token({ type: "shadow", shadow })), style }))));
  return {
    document: { ...doc, section, blocks, ...(doc.footnotes ? { footnotes: notes(doc.footnotes) } : {}), ...(doc.endnotes ? { endnotes: notes(doc.endnotes) } : {}) },
    plan,
  };
}

// ---- Writing: from tokens to Word's markup ----------------------------------------

const RELATIONSHIPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MICROSOFT = "http://schemas.microsoft.com/office";
const COMMENT_PARTS = {
  comments: { file: "comments.xml", type: `${RELATIONSHIPS}/comments` },
  commentsExtended: { file: "commentsExtended.xml", type: `${MICROSOFT}/2011/relationships/commentsExtended` },
  commentsIds: { file: "commentsIds.xml", type: `${MICROSOFT}/2016/09/relationships/commentsIds` },
  commentsExtensible: { file: "commentsExtensible.xml", type: `${MICROSOFT}/2018/08/relationships/commentsExtensible` },
  people: { file: "people.xml", type: `${MICROSOFT}/2011/relationships/people` },
} as const;
const NAMESPACES: Record<string, string> = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  r: RELATIONSHIPS,
  w14: `${MICROSOFT}/word/2010/wordml`,
  w15: `${MICROSOFT}/word/2012/wordml`,
  w16cid: `${MICROSOFT}/word/2016/wordml/cid`,
  w16cex: `${MICROSOFT}/word/2018/wordml/cex`,
};
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
/** The attributes of a part's first element, with these namespaces declared; Word 2007 may skip all but the first two. */
function rootAttributes(names: string[], from = "") {
  let attrs = from;
  for (const name of names) if (!new RegExp(`\\sxmlns:${name}\\s*=`).test(attrs)) attrs += ` xmlns:${name}="${NAMESPACES[name]}"`;
  const optional = names.filter((name) => /^w1/.test(name));
  const known = /(\smc:Ignorable\s*=\s*)(["'])([^"']*)\2/.exec(attrs);
  if (!known) return optional.length ? `${attrs} mc:Ignorable="${optional.join(" ")}"` : attrs;
  const all = [...new Set([...known[3].split(/\s+/).filter(Boolean), ...optional])].join(" ");
  return attrs.replace(known[0], () => `${known[1]}"${all}"`);
}

const authorAttributes = (author: Author, id: number) => `w:id="${id}" w:author="${quoted(author.author)}"${author.date ? ` w:date="${quoted(author.date)}"` : ""}`;
const CHANGE_ELEMENT = { insert: "w:ins", delete: "w:del" } as const;

/** Replaces the tokens of one story. */
class StoryWriter {
  private plan: ReviewPlan;
  private shadows: Map<number, XmlNode[]>;
  private nextId: () => number;
  private commentIds: number[][];
  private pattern: RegExp;
  private row: number[] = [];

  constructor(plan: ReviewPlan, shadows: Map<number, XmlNode[]>, nextId: () => number, commentIds: number[][]) {
    this.plan = plan;
    this.shadows = shadows;
    this.nextId = nextId;
    this.commentIds = commentIds;
    this.pattern = tokenPattern(plan.pair);
  }

  private tokensOf(run: XmlElement): number[] | null {
    if (run.name !== "w:r") return null;
    const text = collect(run, "w:t").map(plainText).join("");
    if (!text.startsWith(this.plan.pair[0])) return null;
    return [...text.matchAll(this.pattern)].map((match) => Number(match[1]));
  }

  private mark(properties: XmlElement, changes: number[]) {
    const added = (["insert", "delete"] as const).flatMap((kind) => {
      const index = changes.find((item) => this.plan.changes[item].kind === kind);
      return index === undefined ? [] : [element(CHANGE_ELEMENT[kind], authorAttributes(this.plan.changes[index], this.nextId()))];
    });
    properties.closed = false;
    return added;
  }

  /** Marks the end of the paragraph as inserted or deleted. */
  private markParagraph(paragraph: XmlElement, changes: number[], style?: XmlNode[]) {
    if (!changes.length && !style) return;
    let properties = child(paragraph, "w:pPr");
    if (!properties) paragraph.kids.unshift(properties = element("w:pPr"));
    properties.closed = false;
    let runStyle = child(properties, "w:rPr");
    if (!runStyle) {
      runStyle = element("w:rPr");
      const later = properties.kids.findIndex((kid) => isElement(kid) && /^w:(?:sectPr|pPrChange)$/.test(kid.name));
      properties.kids.splice(later < 0 ? properties.kids.length : later, 0, runStyle);
    }
    if (style) runStyle.kids = style;
    runStyle.kids.unshift(...this.mark(runStyle, changes));
    runStyle.closed = !runStyle.kids.length;
  }

  blocks(node: XmlElement) {
    let object: Extract<ExportToken, { type: "object" }> | null = null;
    node.kids = node.kids.flatMap((kid): XmlNode[] => {
      if (!isElement(kid)) return [kid];
      if (kid.name === "w:p") {
        const beside = object;
        object = null;
        const result = this.paragraph(kid, beside);
        object = result.object;
        // A field that begins at a picture keeps the paragraph it was given.
        return result.object && !elements(kid).some((inner) => inner.name === "w:r") ? [] : [kid];
      }
      if (kid.name === "w:tr") {
        const outer = this.row;
        this.row = [];
        this.blocks(kid);
        if (this.row.length) {
          let properties = child(kid, "w:trPr");
          if (!properties) {
            properties = element("w:trPr");
            kid.kids.splice(kid.kids.findIndex((inner) => isElement(inner) && inner.name === "w:tblPrEx") + 1, 0, properties);
          }
          properties.kids.push(...this.mark(properties, this.row));
        }
        this.row = outer;
      } else this.blocks(kid);
      return [kid];
    });
  }

  private commentMarks(token: Extract<ExportToken, { type: "commentStart" | "commentEnd" }>): XmlNode[] {
    const ids = this.commentIds[token.thread];
    if (token.type === "commentStart") return ids.map((id) => element("w:commentRangeStart", `w:id="${id}"`));
    return ids.flatMap((id) => [element("w:commentRangeEnd", `w:id="${id}"`), element("w:r", "", [element("w:commentReference", `w:id="${id}"`)])]);
  }

  private paragraph(paragraph: XmlElement, beside: Extract<ExportToken, { type: "object" }> | null) {
    const { plan } = this;
    const active = { insert: [...(beside?.changes ?? [])].filter((item) => plan.changes[item].kind === "insert"), delete: [...(beside?.changes ?? [])].filter((item) => plan.changes[item].kind === "delete") };
    const marks = [...(beside?.changes ?? [])];
    let format: Extract<ExportToken, { type: "format" }> | null = null;
    let style: XmlNode[] | undefined;
    let object: Extract<ExportToken, { type: "object" }> | null = null;

    const leaf = (node: XmlElement): XmlElement => {
      for (const content of collect(node, "w:txbxContent")) this.blocks(content);
      if (node.name !== "w:r") return node;
      let next = node;
      if (format) {
        const properties = child(node, "w:rPr") ?? element("w:rPr");
        const change = element("w:rPrChange", authorAttributes(plan.formats[format.change], this.nextId()), [element("w:rPr", "", this.shadows.get(format.shadow) ?? [])]);
        next = { ...node, kids: [{ ...properties, closed: false, kids: [...properties.kids, change] }, ...node.kids.filter((kid) => kid !== properties)] };
      }
      return active.delete.length ? { ...next, kids: textToDeleted(next.kids) } : next;
    };
    const inline = (kids: XmlNode[]): XmlNode[] => {
      const out: XmlNode[] = [];
      let wrapper = null as { key: string; inner: XmlElement } | null;
      for (const kid of kids) {
        const tokens = isElement(kid) ? this.tokensOf(kid) : null;
        if (tokens) {
          for (const index of tokens) {
            const token = plan.tokens[index];
            if (!token) continue;
            if (token.type === "start") active[plan.changes[token.change].kind].push(token.change);
            else if (token.type === "end") { const list = active[plan.changes[token.change].kind]; list.splice(list.indexOf(token.change), 1); }
            else if (token.type === "commentStart" || token.type === "commentEnd") { out.push(...this.commentMarks(token)); wrapper = null; }
            else if (token.type === "mark") marks.push(token.change);
            else if (token.type === "row") this.row.push(token.change);
            else if (token.type === "format") format = token;
            else if (token.type === "formatEnd") format = null;
            else if (token.type === "empty") style = child(kid as XmlElement, "w:rPr")?.kids ?? [];
            else if (token.type === "object") object = token;
          }
          continue;
        }
        if (!isElement(kid) || !/^(?:w:r|m:oMath|m:oMathPara)$/.test(kid.name)) {
          if (isElement(kid) && INLINE_CONTAINER.test(kid.name)) kid.kids = inline(kid.kids);
          out.push(kid);
          wrapper = null;
          continue;
        }
        const layers = [active.insert, active.delete].flatMap((list) => list.find((index) => !plan.changes[index].whole) ?? list[0] ?? []);
        const node = leaf(kid);
        if (!layers.length) { out.push(node); wrapper = null; continue; }
        const key = layers.join(" ");
        if (wrapper?.key === key) { wrapper.inner.kids.push(node); continue; }
        let inner: XmlElement | null = null;
        for (const index of layers) {
          const next = element(CHANGE_ELEMENT[plan.changes[index].kind], authorAttributes(plan.changes[index], this.nextId()));
          next.closed = false;
          if (inner) inner.kids.push(next); else out.push(next);
          inner = next;
        }
        inner!.kids.push(node);
        wrapper = { key, inner: inner! };
      }
      return out;
    };
    paragraph.kids = inline(paragraph.kids);
    if (beside) {
      const at = paragraph.kids.findIndex((kid) => isElement(kid) && kid.name === "w:pPr") + 1;
      const comments = (list: number[]) => list.flatMap((index) => this.commentMarks(plan.tokens[index] as Extract<ExportToken, { type: "commentStart" }>));
      paragraph.kids.splice(at, 0, ...comments(beside.before));
      paragraph.kids.push(...comments(beside.after));
      paragraph.closed = false;
    }
    this.markParagraph(paragraph, marks, style);
    return { object: object as Extract<ExportToken, { type: "object" }> | null };
  }
}

const hexId = (taken: Set<string>) => {
  let id = "";
  do id = (Math.floor(Math.random() * 0x7ffffffe) + 1).toString(16).toUpperCase().padStart(8, "0"); while (taken.has(id));
  taken.add(id);
  return id;
};

/** The file the engine wrote, with the tokens replaced and the comment parts added. */
export async function writeReview(written: Uint8Array, plan: ReviewPlan, original?: Uint8Array | null): Promise<Uint8Array> {
  const zip = await loadZip(written);
  const from = original ? await loadZip(original) : null;
  const text = async (archive: typeof zip | null, name: string) => await archive?.file(name)?.async("string") ?? null;
  const main = await mainPart((name) => text(zip, name));
  const fromMain = from ? await mainPart((name) => text(from, name)) : "";
  const sourceLinks = [...parseRelationships(await text(from, relationshipsPath(fromMain))).values()].filter((item) => !item.external);
  const sourcePart = (type: string) => { const link = sourceLinks.find((item) => item.type === type); return link ? resolveTarget(fromMain, link.target) : ""; };

  const stories = new Map<string, string>();
  for (const name of Object.keys(zip.files).filter((entry) => STORY_PART.test(entry))) stories.set(name, await text(zip, name) ?? "");
  let lastId = 0;
  const paragraphIds = new Set<string>();
  for (const xml of stories.values()) {
    for (const match of xml.matchAll(/\sw:id="(\d+)"/g)) lastId = Math.max(lastId, Number(match[1]));
    for (const match of xml.matchAll(/\sw14:paraId="([\dA-Fa-f]{8})"/g)) paragraphIds.add(match[1].toUpperCase());
  }
  let comments = 0;
  const commentIds = plan.threads.map((thread) => thread.comments.map(() => comments++));
  const shadows = new Map<number, XmlNode[]>();
  const trees = [...stories].filter(([, xml]) => xml.includes(plan.pair[0])).map(([name, xml]) => ({ name, tree: parseXmlTree(xml) }));
  const pattern = tokenPattern(plan.pair);
  for (const { tree } of trees) {
    const body = child(child(tree, "w:document"), "w:body");
    if (!body) continue;
    body.kids = body.kids.filter((kid) => {
      if (!isElement(kid) || kid.name !== "w:p") return true;
      let found = false;
      for (const run of collect(kid, "w:r")) for (const match of collect(run, "w:t").map(plainText).join("").matchAll(pattern)) {
        const token = plan.tokens[Number(match[1])];
        if (token?.type !== "shadow") continue;
        shadows.set(token.shadow, child(run, "w:rPr")?.kids ?? []);
        found = true;
      }
      return !found;
    });
  }
  for (const { name, tree } of trees) {
    new StoryWriter(plan, shadows, () => (lastId += 1), commentIds).blocks(tree);
    zip.file(name, writeXmlTree(tree), { createFolders: false });
  }

  let types = await text(zip, "[Content_Types].xml") ?? "";
  let links = await text(zip, relationshipsPath(main)) ?? "";
  const folder = main.slice(0, main.lastIndexOf("/") + 1);
  const addPart = (part: keyof typeof COMMENT_PARTS, xml: string) => {
    const { file, type } = COMMENT_PARTS[part];
    let number = 1;
    while (links.includes(`"review${number}"`)) number += 1;
    zip.file(`${folder}${file}`, xml, { createFolders: false });
    links = links.replace(/<\/Relationships>\s*$/, () => `<Relationship Id="review${number}" Type="${type}" Target="${file}"/></Relationships>`);
    types = types.replace(/<\/Types>\s*$/, () => `<Override PartName="/${folder}${file}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${part}+xml"/></Types>`);
  };

  if (comments) {
    const sourceName = sourcePart(COMMENT_PARTS.comments.type);
    const sourceXml = await text(from, sourceName);
    const sourceRoot = sourceXml ? child(parseXmlTree(sourceXml), "w:comments") : undefined;
    const durableIds = new Set<string>();
    const entries = { comments: "", extended: "", ids: "", extensible: "" };
    const taken = new Set<string>();
    plan.threads.forEach((thread, number) => {
      let parent = "";
      thread.comments.forEach((comment, index) => {
        const { docx } = comment;
        const body = comment.body.map((run) => run.text).join("");
        const node = docx?.xml && docx.text === body ? elements(parseXmlTree(docx.xml))[0] : newComment(comment, body);
        node.attrs = node.attrs.replace(/(^|\s)w:id\s*=\s*(["'])[^"']*\2/, (_whole, space: string) => `${space}w:id="${commentIds[number][index]}"`);
        const paragraphs = collect(node, "w:p");
        if (!paragraphs.length) { const empty = element("w:p"); node.kids.push(empty); node.closed = false; paragraphs.push(empty); }
        const last = paragraphs[paragraphs.length - 1];
        let paraId = attribute(last, "w14:paraId")?.toUpperCase();
        if (!paraId || taken.has(paraId) || !/^[\dA-F]{8}$/.test(paraId)) {
          paraId = hexId(paragraphIds);
          last.attrs = `${last.attrs.replace(/\sw14:paraId\s*=\s*(["'])[^"']*\1/, "")} w14:paraId="${paraId}"`;
        }
        taken.add(paraId);
        paragraphIds.add(paraId);
        if (!index) parent = paraId;
        const durableId = docx?.durableId && !durableIds.has(docx.durableId) ? docx.durableId : hexId(durableIds);
        durableIds.add(durableId);
        const utc = docx ? docx.dateUtc : new Date(comment.createdAt).toISOString().replace(/\.\d+/, "");
        entries.comments += writeXmlTree(node);
        entries.extended += `<w15:commentEx w15:paraId="${paraId}"${index ? ` w15:paraIdParent="${parent}"` : ""} w15:done="${thread.status === "resolved" ? 1 : 0}"/>`;
        entries.ids += `<w16cid:commentId w16cid:paraId="${paraId}" w16cid:durableId="${durableId}"/>`;
        if (utc) entries.extensible += `<w16cex:commentExtensible w16cex:durableId="${durableId}" w16cex:dateUtc="${quoted(utc)}"/>`;
      });
    });
    const part = (name: string, attrs: string, inner: string) => `${DECLARATION}<${name}${attrs}>${inner}</${name}>`;
    addPart("comments", part("w:comments", rootAttributes(["w", "mc", "r", "w14"], sourceRoot?.attrs), entries.comments));
    addPart("commentsExtended", part("w15:commentsEx", rootAttributes(["mc", "w15"]), entries.extended));
    addPart("commentsIds", part("w16cid:commentsIds", rootAttributes(["mc", "w16cid"]), entries.ids));
    if (entries.extensible) addPart("commentsExtensible", part("w16cex:commentsExtensible", rootAttributes(["mc", "w16cex"]), entries.extensible));

    // Pictures and links inside comments.
    const commentLinks = await text(from, relationshipsPath(sourceName));
    if (commentLinks && from) {
      const sourceTypes = await text(from, "[Content_Types].xml") ?? "";
      const tree = parseXmlTree(commentLinks);
      let number = 0;
      for (const link of collect(tree, "Relationship")) {
        const bytes = attribute(link, "TargetMode") === "External" ? null : await from.file(resolveTarget(sourceName, attribute(link, "Target") ?? ""))?.async("uint8array");
        if (!bytes) continue;
        const extension = /\.(\w+)$/.exec(attribute(link, "Target")!)?.[1] ?? "bin";
        do number += 1; while (zip.file(`${folder}media/comment${number}.${extension}`));
        zip.file(`${folder}media/comment${number}.${extension}`, bytes, { createFolders: false });
        link.attrs = link.attrs.replace(/(\sTarget\s*=\s*)(["'])[^"']*\2/, (_whole, name: string) => `${name}"media/comment${number}.${extension}"`);
        const declared = new RegExp(`<Default\\b[^>]*Extension\\s*=\\s*["']${extension}["'][^>]*>`, "i");
        const source = declared.exec(sourceTypes)?.[0];
        if (source && !declared.test(types)) types = types.replace(/<Types\b[^>]*>/, (open) => `${open}${source.replace(/\s*\/?>$/, "/>")}`);
      }
      zip.file(relationshipsPath(`${folder}comments.xml`), writeXmlTree(tree), { createFolders: false });
    }
  }

  const authors = new Set([...plan.changes, ...plan.formats, ...plan.threads.flatMap((thread) => thread.comments.map((comment) => ({ author: nameOf(comment.author, comment.docx) })))].map((item) => item.author).filter(Boolean));
  const sourcePeople = await text(from, sourcePart(COMMENT_PARTS.people.type));
  const people = sourcePeople ? child(parseXmlTree(sourcePeople), "w15:people") : undefined;
  for (const person of elements(people ?? element(""))) authors.delete(attributeText(person, "w15:author") ?? "");
  if (authors.size || people) {
    const added = [...authors].map((author) => `<w15:person w15:author="${quoted(author)}"><w15:presenceInfo w15:providerId="None" w15:userId="${quoted(author)}"/></w15:person>`).join("");
    addPart("people", `${DECLARATION}<w15:people${rootAttributes(["mc", "w15"], people?.attrs)}>${(people?.kids ?? []).map(writeXmlTree).join("")}${added}</w15:people>`);
  }
  zip.file(relationshipsPath(main), links, { createFolders: false });
  zip.file("[Content_Types].xml", types, { createFolders: false });
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

/** A comment written in Simple, or one whose text changed. */
function newComment(comment: Comment, body: string) {
  const author = nameOf(comment.author, comment.docx);
  const initials = comment.docx?.initials ?? author.split(/\s+/).map((word) => [...word][0] ?? "").join("").slice(0, 4).toUpperCase();
  const date = dateOf(comment.createdAt, comment.docx);
  const lines = body.split("\n").map((line, index) => element("w:p", "", [
    ...(index ? [] : [element("w:r", "", [element("w:annotationRef")])]),
    ...(line ? [element("w:r", "", line.split("\t").flatMap((part, at) => [...(at ? [element("w:tab")] : []), ...(part ? [element("w:t", 'xml:space="preserve"', [escapeText(part)])] : [])]))] : []),
  ]));
  return element("w:comment", `w:id="0" w:author="${quoted(author)}"${date ? ` w:date="${quoted(date)}"` : ""}${initials ? ` w:initials="${quoted(initials)}"` : ""}`, lines);
}
