/**
 * Keeps what the editor does not know when an edited Word document is saved.
 *
 * The engine writes a whole new package from its own model, so everything the model has no
 * place for would be gone: charts, fields, the details of controls and tables, tracked
 * formatting, styles, settings. Here the opened package stays the base of every save. On
 * open each paragraph and table gets a number that the editor carries along. On save the
 * editor writes the document twice, as it was opened and as it is now, and docx-merge.ts puts
 * only the difference between the two into the original XML.
 *
 * What cannot be matched safely throws; the caller then saves what the engine wrote.
 */
import type JSZipType from "jszip";
import { attribute, child, collect, element, elements, escapeAttribute, isElement, loadZip, mainPart, parseXmlTree, relationshipsPath, resolveTarget, withoutEditingRestriction, writeXmlTree, type StoryKind, type XmlElement, type XmlNode } from "./docx-package.ts";
import { BLOCK_TAG, clone, controlId, CONTROL_TAG, decode, mergeElement, MergeError, Merger, setAttribute, sortChildren, type EditorBlock, type EditorSide, type MergeContext } from "./docx-merge.ts";
import { forEachList, markForExport, writeReview, type Block, type Doc, type Paragraph, type Review } from "./docx-review.ts";
import { parseRelationships } from "./ui-guards.js";

type Control = { type: string; tag?: string } & Record<string, unknown>;
type Document = Doc & { sdts?: Record<string, Control>; lists?: Record<string, unknown>; fields?: Record<string, unknown>; bookmarks?: Record<string, unknown> };
export type KeepHost = {
  /** The engine's writer. */
  exportDocx: (document: unknown) => Promise<Uint8Array>;
  /** The bytes of a picture in the document, for a copy of one that is used in another place. */
  pictureBytes: (source: string) => Promise<Uint8Array>;
};
export type KeptPackage = { bytes: Uint8Array; /** Suggestions that no Word markup exists for. */ unsaved: number; /** Places where an edited object lost details. */ replaced: number };

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WML = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const KEEP_TAG = "simple-keep:";
const PICTURE = "simple-picture:";
const NAMESPACES: Record<string, string> = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main", r: OFFICE,
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture", m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape", wpg: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml", w15: "http://schemas.microsoft.com/office/word/2012/wordml", wp14: "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
};
const BANDS = ["header", "headerFirst", "headerEven", "footer", "footerFirst", "footerEven"];
/** Where a paragraph or table may stand for the merge to find it again. */
const HOLDERS = new Set(["w:body", "w:hdr", "w:ftr", "w:tc", "w:sdtContent", "w:customXml", "w:footnote", "w:endnote", "w:tbl", "w:tr", "w:sdt", "w:ins", "w:document", "w:footnotes", "w:endnotes", ""]);

function parentPath(name: string) { return name.slice(0, name.lastIndexOf("/") + 1); }
const text = async (zip: JSZipType, name: string | undefined) => (name ? await zip.file(name)?.async("string") ?? null : null);

/** The paragraphs and tables of a story, numbered in the order of the file. */
function numberBlocks(tree: XmlElement, kind: StoryKind) {
  let count = 0;
  let sound = true;
  const walk = (node: XmlElement, outer?: number) => {
    for (const kid of elements(node)) {
      if (kid.name === "w:p" || kid.name === "w:tbl") {
        if (!HOLDERS.has(node.name)) sound = false;
        kid.origin = outer ?? count++;
        // The editor has the paragraphs of a table in a note, not the table.
        if (kid.name === "w:tbl") walk(kid, kind === "notes" ? kid.origin : undefined);
      } else walk(kid, outer);
    }
  };
  walk(tree);
  return sound;
}

export class DocxKeep {
  private source: Uint8Array;
  private stories: Array<{ name: string; kind: StoryKind }> = [];
  private origins = new Map<string, number>();
  private opened: { document: Document; review: Review } | null = null;
  private baseline: Promise<Side> | null = null;
  private failed = "";

  constructor(source: Uint8Array) { this.source = source; }

  // ---- Opening: a number for every block

  number(tree: XmlElement, name: string, kind: StoryKind) {
    const root = elements(tree)[0];
    if (!root || !/^w:(?:document|hdr|ftr|footnotes|endnotes)$/.test(root.name) || attribute(root, "xmlns:w") !== NAMESPACES.w) this.failed ||= "This file does not use the usual names of Word's markup.";
    if (!numberBlocks(tree, kind)) this.failed ||= "The file has text in a place the editor changes.";
    this.stories.push({ name, kind });
  }

  mark(tree: XmlElement, name: string) {
    const story = this.stories.findIndex((item) => item.name === name);
    const walk = (node: XmlElement) => {
      node.kids = node.kids.map((kid) => {
        if (!isElement(kid)) return kid;
        walk(kid);
        if (kid.origin === undefined) return kid;
        return element("w:sdt", "", [element("w:sdtPr", "", [element("w:tag", `w:val="${KEEP_TAG}${story}:${kid.origin}"`)]), element("w:sdtContent", "", [kid])]);
      });
    };
    walk(tree);
  }

  /** Takes the numbers out of the imported document and remembers them. */
  adopt(imported: unknown) {
    const document = imported as Document;
    const marks = new Map<string, number>();
    for (const [id, control] of Object.entries(document.sdts ?? {})) {
      if (!control.tag?.startsWith(KEEP_TAG)) continue;
      marks.set(id, Number(control.tag.slice(control.tag.lastIndexOf(":") + 1)));
      delete document.sdts![id];
    }
    if (document.sdts && !Object.keys(document.sdts).length) delete document.sdts;
    const clean = (holder: { sdtPath?: string[] }) => {
      if (!holder.sdtPath) return;
      const path = holder.sdtPath.filter((id) => !marks.has(id));
      if (path.length) holder.sdtPath = path; else delete holder.sdtPath;
    };
    forEachList(document, ({ blocks }) => blocks.forEach((block) => {
      const mark = [...(block.sdtPath ?? [])].reverse().find((id) => marks.has(id));
      if (mark) this.origins.set(block.id, marks.get(mark)!);
      clean(block);
      if (block.kind === "paragraph") for (const run of block.runs) clean(run.style);
    }));
  }

  /** The document as the editor holds it right after opening. */
  start(document: unknown, review: unknown) {
    this.opened = { document: document as Document, review: review as Review };
    this.baseline = null;
  }

  /** Whether edits can go into the original package. */
  get usable() { return !this.failed && this.opened !== null; }

  /** The file no longer asks others not to change it. */
  async removeRestriction() { this.source = await withoutEditingRestriction(this.source); }

  // ---- Saving

  async write(document: unknown, review: unknown, host: KeepHost, reviewSource?: Uint8Array | null): Promise<KeptPackage> {
    if (this.failed || !this.opened) throw new MergeError(this.failed || "Nothing was opened.");
    const pictures = new Set<string>();
    forEachList(this.opened.document, ({ blocks }) => blocks.forEach((block) => { const { src } = block as { src?: string }; if (src) pictures.add(src); }));
    const side = async (from: Document, notes: Review, source: Uint8Array | null | undefined) => {
      const marked = markForExport(from, notes);
      const tagged = tagBlocks((marked?.document ?? from) as Document, from, this.origins, pictures, this.opened!.document.fields ?? {});
      let bytes = await host.exportDocx(tagged);
      if (marked) bytes = await writeReview(bytes, marked.plan, source);
      return { ...await readSide(bytes, from), unsaved: marked?.plan.unsaved ?? 0 };
    };
    const { opened } = this;
    this.baseline ??= side(opened.document, opened.review, this.source);
    // A failure may be over by the next save.
    this.baseline.catch(() => { this.baseline = null; });
    const [baseline, current] = [await this.baseline, await side(document as Document, review as Review, reviewSource ?? this.source)];
    const merge = new PackageMerge(await loadZip(this.source), this.stories, this.origins, copySide(baseline), current, host);
    return { bytes: await merge.run(), unsaved: current.unsaved, replaced: merge.replaced };
  }
}

// ---- What the editor writes, with every block in it named -----------------------------

function tagBlocks(document: Document, model: Document, origins: ReadonlyMap<string, number>, pictures: ReadonlySet<string>, fields: Record<string, unknown>): Document {
  const sdts: Record<string, Control> = {};
  for (const [id, control] of Object.entries(document.sdts ?? {})) sdts[id] = { ...control, tag: `${CONTROL_TAG}${encodeURIComponent(id)}|${control.tag ?? ""}` };
  let number = 0;
  const mark = (blocks: Block[]) => {
    const id = `simple-block-${number++}`;
    sdts[id] = { type: "richText", tag: BLOCK_TAG + blocks.map((block) => encodeURIComponent(block.id)).join(",") };
    return blocks.map((block) => ({ ...block, sdtPath: [...(block.sdtPath ?? []), id] }));
  };
  const isNewEntry = (block?: Block) => block?.kind === "paragraph" && Boolean(block.style.tocEntry) && !origins.has(block.id);
  type Holder = { text?: { blocks: Block[] }; group?: { children: Array<{ shape: Holder }> } };
  const shape = <T extends Holder>(from: T): T => ({
    ...from,
    ...(from.text ? { text: { ...from.text, blocks: copy(from.text.blocks) } } : {}),
    ...(from.group ? { group: { ...from.group, children: from.group.children.map((member) => ({ ...member, shape: shape(member.shape) })) } } : {}),
  });
  const inner = (block: Block): Block => {
    let next = { ...block } as Block & { fieldId?: string; src?: string; externalSrc?: string };
    // The original has the code of a field it came with.
    if (next.fieldId && next.fieldId in fields) delete next.fieldId;
    if (next.src && pictures.has(next.src) && !next.externalSrc) next.externalSrc = PICTURE + next.src;
    if (next.kind === "table") next = { ...next, rows: next.rows.map((row) => ({ ...row, cells: row.cells.map((cell) => ({ ...cell, blocks: copy(cell.blocks) })) })) } as typeof next;
    if (next.kind === "shape") next = shape(next as typeof next & Holder);
    return next;
  };
  const copy = (blocks: Block[]): Block[] => {
    const out: Block[] = [];
    for (let at = 0; at < blocks.length;) {
      // The paragraph with the earlier formatting of tracked changes; the writer takes it out again.
      if (blocks[at].id.startsWith("review-") && (blocks[at + 1]?.kind ?? "paragraph") === "paragraph") { out.push(blocks[at]); at += 1; continue; }
      let end = at + 1;
      if (blocks[at].id.startsWith("review-") && blocks[end] && blocks[end].kind !== "paragraph") end += 1;
      else if (isNewEntry(blocks[at])) while (isNewEntry(blocks[end])) end += 1;
      else if ((blocks[at] as { fieldId?: string }).fieldId && !((blocks[at] as { fieldId: string }).fieldId in fields)) while (blocks[end] && (blocks[end] as { fieldId?: string }).fieldId === (blocks[at] as { fieldId?: string }).fieldId) end += 1;
      out.push(...mark(blocks.slice(at, end).map(inner)));
      at = end;
    }
    return out;
  };
  const notes = (from?: Record<string, Paragraph[]>) => from && Object.fromEntries(Object.entries(from).map(([id, blocks]) => [id, copy(blocks) as Paragraph[]]));
  const section = { ...document.section };
  for (const band of BANDS) if (Array.isArray(section[band])) section[band] = copy(section[band] as Block[]);
  void model;
  return { ...document, section, blocks: copy(document.blocks), ...(document.footnotes ? { footnotes: notes(document.footnotes) } : {}), ...(document.endnotes ? { endnotes: notes(document.endnotes) } : {}), sdts };
}

type Target = { type: string; external: string } | { type: string; part: string };
type Side = EditorSide & {
  zip: JSZipType; document: Document; root: XmlElement; body: XmlElement; section?: XmlElement;
  bands: Map<string, XmlElement>; notes: Map<string, XmlElement>; bookmarks: Set<string>;
  parts: Map<string, XmlElement>; targets: Map<string, Target>; unsaved: number;
};
const TOKEN = "simple-link:";

/** The package the editor wrote, in a form that two of them can be compared in. */
async function readSide(bytes: Uint8Array, document: Document): Promise<Side> {
  const zip = await loadZip(bytes);
  const targets = new Map<string, Target>();
  const models = new Map<string, Block>();
  forEachList(document, ({ blocks }) => blocks.forEach((block) => models.set(block.id, block)));
  const controls = new Map<string, XmlElement>();
  const bookmarks = new Set<string>();
  const names = new Map<string, string>();
  const lists = Object.keys(document.lists ?? {});
  const keys = new Map<string, string>();
  const read = async (name: string) => { const xml = await text(zip, name); return xml ? parseXmlTree(xml) : null; };
  const links = async (part: string) => {
    const out = new Map<string, string>();
    for (const [id, item] of parseRelationships(await text(zip, relationshipsPath(part)))) {
      const name = item.external ? "" : resolveTarget(part, item.target);
      if (!item.external && !keys.has(name)) keys.set(name, /\/image$/.test(item.type) ? await fingerprint(zip, name) : name);
      const token = `${TOKEN}${encodeURIComponent(item.type.slice(item.type.lastIndexOf("/") + 1) + " " + (item.external ? item.target : keys.get(name)!))}`;
      targets.set(token, item.external ? { type: item.type, external: item.target } : { type: item.type, part: name });
      out.set(id, token);
    }
    return out;
  };
  const settle = (node: XmlElement, ids: Map<string, string>) => {
    for (const kid of elements(node)) {
      if (/^w:bookmarkStart$/.test(kid.name)) names.set(attribute(kid, "w:id") ?? "", attribute(kid, "w:name") ?? "");
      if (/^w:bookmark(?:Start|End)$/.test(kid.name)) { const name = names.get(attribute(kid, "w:id") ?? "") ?? ""; bookmarks.add(decode(name)); kid.attrs = kid.attrs.replace(/(\sw:id=")[^"]*/, (_whole, before: string) => before + name); }
      else if (/^w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange|cellIns|cellDel)$/.test(kid.name)) kid.attrs = kid.attrs.replace(/(\sw:id=")[^"]*/, "$10");
      else if (/^(?:wp:docPr|wps:cNvPr|wpg:cNvPr|pic:cNvPr)$/.test(kid.name)) kid.attrs = kid.attrs.replace(/(\sid=")[^"]*/, "$10");
      else if (kid.name === "w:p") kid.attrs = "";
      else if (kid.name === "w:numId") { const at = Number(attribute(kid, "w:val")); if (at) kid.attrs = ` w:val="${escapeAttribute(lists[at - 1] ?? "0")}"`; }
      else if (kid.name === "w:sdtPr") {
        const tag = child(kid, "w:tag");
        const value = tag ? decode(attribute(tag, "w:val") ?? "") : "";
        if (value.startsWith(CONTROL_TAG)) {
          const id = controlId(element("w:sdt", "", [kid]))!;
          const own = value.slice(value.indexOf("|") + 1);
          const plain = clone(kid);
          plain.kids = plain.kids.flatMap((inner): XmlNode[] => (isElement(inner) && inner.name === "w:tag" ? (own ? [element("w:tag", `w:val="${escapeAttribute(own)}"`)] : []) : [inner]));
          plain.closed = !plain.kids.length;
          controls.set(id, plain);
        }
      }
      if (kid.attrs.includes("r:")) kid.attrs = kid.attrs.replace(/(\sr:(?:id|embed|link|pict)=")([^"]*)/g, (whole, before: string, id: string) => (ids.has(id) ? before + ids.get(id) : whole));
      settle(kid, ids);
    }
  };
  const main = "word/document.xml";
  const root = child(await read(main) ?? element(""), "w:document")!;
  const body = child(root, "w:body")!;
  const section = child(body, "w:sectPr");
  const relationships = parseRelationships(await text(zip, relationshipsPath(main)));
  const bands = new Map<string, XmlElement>();
  for (const reference of elements(section ?? element(""))) {
    const kind = /^w:(header|footer)Reference$/.exec(reference.name)?.[1];
    const target = kind && relationships.get(attribute(reference, "r:id") ?? "");
    if (!kind || !target) continue;
    const part = resolveTarget(main, target.target);
    const band = elements(await read(part) ?? element(""))[0];
    settle(band, await links(part));
    bands.set(`${kind} ${attribute(reference, "w:type") ?? "default"}`, band);
  }
  const ids = await links(main);
  settle(root, ids);
  const notes = new Map<string, XmlElement>();
  const parts = new Map<string, XmlElement>();
  for (const name of ["footnotes", "endnotes", "styles", "numbering", "settings"]) {
    const tree = await read(`word/${name}.xml`);
    if (!tree) continue;
    const top = elements(tree)[0];
    if (name.endsWith("notes")) { settle(top, ids); notes.set(name, top); } else parts.set(name, top);
  }
  for (const kid of elements(parts.get("settings") ?? element(""))) if (kid.name === "w:evenAndOddHeadersAndFooters") kid.name = "w:evenAndOddHeaders";
  return { zip, document, root, body, section, bands, notes, bookmarks, parts, targets, models, controls, unsaved: 0 };
}

/** The baseline is read once and used for every save. */
const copySide = (side: Side): Side => ({ ...side });

async function fingerprint(zip: JSZipType, name: string) {
  const bytes = await zip.file(name)?.async("uint8array");
  let hash = 2166136261;
  for (const byte of bytes ?? []) hash = Math.imul(hash ^ byte, 16777619);
  return `${bytes?.length ?? 0}:${hash >>> 0}`;
}

const PICTURES: Array<[string, string, (bytes: Uint8Array) => boolean]> = [
  ["png", "image/png", (b) => b[0] === 0x89 && b[1] === 0x50], ["jpeg", "image/jpeg", (b) => b[0] === 0xff && b[1] === 0xd8], ["gif", "image/gif", (b) => b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46],
  ["bmp", "image/bmp", (b) => b[0] === 0x42 && b[1] === 0x4d], ["tiff", "image/tiff", (b) => (b[0] === 0x49 && b[1] === 0x49 && b[2] === 0x2a) || (b[0] === 0x4d && b[1] === 0x4d && b[3] === 0x2a)],
  ["webp", "image/webp", (b) => b[0] === 0x52 && b[1] === 0x49 && b[8] === 0x57], ["emf", "image/x-emf", (b) => b[0] === 1 && !b[1] && b[40] === 0x20 && b[41] === 0x45], ["wmf", "image/x-wmf", (b) => (b[0] === 0xd7 && b[1] === 0xcd) || (b[0] === 1 && !b[1] && b[2] === 9)],
  ["svg", "image/svg+xml", (b) => /<svg[\s>]/i.test(String.fromCharCode(...b.subarray(0, 1024)))],
];

// ---- Putting the package together ------------------------------------------------------

/** Relationships whose id stands in the text; without it nothing uses them any more. */
const NAMED = /\/(?:image|hyperlink|chart|chartEx|diagram(?:Data|Layout|QuickStyle|Colors)|package|oleObject|header|footer|video|audio|media|aFChunk|control|subDocument|frame)$/i;
/** Never in an edited .docx: macros would not be allowed, and a signature is no longer true. */
const LEFT_OUT = /\/(?:vbaProject|wordVbaData|keyMapCustomizations|digital-signature\/origin)$/i;
/** The same parts by name and content type, for a file where nothing links to them. */
const LEFT_OUT_PART = /(?:^|\/)(?:vbaProject\w*\.bin|vbaData\w*\.xml)$|^_xmlsignatures\//i;
const LEFT_OUT_TYPE = /vbaProject|vbaData|digital-signature/i;
const COMMENT_TYPES = /\/(?:comments|commentsExtended|commentsIds|commentsExtensible|people)$/;
const CHANGES = /^w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange|tblPrChange|tblPrExChange|trPrChange|tcPrChange|sectPrChange|tblGridChange|numberingChange|cellIns|cellDel|cellMerge)$/;

type Story = { name: string; tree: XmlElement; root: XmlElement; changed: boolean };

class PackageMerge {
  private zip: JSZipType;
  private stories: Array<{ name: string; kind: StoryKind }>;
  private origins: ReadonlyMap<string, number>;
  private baseline: Side;
  private current: Side;
  private host: KeepHost;
  private main = "";
  private links = new Map<string, XmlElement>();
  private types = element("");
  private open = new Map<string, Story>();
  private known = new Map<string, { part?: string; external?: string }>();
  private media = new Map<string, string>();
  replaced = 0;

  constructor(zip: JSZipType, stories: Array<{ name: string; kind: StoryKind }>, origins: ReadonlyMap<string, number>, baseline: Side, current: Side, host: KeepHost) {
    this.zip = zip;
    this.stories = stories;
    this.origins = origins;
    this.baseline = baseline;
    this.current = current;
    this.host = host;
  }

  async run(): Promise<Uint8Array> {
    this.main = await mainPart((name) => text(this.zip, name));
    this.types = parseXmlTree(await text(this.zip, "[Content_Types].xml") ?? "");
    const reachable = await this.reachable();
    for (const { name, kind } of this.stories) {
      const xml = await text(this.zip, name);
      if (!xml) throw new MergeError("A part of the opened file is missing.");
      const tree = parseXmlTree(xml);
      numberBlocks(tree, kind);
      this.open.set(name, { name, tree, root: elements(tree)[0], changed: false });
    }
    this.numbers();
    await this.styles();
    const document = this.open.get(this.main)!;
    const body = child(document.root, "w:body")!;
    // A file that says nothing about its pages; a header needs the place for it.
    if (!child(body, "w:sectPr")) { body.kids.push(element("w:sectPr")); body.closed = false; }
    const sections = this.sections(body);
    sections.forEach((section, index) => { section.origin = index; });
    const last = child(body, "w:sectPr");
    await this.bands(sections, last);
    await this.notes();
    this.text(document, body, last);
    this.background(document.root);
    await this.settings();
    await this.comments();
    await this.finish();
    await this.tidy(reachable);
    return this.zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
  }

  // -- Relationships and content types

  private async linksOf(part: string): Promise<XmlElement> {
    let tree = this.links.get(part);
    if (!tree) {
      const xml = await text(this.zip, part ? relationshipsPath(part) : "_rels/.rels");
      tree = xml ? parseXmlTree(xml) : { name: "", attrs: "", kids: [DECLARATION, element("Relationships", 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"')], closed: false };
      this.links.set(part, tree);
    }
    return child(tree, "Relationships")!;
  }

  private async link(part: string, type: string, target: string, external: boolean): Promise<string> {
    const list = await this.linksOf(part);
    for (const item of elements(list)) {
      if (attribute(item, "Type") !== type || (attribute(item, "TargetMode") === "External") !== external) continue;
      const known = decode(attribute(item, "Target") ?? "");
      if (external ? known === target : resolveTarget(part, known) === target) return attribute(item, "Id")!;
    }
    const taken = new Set(elements(list).map((item) => attribute(item, "Id")));
    let number = 1;
    while (taken.has(`simple${number}`)) number += 1;
    list.kids.push(element("Relationship", `Id="simple${number}" Type="${escapeAttribute(type)}" Target="${escapeAttribute(external ? target : `/${target}`)}"${external ? ' TargetMode="External"' : ""}`));
    list.closed = false;
    return `simple${number}`;
  }

  private setType(part: string, type: string) {
    const list = child(this.types, "Types")!;
    list.kids = list.kids.filter((kid) => !isElement(kid) || kid.name !== "Override" || attribute(kid, "PartName")?.toLowerCase() !== `/${part}`.toLowerCase());
    list.kids.push(element("Override", `PartName="/${escapeAttribute(part)}" ContentType="${type}"`));
  }

  private free(base: string, extension: string) {
    let number = 1;
    while (this.zip.file(`${base}${number}.${extension}`) || this.open.has(`${base}${number}.${extension}`)) number += 1;
    return `${base}${number}.${extension}`;
  }

  /** A picture in the package; one that is in it already is not added again. */
  private async addPicture(bytes: Uint8Array): Promise<string> {
    let hash = 2166136261;
    for (const byte of bytes) hash = Math.imul(hash ^ byte, 16777619);
    const key = `${bytes.length}:${hash >>> 0}`;
    if (!this.media.size) for (const name of Object.keys(this.zip.files).filter((entry) => /^word\/media\/[^/]+$/.test(entry))) this.media.set(await fingerprint(this.zip, name), name);
    const known = this.media.get(key);
    if (known) return known;
    const [extension, type] = PICTURES.find(([, , test]) => test(bytes)) ?? PICTURES[0];
    const name = this.free(`${parentPath(this.main)}media/image`, extension);
    this.zip.file(name, bytes, { createFolders: false });
    const list = child(this.types, "Types")!;
    if (!elements(list).some((kid) => kid.name === "Default" && attribute(kid, "Extension")?.toLowerCase() === extension)) list.kids.unshift(element("Default", `Extension="${extension}" ContentType="${type}"`));
    this.media.set(key, name);
    return name;
  }

  /** The id here for a link of the editor's package. */
  private async resolve(token: string, part: string): Promise<string> {
    const target = this.current.targets.get(token) ?? this.baseline.targets.get(token);
    if (!target) throw new MergeError("A link could not be matched.");
    if ("part" in target) return this.link(part, target.type, await this.addPicture(await this.current.zip.file(target.part)!.async("uint8array")), false);
    if (!target.external.startsWith(PICTURE)) return this.link(part, target.type, target.external, true);
    const source = target.external.slice(PICTURE.length);
    const known = this.known.get(source);
    return this.link(part, target.type, known?.part ?? await this.addPicture(await this.host.pictureBytes(source)), false);
  }

  private relationshipTargets(part: string) { return parseRelationships(writeXmlTree(this.links.get(part)!)); }

  // -- Text

  private merger(story: Story) {
    const names = new Map(collect(story.root, "w:bookmarkStart").map((mark) => [attribute(mark, "w:id") ?? "", decode(attribute(mark, "w:name") ?? "")]));
    const targets = this.relationshipTargets(story.name);
    const context: MergeContext = {
      baseline: this.baseline, current: this.current, origins: this.origins, bookmarkNames: names,
      addedBookmarks: new Set([...this.current.bookmarks].filter((name) => !this.baseline.bookmarks.has(name))),
      removedBookmarks: new Set([...this.baseline.bookmarks].filter((name) => !this.current.bookmarks.has(name))),
      picture: (source, id) => { const target = targets.get(id); if (target && !target.external) this.known.set(source, { part: resolveTarget(story.name, target.target) }); },
    };
    return new Merger(context);
  }

  /** The content of one container of a story after the edit. */
  private merged(story: Story, kids: XmlNode[], baseline: XmlNode[], current: XmlNode[]) {
    const merger = this.merger(story);
    const [before, after]: [EditorBlock[], EditorBlock[]] = [merger.blocks(baseline, this.baseline), merger.blocks(current, this.current)];
    const out = merger.container(kids, before, after);
    this.replaced += merger.replaced;
    story.changed = true;
    return out;
  }

  private text(story: Story, body: XmlElement, last: XmlElement | undefined) {
    // Headers and footers of sections are looked after in bands().
    for (const side of [this.baseline, this.current]) for (const section of collect(side.body, "w:sectPr")) section.kids = section.kids.filter((kid) => !isElement(kid) || !/^w:(?:headerReference|footerReference|titlePg)$/.test(kid.name));
    const all = this.sections(body);
    const before = body.kids.filter((kid) => kid !== last);
    const old = { size: last && clone(last) };
    const properties = last && mergeElement(last, this.baseline.section, this.current.section);
    const content = (side: Side) => side.body.kids.filter((kid) => kid !== side.section);
    body.kids = [...this.merged(story, before, content(this.baseline), content(this.current)), ...(properties && (properties.kids.length || properties.attrs) ? [properties] : [])];
    const left = this.sections(body);
    // The editor shows one page format for sections that only differ in what it does not show.
    const edited = this.baseline.section && this.current.section && writeXmlTree(this.baseline.section) !== writeXmlTree(this.current.section);
    if (edited && old.size) for (const section of left) {
      if (section === properties) continue;
      const own = new Set(elements(this.baseline.section!).concat(elements(this.current.section!)).map((kid) => kid.name).filter((name) => {
        const [mine, its] = [child(section, name), child(old.size, name)];
        return (mine ? writeXmlTree(mine) : "") !== (its ? writeXmlTree(its) : "") || name === "w:type";
      }));
      const next = mergeElement(section, this.baseline.section, this.current.section, own);
      if (next) { section.kids = next.kids; section.closed = next.closed; }
    }
    // A section without its own header has the one before it, also when that section is gone.
    const survivors = new Map(left.map((section) => [section.origin, section]));
    const missing = new Map<string, XmlElement>();
    all.forEach((section, index) => {
      const survivor = survivors.get(index);
      const references = elements(section).filter((kid) => /^w:(?:header|footer)Reference$/.test(kid.name));
      const key = (reference: XmlElement) => `${reference.name} ${attribute(reference, "w:type") ?? "default"}`;
      if (!survivor) { for (const reference of references) missing.set(key(reference), reference); return; }
      const own = new Set(references.map(key));
      const added = [...missing].filter(([name]) => !own.has(name)).map(([, reference]) => clone(reference));
      if (added.length) { survivor.kids.unshift(...added); survivor.closed = false; sortChildren(survivor); }
      missing.clear();
    });
  }

  private sections(body: XmlElement) {
    const walk = (node: XmlElement): XmlElement[] => elements(node).flatMap((kid) => {
      if (kid.name === "w:p") { const section = child(child(kid, "w:pPr"), "w:sectPr"); return section ? [section] : []; }
      if (kid.name === "w:sectPr") return [kid];
      return /^w:(?:sdt|sdtContent|customXml)$/.test(kid.name) ? walk(kid) : [];
    });
    return walk(body);
  }

  private async bands(sections: XmlElement[], last: XmlElement | undefined) {
    for (const { name } of this.stories) await this.linksOf(name);
    const targets = this.relationshipTargets(this.main);
    const effective = new Map<string, string>();
    for (const section of sections) for (const reference of elements(section)) {
      const kind = /^w:(header|footer)Reference$/.exec(reference.name)?.[1];
      const target = kind && targets.get(attribute(reference, "r:id") ?? "");
      if (kind && target) effective.set(`${kind} ${attribute(reference, "w:type") ?? "default"}`, resolveTarget(this.main, target.target));
    }
    const shown = (band: XmlElement | undefined) => (band ? writeXmlTree({ ...band, attrs: "" }) : "");
    const isTitle = (side: Side) => Boolean(side.section && child(side.section, "w:titlePg"));
    const first = sections[0] ?? last;
    for (const key of new Set([...this.baseline.bands.keys(), ...this.current.bands.keys()])) {
      const [before, after] = [this.baseline.bands.get(key), this.current.bands.get(key)];
      if (shown(before) === shown(after)) continue;
      const [kind, type] = key.split(" ");
      const story = this.open.get(effective.get(key) ?? "");
      if (story) {
        if (after) story.root.kids = this.merged(story, story.root.kids, before?.kids ?? [], after.kids);
        else { story.root.kids = [element("w:p")]; story.changed = true; }
        if (!elements(story.root).length) story.root.kids = [element("w:p")];
        story.root.closed = false;
        continue;
      }
      if (!after || !first) continue;
      const name = this.free(`${parentPath(this.main)}${kind}`, "xml");
      const tag = kind === "header" ? "w:hdr" : "w:ftr";
      const root = element(tag, `xmlns:w="${NAMESPACES.w}" xmlns:r="${NAMESPACES.r}"`);
      const created: Story = { name, tree: { name: "", attrs: "", kids: [DECLARATION, root], closed: false }, root, changed: true };
      this.open.set(name, created);
      await this.linksOf(name);
      root.kids = this.merged(created, [], [], after.kids);
      root.closed = false;
      this.setType(name, `${WML}${kind}+xml`);
      const id = await this.link(this.main, `${OFFICE}/${kind}`, name, false);
      first.kids.unshift(element(`w:${kind}Reference`, `w:type="${type}" r:id="${id}"`));
      first.closed = false;
      sortChildren(first);
    }
    if (isTitle(this.current) && !isTitle(this.baseline) && first) {
      first.kids = [...first.kids.filter((kid) => !isElement(kid) || kid.name !== "w:titlePg"), element("w:titlePg")];
      first.closed = false;
      sortChildren(first);
    } else if (!isTitle(this.current) && isTitle(this.baseline)) for (const section of sections) section.kids = section.kids.filter((kid) => !isElement(kid) || kid.name !== "w:titlePg");
  }

  private async notes() {
    for (const [kind, one] of [["footnotes", "footnote"], ["endnotes", "endnote"]] as const) {
      const [before, after] = [this.baseline.notes.get(kind), this.current.notes.get(kind)];
      if (!after) continue;
      const story = [...this.open.values()].find((item) => item.root.name === `w:${kind}`);
      const notesOf = (root?: XmlElement) => elements(root ?? element("")).filter((kid) => kid.name === `w:${one}`);
      const real = (note: XmlElement) => !/^(?:separator|continuationSeparator|continuationNotice)$/.test(attribute(note, "w:type") ?? "");
      const originals = new Map(notesOf(story?.root).map((note) => [attribute(note, "w:id") ?? "", note]));
      const old = new Map(notesOf(before).filter(real).map((note) => [attribute(note, "w:id") ?? "", note]));
      const news = notesOf(after).filter((note) => real(note) && !old.has(attribute(note, "w:id") ?? ""));
      let next = Math.max(0, ...[...originals.keys()].map(Number).filter(Number.isFinite));
      const ids = new Map(news.map((note) => [attribute(note, "w:id") ?? "", String(next += 1)]));
      if (ids.size) for (const root of [this.current.root, ...this.current.bands.values(), ...this.current.notes.values()]) for (const reference of collect(root, `w:${one}Reference`)) { const id = ids.get(attribute(reference, "w:id") ?? ""); if (id) reference.attrs = ` w:id="${id}"`; }
      let target = story;
      if (!target && news.length) {
        const name = `${parentPath(this.main)}${kind}.xml`;
        const root: XmlElement = { name: `w:${kind}`, attrs: ` xmlns:w="${NAMESPACES.w}" xmlns:r="${NAMESPACES.r}"`, kids: notesOf(after).filter((note) => !real(note)), closed: false };
        target = { name, tree: { name: "", attrs: "", kids: [DECLARATION, root], closed: false }, root, changed: true };
        this.open.set(name, target);
        await this.linksOf(name);
        this.setType(name, `${WML}${kind}+xml`);
        await this.link(this.main, `${OFFICE}/${kind}`, name, false);
      }
      if (!target) continue;
      for (const note of notesOf(after).filter(real)) {
        const id = attribute(note, "w:id") ?? "";
        const [mine, was] = [originals.get(id), old.get(id)];
        if (was && mine) {
          if (writeXmlTree(was) === writeXmlTree(note) && !/<w:comment/.test(writeXmlTree(mine))) continue;
          mine.kids = this.merged(target, mine.kids, was.kids, note.kids);
          mine.closed = false;
          continue;
        }
        const kids = this.merged(target, [], [], note.kids);
        const paragraph = kids.find((kid): kid is XmlElement => isElement(kid) && kid.name === "w:p");
        // The number in front of the text of the note.
        paragraph?.kids.splice(child(paragraph, "w:pPr") ? 1 : 0, 0, element("w:r", "", [element("w:rPr", "", [element("w:vertAlign", 'w:val="superscript"')]), element(`w:${one}Ref`)]), element("w:r", "", [element("w:t", 'xml:space="preserve"', [" "])]));
        target.root.kids.push({ name: `w:${one}`, attrs: ` w:id="${ids.get(id) ?? id}"`, kids, closed: false });
      }
    }
  }

  private background(root: XmlElement) {
    const [before, after] = [child(this.baseline.root, "w:background"), child(this.current.root, "w:background")];
    if ((before ? writeXmlTree(before) : "") === (after ? writeXmlTree(after) : "")) return;
    root.kids = root.kids.filter((kid) => !isElement(kid) || kid.name !== "w:background");
    if (after) root.kids.unshift(clone(after));
  }

  // -- Styles, lists, settings, comments

  private async partOf(type: string, name: string, tag: string): Promise<{ part: string; tree: XmlElement; root: XmlElement; isNew: boolean }> {
    await this.linksOf(this.main);
    const target = [...this.relationshipTargets(this.main).values()].find((item) => item.type === `${OFFICE}/${type}` && !item.external);
    const xml = target ? await text(this.zip, resolveTarget(this.main, target.target)) : null;
    if (xml) { const tree = parseXmlTree(xml); return { part: resolveTarget(this.main, target!.target), tree, root: elements(tree)[0], isNew: false }; }
    const root = element(tag, `xmlns:w="${NAMESPACES.w}" xmlns:r="${NAMESPACES.r}"`);
    return { part: `${parentPath(this.main)}${name}.xml`, tree: { name: "", attrs: "", kids: [DECLARATION, root], closed: false }, root, isNew: true };
  }

  private async put(type: string, item: { part: string; tree: XmlElement; root: XmlElement; isNew: boolean }) {
    this.namespaces(item.root);
    item.root.closed = false;
    this.zip.file(item.part, writeXmlTree(item.tree), { createFolders: false });
    if (!item.isNew) return;
    this.setType(item.part, `${WML}${type}+xml`);
    await this.link(this.main, `${OFFICE}/${type}`, item.part, false);
  }

  private async styles() {
    const [before, after] = [this.baseline, this.current].map((side) => new Map(elements(side.parts.get("styles") ?? element("")).filter((kid) => kid.name === "w:style").map((style) => [attribute(style, "w:styleId") ?? "", style])));
    const changed = [...after].filter(([id, style]) => !before.has(id) || writeXmlTree(before.get(id)!) !== writeXmlTree(style));
    if (!changed.length) return;
    const item = await this.partOf("styles", "styles", "w:styles");
    for (const [id, style] of changed) {
      const mine = elements(item.root).find((kid) => kid.name === "w:style" && attribute(kid, "w:styleId") === id);
      const next = mergeElement(mine, before.get(id), style)!;
      if (mine) item.root.kids[item.root.kids.indexOf(mine)] = next; else item.root.kids.push({ ...next, attrs: style.attrs });
    }
    await this.put("styles", item);
  }

  private lists: Array<() => Promise<void>> = [];

  /** Lists have their number from the file; new ones get a free one. */
  private numbers() {
    const levels = (side: Side) => {
      const root = side.parts.get("numbering") ?? element("");
      const abstracts = new Map(elements(root).filter((kid) => kid.name === "w:abstractNum").map((kid) => [attribute(kid, "w:abstractNumId"), kid]));
      const names = Object.keys(side.document.lists ?? {});
      return new Map(elements(root).filter((kid) => kid.name === "w:num").map((kid) => [names[Number(attribute(kid, "w:numId")) - 1] ?? "", abstracts.get(attribute(child(kid, "w:abstractNumId")!, "w:val"))!]));
    };
    const [before, after] = [levels(this.baseline), levels(this.current)];
    const body = (list?: XmlElement) => (list ? list.kids.map(writeXmlTree).join("") : "");
    const changed = [...after].filter(([name, list]) => body(before.get(name)) !== body(list));
    if (!changed.length) return;
    this.lists.push(async () => {
      const item = await this.partOf("numbering", "numbering", "w:numbering");
      const { root } = item;
      const all = (name: string) => elements(root).filter((kid) => kid.name === name);
      const next = (name: string, key: string, least: number) => Math.max(least - 1, ...all(name).map((kid) => Number(attribute(kid, key)) || 0)) + 1;
      const renamed = new Map<string, string>();
      for (const [name, list] of changed) {
        const mine = all("w:num").find((kid) => attribute(kid, "w:numId") === name);
        const source = mine && all("w:abstractNum").find((kid) => attribute(kid, "w:abstractNumId") === attribute(child(mine, "w:abstractNumId")!, "w:val"));
        const id = next("w:abstractNum", "w:abstractNumId", 0);
        const fresh = mergeElement(source, before.get(name) && { ...before.get(name)!, name: "w:abstractNum", attrs: "" }, { ...list, attrs: "" })!;
        setAttribute(fresh, "w:abstractNumId", String(id));
        // Two lists with one of these numbers would count as the same list in Word.
        fresh.kids = fresh.kids.filter((kid) => !isElement(kid) || !/^w:(?:nsid|tmpl|name|styleLink|numStyleLink)$/.test(kid.name));
        root.kids.splice(behind(root, /^w:(?:abstractNum|numPicBullet)$/), 0, fresh);
        if (mine) {
          const edited = new Set(elements(list).filter((level) => { const was = before.get(name) && elements(before.get(name)!).find((kid) => attribute(kid, "w:ilvl") === attribute(level, "w:ilvl")); return !was || writeXmlTree(was) !== writeXmlTree(level); }).map((level) => attribute(level, "w:ilvl")));
          child(mine, "w:abstractNumId")!.attrs = ` w:val="${id}"`;
          mine.kids = mine.kids.filter((kid) => !isElement(kid) || kid.name !== "w:lvlOverride" || !edited.has(attribute(kid, "w:ilvl")));
        } else {
          const number = String(next("w:num", "w:numId", 1));
          renamed.set(name, number);
          root.kids.splice(behind(root, /^w:(?:abstractNum|num|numPicBullet)$/), 0, element("w:num", `w:numId="${number}"`, [element("w:abstractNumId", `w:val="${id}"`)]));
        }
      }
      for (const story of this.open.values()) if (story.changed) for (const reference of collect(story.root, "w:numId")) { const number = renamed.get(decode(attribute(reference, "w:val") ?? "")); if (number) reference.attrs = ` w:val="${number}"`; }
      await this.put("numbering", item);
    });
  }

  private async settings() {
    const [before, after] = [this.baseline.parts.get("settings"), this.current.parts.get("settings")];
    const item = await this.partOf("settings", "settings", "w:settings");
    const inner = (root?: XmlElement) => (root ? root.kids.map(writeXmlTree).join("") : "");
    if (inner(before) === inner(after) || !before || !after) return;
    const next = mergeElement(item.root, { ...before, attrs: "" }, { ...after, attrs: "" })!;
    item.root.kids = next.kids;
    await this.put("settings", item);
  }

  /** Comments are written new on every save, with numbers in the order of the text. */
  private async comments() {
    const list = await this.linksOf(this.main);
    for (const item of elements(list)) {
      if (!COMMENT_TYPES.test(attribute(item, "Type") ?? "") || attribute(item, "TargetMode") === "External") continue;
      this.zip.remove(resolveTarget(this.main, attribute(item, "Target") ?? ""));
      this.zip.remove(relationshipsPath(resolveTarget(this.main, attribute(item, "Target") ?? "")));
      list.kids = list.kids.filter((kid) => kid !== item);
    }
    const { zip } = this.current;
    for (const item of parseRelationships(await text(zip, relationshipsPath("word/document.xml"))).values()) {
      if (!COMMENT_TYPES.test(item.type) || item.external) continue;
      const from = resolveTarget("word/document.xml", item.target);
      const name = parentPath(this.main) + from.slice(5);
      this.zip.file(name, await zip.file(from)!.async("uint8array"), { createFolders: false });
      this.setType(name, `${WML}${item.type.slice(item.type.lastIndexOf("/") + 1)}+xml`);
      await this.link(this.main, item.type, name, false);
      const inner = await text(zip, relationshipsPath(from));
      if (!inner) continue;
      const tree = parseXmlTree(inner);
      for (const link of collect(tree, "Relationship")) {
        if (attribute(link, "TargetMode") === "External") continue;
        const picture = await this.addPicture(await zip.file(resolveTarget(from, attribute(link, "Target") ?? ""))!.async("uint8array"));
        setAttribute(link, "Target", `/${picture}`);
      }
      this.zip.file(relationshipsPath(name), writeXmlTree(tree), { createFolders: false });
    }
  }

  // -- The last look

  private namespaces(root: XmlElement) {
    const xml = root.kids.map(writeXmlTree).join("");
    const used = new Set([...xml.matchAll(/<([A-Za-z][\w]*):|\s([A-Za-z][\w]*):[\w]+=/g)].map((match) => match[1] ?? match[2]));
    const missing = [...used].filter((prefix) => NAMESPACES[prefix] && !new RegExp(`\\sxmlns:${prefix}\\s*=`).test(root.attrs));
    for (const prefix of missing) root.attrs += ` xmlns:${prefix}="${NAMESPACES[prefix]}"`;
    const optional = missing.filter((prefix) => /^w(?:p?1\d)/.test(prefix));
    if (!optional.length) return;
    if (!/\sxmlns:mc\s*=/.test(root.attrs)) root.attrs += ` xmlns:mc="${NAMESPACES.mc}"`;
    const ignorable = attribute(root, "mc:Ignorable");
    const all = [...new Set([...(ignorable ?? "").split(/\s+/).filter(Boolean), ...optional])].join(" ");
    root.attrs = ignorable === undefined ? `${root.attrs} mc:Ignorable="${all}"` : root.attrs.replace(/(\smc:Ignorable\s*=\s*)(["'])[^"']*\2/, (_whole, before: string) => `${before}"${all}"`);
  }

  private async finish() {
    for (const write of this.lists) await write();
    const stories = [...this.open.values()].filter((story) => story.changed);
    for (const story of stories) {
      balanceFields(story.root);
      pairMarks(story.root);
      const replace = async (node: XmlElement): Promise<void> => {
        for (const kid of elements(node)) {
          for (const match of [...kid.attrs.matchAll(/"(simple-link:[^"]*)"/g)]) { const id = await this.resolve(match[1], story.name); kid.attrs = kid.attrs.replace(match[0], () => `"${id}"`); }
          await replace(kid);
        }
      };
      await replace(story.root);
    }
    const all = [...this.open.values()];
    settleMoves(all.map((story) => story.root));
    uniqueIds(all.map((story) => story.root));
    for (const story of all) {
      const xml = await text(this.zip, story.name);
      if (story.changed) this.namespaces(story.root);
      const next = writeXmlTree(story.tree);
      if (/"simple-(?:link|block|control|picture|keep):/.test(next)) throw new MergeError("A mark of the editor was left over.");
      if (next !== xml) this.zip.file(story.name, next, { createFolders: false });
    }
  }

  /** Every part that something points to. */
  private async reachable(): Promise<Set<string>> {
    const out = new Set<string>();
    const visit = async (part: string) => {
      const links = this.links.has(part) ? writeXmlTree(this.links.get(part)!) : await text(this.zip, part ? relationshipsPath(part) : "_rels/.rels");
      for (const item of parseRelationships(links).values()) {
        if (item.external) continue;
        const name = resolveTarget(part, item.target);
        if (out.has(name)) continue;
        out.add(name);
        await visit(name);
      }
    };
    await visit("");
    return out;
  }

  /** Leaves out what nothing uses any more: a deleted picture is not in the saved file. */
  private async tidy(before: Set<string>) {
    // A note that lost its place in the text.
    const stories = [...this.open.values()];
    for (const [kind, one] of [["w:footnotes", "w:footnote"], ["w:endnotes", "w:endnote"]]) {
      const notes = stories.find((story) => story.root.name === kind);
      if (!notes) continue;
      const used = new Set(stories.flatMap((story) => collect(story.root, `${one}Reference`)).map((node) => attribute(node, "w:id")));
      const kids = notes.root.kids.filter((kid) => !isElement(kid) || kid.name !== one || attribute(kid, "w:type") !== undefined && attribute(kid, "w:type") !== "normal" || used.has(attribute(kid, "w:id")));
      if (kids.length === notes.root.kids.length) continue;
      notes.root.kids = kids;
      this.zip.file(notes.name, writeXmlTree(notes.tree), { createFolders: false });
    }
    for (const part of ["", this.main, ...[...this.open.keys()].filter((name) => name !== this.main)]) {
      const list = await this.linksOf(part);
      const xml = part ? await text(this.zip, part) ?? "" : "";
      const ids = new Set([...xml.matchAll(/="([^"]*)"|='([^']*)'/g)].map((match) => match[1] ?? match[2]));
      list.kids = list.kids.filter((kid) => !isElement(kid) || !(LEFT_OUT.test(attribute(kid, "Type") ?? "") || (part && NAMED.test(attribute(kid, "Type") ?? "") && !ids.has(attribute(kid, "Id") ?? ""))));
      const name = part ? relationshipsPath(part) : "_rels/.rels";
      if (elements(list).length) this.zip.file(name, writeXmlTree(this.links.get(part)!), { createFolders: false });
      else this.zip.remove(name);
      if (part === this.main) for (const id of [...xml.matchAll(/\sr:(?:id|embed|link|pict|dm|lo|qs|cs)="([^"]+)"/g)].map((match) => match[1])) if (!elements(list).some((kid) => attribute(kid, "Id") === id)) throw new MergeError("A link points to nothing.");
    }
    const after = await this.reachable();
    const types = child(this.types, "Types")!;
    for (const name of before) if (!after.has(name)) { this.zip.remove(name); this.zip.remove(relationshipsPath(name)); }
    const barred = new Set(elements(types).filter((kid) => kid.name === "Override" && LEFT_OUT_TYPE.test(attribute(kid, "ContentType") ?? "")).map((kid) => (attribute(kid, "PartName") ?? "").slice(1).toLowerCase()));
    for (const name of Object.keys(this.zip.files)) if (!after.has(name) && (LEFT_OUT_PART.test(name) || barred.has(name.toLowerCase()))) this.zip.remove(name);
    for (const folder of Object.keys(this.zip.files).filter((name) => this.zip.files[name].dir)) if (!Object.keys(this.zip.files).some((name) => name !== folder && name.startsWith(folder))) this.zip.remove(folder);
    for (const name of after) if (!this.zip.file(name) && !before.has(name)) throw new MergeError("A part of the file is missing.");
    types.kids = types.kids.filter((kid) => !isElement(kid) || kid.name !== "Override" || this.zip.file(decodeURIComponent((attribute(kid, "PartName") ?? "").slice(1))));
    this.setType(this.main, `${WML}document.main+xml`);
    this.zip.file("[Content_Types].xml", writeXmlTree(this.types), { createFolders: false });
  }
}

/** The place after the last child with such a name. */
const behind = (node: XmlElement, names: RegExp) => node.kids.reduce((at, kid, index) => (isElement(kid) && names.test(kid.name) ? index + 1 : at), 0);

/** Ends a table of contents behind its last line. */
function closeContents(root: XmlElement, run: XmlElement): boolean {
  const lines = (node: XmlElement): XmlElement[] => elements(node).flatMap((kid) => (/^w:(?:document|body|hdr|ftr|sdt|sdtContent)$/.test(kid.name) ? lines(kid) : [kid]));
  const all = lines(root);
  const first = all.findIndex((line) => line.name === "w:p" && collect(line, "w:r").includes(run));
  const family = (line?: XmlElement) => { const style = line?.name === "w:p" ? child(child(line, "w:pPr") ?? line, "w:pStyle") : undefined; return ((style && attribute(style, "w:val")) ?? "").replace(/\d+$/, ""); };
  if (first < 0) return false;
  let last = first;
  while (family(all[first]) && family(all[last + 1]) === family(all[first])) last += 1;
  all[last].kids.push(element("w:r", "", [element("w:fldChar", 'w:fldCharType="end"')]));
  all[last].closed = false;
  return true;
}

/** Fields that lost their beginning or their end become their text. */
function balanceFields(root: XmlElement) {
  const story = (from: XmlElement) => {
    type Piece = { run: XmlElement; node: XmlElement; type: string };
    const pieces: Piece[] = [];
    const walk = (node: XmlElement) => {
      for (const kid of elements(node)) {
        if (kid.name === "w:txbxContent" || kid.name === "w:footnote" || kid.name === "w:endnote") { story(kid); continue; }
        if (kid.name === "w:fldChar") pieces.push({ run: node, node: kid, type: attribute(kid, "w:fldCharType") ?? "" });
        else if (/^w:(?:instrText|delInstrText)$/.test(kid.name)) pieces.push({ run: node, node: kid, type: "code" });
        else walk(kid);
      }
    };
    walk(from);
    const remove = new Set<Piece>();
    const stack: Array<{ pieces: Piece[]; separated: boolean }> = [];
    for (const piece of pieces) {
      const top = stack[stack.length - 1];
      if (piece.type === "begin") stack.push({ pieces: [piece], separated: false });
      else if (!top) remove.add(piece);
      else if (piece.type === "end") stack.pop();
      else if (piece.type === "separate" && top.separated) remove.add(piece);
      else { top.pieces.push(piece); if (piece.type === "separate") top.separated = true; }
    }
    // The last line of a table of contents was deleted: the table ends with the line before it.
    if (stack[0]?.separated && /^\s*TOC\b/.test(stack[0].pieces.filter(({ type }) => type === "code").map(({ node }) => node.kids.filter((kid) => !isElement(kid)).join("")).join("")) && closeContents(from, stack[0].pieces[stack[0].pieces.length - 1].run)) stack.shift();
    for (const open of stack) for (const piece of open.pieces) remove.add(piece);
    for (const { run, node } of remove) run.kids = run.kids.filter((kid) => kid !== node);
    const emptied = new Set([...remove].map(({ run }) => run).filter((run) => run.name === "w:r" && !run.kids.some((kid) => !isElement(kid) || kid.name !== "w:rPr")));
    const clean = (node: XmlElement) => { node.kids = node.kids.filter((kid) => !isElement(kid) || !emptied.has(kid)); elements(node).forEach(clean); };
    if (emptied.size) clean(from);
  };
  story(root);
}

/** Marks with a beginning and an end need both. */
function pairMarks(root: XmlElement) {
  for (const [start, end] of [["w:bookmarkStart", "w:bookmarkEnd"], ["w:permStart", "w:permEnd"]]) {
    const [starts, ends] = [collect(root, start), collect(root, end)];
    const keep = new Set<XmlElement>();
    const names = new Set<string>();
    const free = [...ends];
    for (const mark of starts) {
      const at = free.findIndex((other) => attribute(other, "w:id") === attribute(mark, "w:id"));
      const name = attribute(mark, "w:name");
      if (at < 0) continue;
      const [other] = free.splice(at, 1);
      if (name !== undefined && names.has(name)) continue;
      if (name !== undefined) names.add(name);
      keep.add(mark).add(other);
    }
    if (keep.size === starts.length + ends.length) continue;
    const walk = (node: XmlElement) => { node.kids = node.kids.filter((kid) => !isElement(kid) || (kid.name !== start && kid.name !== end) || keep.has(kid)); elements(node).forEach(walk); };
    walk(root);
  }
}

/** Moved text whose other half is gone is inserted or deleted text. */
function settleMoves(roots: XmlElement[]) {
  const names = ["w:moveFromRangeStart", "w:moveToRangeStart"].map((tag) => new Map(roots.flatMap((root) => collect(root, tag)).map((mark) => [attribute(mark, "w:name") ?? "", attribute(mark, "w:id")])));
  const ends = ["w:moveFromRangeEnd", "w:moveToRangeEnd"].map((tag) => new Set(roots.flatMap((root) => collect(root, tag)).map((mark) => attribute(mark, "w:id"))));
  const [from, to] = names;
  if (!from.size && !to.size && !ends[0].size && !ends[1].size) return;
  if (from.size === to.size && [...from.keys()].every((name) => to.has(name)) && names.every((map, index) => map.size === ends[index].size && [...map.values()].every((id) => ends[index].has(id)))) return;
  const walk = (node: XmlElement) => {
    node.kids = node.kids.filter((kid) => !isElement(kid) || !/^w:move(?:From|To)Range(?:Start|End)$/.test(kid.name));
    for (const kid of elements(node)) { if (kid.name === "w:moveFrom") kid.name = "w:del"; else if (kid.name === "w:moveTo") kid.name = "w:ins"; walk(kid); }
  };
  const inDeletion = (node: XmlElement, deleted: boolean) => { for (const kid of elements(node)) { if (deleted && kid.name === "w:t") kid.name = "w:delText"; if (deleted && kid.name === "w:instrText") kid.name = "w:delInstrText"; if (kid.name !== "w:txbxContent") inDeletion(kid, deleted || kid.name === "w:del"); } };
  for (const root of roots) { walk(root); inDeletion(root, false); }
}

/** Word calls a file damaged when two things of one kind have one id. */
function uniqueIds(roots: XmlElement[]) {
  const marks: XmlElement[] = [];
  const drawings: XmlElement[] = [];
  const paragraphs: XmlElement[] = [];
  const controls: XmlElement[] = [];
  const bookmarks: Array<{ start: XmlElement; end: XmlElement }> = [];
  const met = new Set<XmlNode>();
  for (const root of roots) {
    const starts = new Map<string, XmlElement>();
    const walk = (node: XmlElement) => {
      // Pieces of one run share its formatting, and with it the tracked change in there.
      if (node.kids.some((kid) => met.has(kid))) node.kids = node.kids.map((kid) => (isElement(kid) && met.has(kid) ? clone(kid) : kid));
      for (const kid of elements(node)) {
        met.add(kid);
        if (kid.name === "mc:Fallback") continue; // The same drawing for older programs.
        if (CHANGES.test(kid.name)) marks.push(kid);
        else if (kid.name === "wp:docPr") drawings.push(kid);
        else if (kid.name === "w:p" && attribute(kid, "w14:paraId")) paragraphs.push(kid);
        else if (kid.name === "w:sdtPr" && child(kid, "w:id")) controls.push(kid);
        else if (kid.name === "w:bookmarkStart") starts.set(attribute(kid, "w:id") ?? "", kid);
        else if (kid.name === "w:bookmarkEnd") { const start = starts.get(attribute(kid, "w:id") ?? ""); if (start) bookmarks.push({ start, end: kid }); }
        walk(kid);
      }
    };
    walk(root);
  }
  const number = (nodes: XmlElement[], name: string, set: (index: number, value: string) => void, least = 1) => {
    const valid = nodes.map((node) => attribute(node, name) ?? "").map((value) => (/^\d{1,9}$/.test(value) ? Number(value) : 0));
    let next = Math.max(least - 1, ...valid);
    const taken = new Set<number>();
    valid.forEach((value, index) => { if (value >= least && !taken.has(value)) taken.add(value); else { next += 1; taken.add(next); set(index, String(next)); } });
  };
  // A zero is what a change of the editor has until here; one in the file counts as any other number.
  number(marks, "w:id", (index, value) => setAttribute(marks[index], "w:id", value));
  number(drawings, "id", (index, value) => setAttribute(drawings[index], "id", value));
  number(bookmarks.map(({ start }) => start), "w:id", (index, value) => { setAttribute(bookmarks[index].start, "w:id", value); setAttribute(bookmarks[index].end, "w:id", value); }, 0);
  const seen = new Set<string>();
  for (const paragraph of paragraphs) { const id = attribute(paragraph, "w14:paraId")!.toUpperCase(); if (seen.has(id)) { setAttribute(paragraph, "w14:paraId", null); setAttribute(paragraph, "w14:textId", null); } seen.add(id); }
  const used = new Set<string>();
  for (const properties of controls) { const id = attribute(child(properties, "w:id")!, "w:val") ?? ""; if (used.has(id)) properties.kids = properties.kids.filter((kid) => !isElement(kid) || kid.name !== "w:id"); used.add(id); }
}
