/**
 * What the editor engine cannot read from or write to a Word package, handled around it.
 *
 * prepareDocxForEditor() runs before the engine reads a file. The engine skips every
 * element it does not know together with the text inside it (moved text, right-to-left
 * overrides, custom XML, phonetic guides, controls around table rows, tables in notes),
 * and it reads headers from the last section only. The prepared copy says the same thing
 * in elements the engine reads. The user's file is never changed by it.
 *
 * carryPackageParts() runs after the engine wrote a file. It puts back what never was
 * document text: properties, custom XML data, embedded fonts, protection and other
 * settings, and the descriptions, links and mirroring of pictures.
 *
 * What neither can keep is listed by scanDocxFidelity (ui-guards.js).
 */
import type JSZipType from "jszip";
import type { DocxKeep } from "./docx-keep.ts";
import type { ReviewReader } from "./docx-review.ts";
import { listZipEntries, parseRelationships, readZipText } from "./ui-guards.js";

export type XmlElement = { name: string; attrs: string; kids: XmlNode[]; closed: boolean; /** The number of a block of the opened file (docx-keep.ts). */ origin?: number };
export type XmlNode = string | XmlElement;

export const loadZip = async (bytes: Uint8Array): Promise<JSZipType> => (await import("jszip")).default.loadAsync(bytes);

// ---- A small XML tree that writes back exactly what it read ----------------------

const TOKEN = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<![^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:[^>"']|"[^"]*"|'[^']*')*)>/g;

export function parseXmlTree(xml: string): XmlElement {
  const root: XmlElement = { name: "", attrs: "", kids: [], closed: false };
  const stack = [root];
  let at = 0;
  for (const match of xml.matchAll(TOKEN)) {
    const parent = stack[stack.length - 1];
    if (match.index > at) parent.kids.push(xml.slice(at, match.index));
    at = match.index + match[0].length;
    if (match[1]) {
      if (stack.length < 2 || parent.name !== match[1]) throw new Error("The document XML is not well formed.");
      stack.pop();
    } else if (match[2]) {
      const closed = match[3].endsWith("/");
      const element: XmlElement = { name: match[2], attrs: closed ? match[3].slice(0, -1) : match[3], kids: [], closed };
      parent.kids.push(element);
      if (!closed) stack.push(element);
    } else parent.kids.push(match[0]);
  }
  if (stack.length !== 1) throw new Error("The document XML is not well formed.");
  if (at < xml.length) root.kids.push(xml.slice(at));
  return root;
}

export function writeXmlTree(node: XmlNode): string {
  if (typeof node === "string") return node;
  const inner = node.kids.map(writeXmlTree).join("");
  if (!node.name) return inner;
  return node.closed && !inner ? `<${node.name}${node.attrs}/>` : `<${node.name}${node.attrs}>${inner}</${node.name}>`;
}

export const element = (name: string, attrs = "", kids: XmlNode[] = []): XmlElement => ({ name, attrs: attrs ? ` ${attrs}` : "", kids, closed: kids.length === 0 });
export const isElement = (node: XmlNode): node is XmlElement => typeof node !== "string";
export const elements = (node: XmlElement) => node.kids.filter(isElement);
export const child = (node: XmlElement | undefined, name: string) => node?.kids.find((kid): kid is XmlElement => isElement(kid) && kid.name === name);
export const attribute = (node: XmlElement, name: string) => new RegExp(`(?:^|\\s)${name}\\s*=\\s*(["'])([\\s\\S]*?)\\1`).exec(node.attrs)?.[2];

export function contains(node: XmlElement, names: ReadonlySet<string>): boolean {
  return elements(node).some((kid) => names.has(kid.name) || contains(kid, names));
}

export function collect(node: XmlElement, name: string, out: XmlElement[] = []): XmlElement[] {
  for (const kid of elements(node)) {
    if (kid.name === name) out.push(kid);
    collect(kid, name, out);
  }
  return out;
}

// ---- Before the engine reads the file --------------------------------------------

export type StoryKind = "body" | "band" | "notes";
type Story = { kind: StoryKind; linkWithAnchor: (relationshipId: string, anchor: string) => string | null };

const ONLY_CHILDREN = new Set(["w:moveTo", "w:customXml", "w:bdo", "w:dir"]);
const DRAWN = new Set(["pic:pic", "wps:wsp", "wpg:wgp"]);
const PICTURES = new Set(["pic:pic", "v:imagedata"]);
export const TEXTLESS = new Set(["w:pPr", "w:bookmarkStart", "w:bookmarkEnd", "w:proofErr", "m:oMathPara"]);

/** The branch of an mc:AlternateContent the engine can show; null keeps the element as it is. */
export function alternateBranch(node: XmlElement, inRun: boolean): XmlNode[] | null {
  const choice = child(node, "mc:Choice");
  const fallback = child(node, "mc:Fallback");
  const unreadable = choice && contains(choice, new Set(["w:drawing"])) && !contains(choice, DRAWN);
  if (fallback && (!choice || (unreadable && contains(fallback, PICTURES)))) return fallback.kids;
  // Inside a run the engine picks the choice itself; anywhere else it skips the element.
  return inRun ? null : choice?.kids ?? null;
}

/** A run with a phonetic guide: its base text, then the guide in parentheses. */
function withoutPhoneticGuide(run: XmlElement): XmlNode[] {
  const properties = child(run, "w:rPr");
  const part = (kids: XmlNode[]) => ({ ...run, closed: false, kids: properties ? [properties, ...kids] : kids });
  const out: XmlNode[] = [];
  let pending: XmlNode[] = [];
  const flush = () => { if (pending.length) out.push(part(pending)); pending = []; };
  for (const kid of run.kids) {
    if (kid === properties) continue;
    if (!isElement(kid) || kid.name !== "w:ruby") { pending.push(kid); continue; }
    flush();
    out.push(...elements(child(kid, "w:rubyBase") ?? element("w:rubyBase")));
    const guide = collect(child(kid, "w:rt") ?? element("w:rt"), "w:t").map(writeXmlTree).join("").replace(/<[^>]*>/g, "");
    if (guide) out.push(part([element("w:t", 'xml:space="preserve"', [`(${guide})`])]));
  }
  flush();
  return out;
}

/** The paragraphs of a table, for places where the engine reads paragraphs only. */
function tableParagraphs(table: XmlElement): XmlNode[] {
  return elements(table).flatMap((kid): XmlNode[] => (kid.name === "w:p" ? [kid] : kid.name === "w:tbl" || kid.name === "w:tr" || kid.name === "w:tc" ? tableParagraphs(kid) : []));
}

function readable(kids: XmlNode[], parent: string, story: Story, paragraphsOnly: boolean): XmlNode[] {
  return kids.flatMap((kid): XmlNode[] => {
    if (!isElement(kid)) return [kid];
    // Properties hold marks with the same names (a moved paragraph mark), never text.
    if (/^w:(?:rPr|trPr|tcPr|tblPr|sectPr)$/.test(kid.name)) return [kid];
    if (kid.name === "w:moveFrom") return [];
    if (ONLY_CHILDREN.has(kid.name)) return readable(kid.kids.filter((inner) => !isElement(inner) || inner.name !== "w:customXmlPr"), parent, story, paragraphsOnly);
    if (kid.name === "w:sdt" && (parent === "w:tbl" || parent === "w:tr")) return readable(child(kid, "w:sdtContent")?.kids ?? [], parent, story, paragraphsOnly);
    if (kid.name === "w:ins" && parent !== "w:p" && kid.kids.length) return readable(kid.kids, parent, story, paragraphsOnly);
    if (kid.name === "mc:AlternateContent") {
      const branch = alternateBranch(kid, parent === "w:r");
      if (branch) return readable(branch, parent, story, paragraphsOnly);
    }
    if (kid.name === "w:ptab") return [element("w:tab")];
    if (kid.name === "w:r" && child(kid, "w:ruby")) return readable(withoutPhoneticGuide(kid), parent, story, paragraphsOnly);
    // The engine turns a paragraph with a display equation into the equation alone.
    if (kid.name === "m:oMathPara" && parent === "w:p+") return elements(kid).filter((inner) => inner.name === "m:oMath");
    const inner = paragraphsOnly || kid.name === "w:txbxContent";
    if (kid.name === "w:tbl" && paragraphsOnly) return tableParagraphs({ ...kid, kids: readable(kid.kids, "w:tbl", story, true) });
    let attrs = kid.attrs;
    if (kid.name === "w:hyperlink") {
      const id = attribute(kid, "r:id");
      const anchor = attribute(kid, "w:anchor");
      const joined = id && anchor ? story.linkWithAnchor(id, anchor) : null;
      if (joined) attrs = attrs.replace(/\sw:anchor\s*=\s*(["'])[\s\S]*?\1/, "").replace(/(\sr:id\s*=\s*)(["'])[\s\S]*?\2/, (_whole, name: string) => `${name}"${joined}"`);
    }
    const mixed = kid.name === "w:p" && child(kid, "m:oMathPara") && elements(kid).some((other) => !TEXTLESS.has(other.name));
    const next = readable(kid.kids, mixed ? "w:p+" : /^w:(?:hyperlink|smartTag|fldSimple)$/.test(kid.name) ? "w:p" : kid.name, story, inner);
    return [{ ...kid, attrs, kids: next, closed: kid.closed && !next.length }];
  });
}

/** Whether the engine keeps this section break (it drops one that changes nothing it draws). */
function engineKeepsSection(section: XmlElement, last: XmlElement | undefined) {
  const type = attribute(child(section, "w:type") ?? element(""), "w:val");
  if (type === "continuous") return false;
  const size = (from: XmlElement | undefined) => { const page = child(from, "w:pgSz"); return page ? `${attribute(page, "w:w")} ${attribute(page, "w:h")}` : ""; };
  const numbering = child(section, "w:pgNumType");
  return type === "evenPage" || type === "oddPage" || Boolean(child(section, "w:pgBorders") || child(section, "w:lnNumType"))
    || (size(section) !== "" && size(section) !== size(last)) || Boolean(numbering && attribute(numbering, "w:start"));
}

/** A dropped section break still starts a new page: the paragraph after it says so. */
function keepPageBreaks(body: XmlElement) {
  const blocks = elements(body);
  const last = child(body, "w:sectPr");
  const sectionAt = (block: XmlElement) => (block.name === "w:sectPr" ? block : child(child(block, "w:pPr"), "w:sectPr"));
  blocks.forEach((block, index) => {
    const section = block.name === "w:p" ? sectionAt(block) : undefined;
    const next = blocks[index + 1];
    if (!section || next?.name !== "w:p" || engineKeepsSection(section, last)) return;
    // The type of a section says how that section itself begins.
    const following = blocks.slice(index + 1).map(sectionAt).find(Boolean);
    if (attribute(child(following, "w:type") ?? element(""), "w:val") === "continuous") return;
    let properties = child(next, "w:pPr");
    if (!properties) {
      properties = element("w:pPr");
      next.kids.unshift(properties);
      next.closed = false;
    }
    if (child(properties, "w:pageBreakBefore")) return;
    const style = properties.kids.findIndex((kid) => isElement(kid) && /^w:(?:pStyle|keepNext|keepLines)$/.test(kid.name));
    properties.kids.splice(style < 0 ? 0 : style + 1, 0, element("w:pageBreakBefore"));
    properties.closed = false;
  });
}

const EMPTY_BAND = { header: "word/simple-empty-header.xml", footer: "word/simple-empty-footer.xml" };
type BandReference = { kind: "header" | "footer"; type: string; id: string };

function sectionReferences(section: XmlElement): BandReference[] {
  return elements(section).flatMap((kid) => {
    const kind = /^w:(header|footer)Reference$/.exec(kid.name)?.[1] as BandReference["kind"] | undefined;
    const id = kind && attribute(kid, "r:id");
    return kind && id ? [{ kind, type: attribute(kid, "w:type") ?? "default", id }] : [];
  });
}

/**
 * The engine takes headers and footers from the last section's own references. A section
 * without a reference continues the one before it, so the last section gets the
 * references it inherits; a title page or even page without its own band gets an empty one.
 */
function completeLastSection(body: XmlElement, evenAndOdd: boolean, emptyBand: (kind: "header" | "footer") => string) {
  const sections = [...elements(body).filter((kid) => kid.name === "w:p").map((kid) => child(child(kid, "w:pPr"), "w:sectPr")), child(body, "w:sectPr")].filter((section): section is XmlElement => Boolean(section));
  const last = sections[sections.length - 1];
  if (!last || last !== child(body, "w:sectPr")) return false;
  const inherited = new Map<string, BandReference>();
  for (const section of sections) for (const reference of sectionReferences(section)) inherited.set(`${reference.kind} ${reference.type}`, reference);
  const own = new Set(sectionReferences(last).map((reference) => `${reference.kind} ${reference.type}`));
  const added: XmlNode[] = [];
  const add = (reference: BandReference) => added.push(element(`w:${reference.kind}Reference`, `w:type="${reference.type}" r:id="${reference.id}"`));
  const on = (section: XmlElement) => { const mark = child(section, "w:titlePg"); return Boolean(mark) && !/^(?:0|false|off)$/.test(attribute(mark!, "w:val") ?? ""); };
  const title = on(sections[0]) || on(last);
  if (title && !on(last)) {
    last.kids = last.kids.filter((kid) => !isElement(kid) || kid.name !== "w:titlePg");
    last.kids.push(element("w:titlePg"));
  }
  for (const [key, reference] of inherited) if (!own.has(key)) add(reference);
  for (const kind of ["header", "footer"] as const) {
    if (!inherited.has(`${kind} default`)) continue;
    if (title && !inherited.has(`${kind} first`)) add({ kind, type: "first", id: emptyBand(kind) });
    if (evenAndOdd && !inherited.has(`${kind} even`)) add({ kind, type: "even", id: emptyBand(kind) });
  }
  if (added.length) {
    last.kids.unshift(...added);
    last.closed = false;
  }
  return added.length > 0 || title;
}

// A story is only parsed when it has something to rewrite.
const REWRITTEN = /<(?:w:moveTo|w:moveFrom|w:customXml|w:bdo|w:dir|w:ruby|w:ptab|m:oMathPara|mc:AlternateContent)[\s/>]|<w:hyperlink\b[^>]*\sw:anchor=/;
const needsRewrite = (xml: string, kind: StoryKind) => REWRITTEN.test(xml)
  || (xml.includes("<w:tbl>") && (kind === "notes" || xml.includes("<w:sdt>") || xml.includes("<w:txbxContent>") || xml.includes("<w:ins ")));
const HYPERLINK_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
export const relationshipsPath = (part: string) => part.replace(/([^/]*)$/, "_rels/$1.rels");
export const escapeAttribute = (value: string) => value.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

export function resolveTarget(part: string, target: string) {
  const out: string[] = [];
  for (const piece of (target.startsWith("/") ? target.slice(1) : `${part.slice(0, part.lastIndexOf("/") + 1)}${target}`).split("/")) {
    if (piece === "..") out.pop();
    else if (piece && piece !== ".") out.push(piece);
  }
  return out.join("/");
}

export async function mainPart(read: (name: string) => Promise<string | null>) {
  const office = [...parseRelationships(await read("_rels/.rels")).values()].find((item) => /\/officeDocument$/i.test(item.type) && !item.external);
  return resolveTarget("", office?.target || "word/document.xml");
}

/**
 * The bytes to give the engine: the same bytes when it reads everything in them. A review
 * reader puts tokens for the comments and tracked changes into them (docx-review.ts), and a
 * keeper marks which paragraph and table is which, to find the original of each on a save
 * (docx-keep.ts).
 */
export async function prepareDocxForEditor(data: Uint8Array, review?: ReviewReader, keep?: DocxKeep): Promise<Uint8Array> {
  const entries = listZipEntries(data) as Map<string, { size: number }>;
  const read = async (name: string) => (entries.has(name) ? readZipText(data, entries.get(name) as never) : null);
  const main = await mainPart(read);
  const relationships = parseRelationships(await read(relationshipsPath(main)));
  const changed = new Map<string, string>();
  const partOf = (pattern: RegExp) => [...relationships.values()].filter((item) => pattern.test(item.type) && !item.external).map((item) => resolveTarget(main, item.target));

  let evenAndOdd = false;
  for (const name of partOf(/\/settings$/i)) {
    const settings = await read(name);
    const mark = settings && /<w:evenAndOddHeaders\b([^>]*)\/>/.exec(settings);
    if (!mark || /w:val\s*=\s*["'](?:0|false|off)["']/.test(mark[1])) continue;
    evenAndOdd = true;
    // The engine knows this setting under another name.
    changed.set(name, settings.replace(mark[0], () => `${mark[0]}<w:evenAndOddHeadersAndFooters/>`));
  }

  const stories: Array<[string, StoryKind]> = [
    [main, "body"],
    ...partOf(/\/(?:header|footer)$/i).map((name): [string, StoryKind] => [name, "band"]),
    ...partOf(/\/(?:footnotes|endnotes)$/i).map((name): [string, StoryKind] => [name, "notes"]),
  ];
  if (review) {
    const part = async (kind: string) => { const name = partOf(new RegExp(`/${kind}$`))[0]; return name ? read(name) : null; };
    review.open({
      comments: await part("comments"), commentsExtended: await part("commentsExtended"), commentsIds: await part("commentsIds"), commentsExtensible: await part("commentsExtensible"),
    }, (await Promise.all(stories.map(([name]) => read(name)))).filter((xml): xml is string => Boolean(xml)));
  }
  let emptyBands = "";
  for (const [name, kind] of stories) {
    const xml = await read(name);
    if (!xml) continue;
    const bands = kind === "body" && /<w:(?:header|footer)Reference\b/.test(xml) && (evenAndOdd || /<w:titlePg\b/.test(xml) || (xml.match(/<w:sectPr\b/g)?.length ?? 0) > 1);
    const breaks = kind === "body" && (xml.match(/<w:sectPr\b/g)?.length ?? 0) > 1;
    const reviewed = review?.wants(xml) ?? false;
    if (!bands && !breaks && !reviewed && !keep && !needsRewrite(xml, kind)) continue;
    const tree = parseXmlTree(xml);
    keep?.number(tree, name, kind);
    if (reviewed) review!.mark(tree, kind);
    const relationshipsName = relationshipsPath(name);
    let links = await read(relationshipsName);
    const targets = parseRelationships(links);
    const addRelationship = (type: string, target: string, external: boolean) => {
      let number = 1;
      while (links!.includes(`"simple${number}"`)) number += 1;
      links = links!.replace(/<\/Relationships>\s*$/, () => `<Relationship Id="simple${number}" Type="${type}" Target="${escapeAttribute(target)}"${external ? ' TargetMode="External"' : ""}/></Relationships>`);
      changed.set(relationshipsName, links);
      return `simple${number}`;
    };
    const story: Story = {
      kind,
      linkWithAnchor: (id, anchor) => {
        const target = targets.get(id);
        // The address of a link is split into a target and the part after "#".
        if (!target?.external || !links || target.target.includes("#")) return null;
        const plain = anchor.replace(/&(amp|lt|gt|quot|apos);/g, (_entity, entity: string) => ({ amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" })[entity]!);
        return addRelationship(HYPERLINK_TYPE, `${target.target}#${plain}`, true);
      },
    };
    tree.kids = readable(tree.kids, "", story, kind === "notes");
    const body = child(child(tree, "w:document"), "w:body");
    if (bands && body && links) {
      const ids = new Map<string, string>();
      completeLastSection(body, evenAndOdd, (bandKind) => {
        if (!ids.has(bandKind)) {
          const part = EMPTY_BAND[bandKind];
          const tag = bandKind === "header" ? "hdr" : "ftr";
          ids.set(bandKind, addRelationship(`http://schemas.openxmlformats.org/officeDocument/2006/relationships/${bandKind}`, `/${part}`, false));
          changed.set(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:${tag}>`);
          emptyBands += `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${bandKind}+xml"/>`;
        }
        return ids.get(bandKind)!;
      });
    }
    if (breaks && body) keepPageBreaks(body);
    keep?.mark(tree, name);
    changed.set(name, writeXmlTree(tree));
  }
  if (review?.hasShadows) changed.set(main, review.finish(changed.get(main) ?? await read(main) ?? ""));
  if (!changed.size) return data;
  if (emptyBands) {
    const types = await read("[Content_Types].xml");
    if (types) changed.set("[Content_Types].xml", types.replace(/<\/Types>\s*$/, () => `${emptyBands}</Types>`));
  }
  const zip = await loadZip(data);
  for (const [name, xml] of changed) zip.file(name, xml, { createFolders: false });
  return zip.generateAsync({ type: "uint8array", compression: "STORE" });
}

// ---- After the engine wrote the file ---------------------------------------------

const CARRIED_PACKAGE_PARTS = /\/(?:core-properties|extended-properties|custom-properties)$/i;
const CARRIED_DOCUMENT_PARTS = /\/(?:customXml|fontTable|glossaryDocument|people|theme)$/i;
// Settings the engine does not write, in schema order (Word needs the order).
const SETTINGS_ORDER = ["writeProtection", "removePersonalInformation", "removeDateAndTime", "displayBackgroundShape", "embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts", "mirrorMargins", "alignBordersAndEdges", "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter", "gutterAtTop", "trackRevisions", "doNotTrackMoves", "doNotTrackFormatting", "documentProtection", "defaultTabStop", "autoHyphenation", "consecutiveHyphenLimit", "hyphenationZone", "doNotHyphenateCaps", "evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting", "bookFoldPrintingSheets"];
const ENGINE_SETTINGS = new Set(["displayBackgroundShape", "defaultTabStop", "evenAndOddHeaders", "evenAndOddHeadersAndFooters"]);

function mergeSettings(written: string, original: string) {
  const source = child(parseXmlTree(original), "w:settings");
  const tree = parseXmlTree(written);
  const target = child(tree, "w:settings");
  if (!source || !target) return written;
  const present = new Set(elements(target).map((kid) => kid.name));
  const rank = (name: string) => SETTINGS_ORDER.indexOf(name === "w:evenAndOddHeadersAndFooters" ? "evenAndOddHeaders" : name.slice(2));
  const added = elements(source).filter((kid) => rank(kid.name) >= 0 && !ENGINE_SETTINGS.has(kid.name.slice(2)) && !present.has(kid.name));
  if (!added.length) return written;
  const early = [...elements(target).filter((kid) => rank(kid.name) >= 0), ...added].sort((left, right) => rank(left.name) - rank(right.name));
  target.kids = [...early, ...target.kids.filter((kid) => !isElement(kid) || rank(kid.name) < 0)];
  target.closed = false;
  return writeXmlTree(tree);
}

type PictureDetails = { descr?: string; title?: string; flipH?: string; flipV?: string; link?: string };
const DRAWING = /<w:drawing\b[\s\S]*?<\/w:drawing>/g;

/** The pictures of a story in order: the picture part and what the engine drops about it. */
function storyPictures(xml: string, part: string, relationships: ReturnType<typeof parseRelationships>) {
  // A linked picture keeps its address in the hyperlink around it or in its properties.
  const wrapped = new Map<string, string>();
  for (const link of xml.matchAll(/<w:hyperlink\b([^>]*)>([\s\S]*?)<\/w:hyperlink>/g)) {
    const id = /\sr:id\s*=\s*["']([^"']*)["']/.exec(link[1])?.[1];
    if (id) for (const drawing of link[2].matchAll(DRAWING)) wrapped.set(drawing[0], id);
  }
  return [...xml.matchAll(DRAWING)].flatMap((match) => {
    const embed = /<a:blip\b[^>]*\sr:embed\s*=\s*["']([^"']*)["']/.exec(match[0])?.[1];
    const media = embed ? relationships.get(embed) : undefined;
    if (!media || media.external) return [];
    const properties = /<wp:docPr\b([^>]*)>/.exec(match[0])?.[1] ?? "";
    const frame = /<a:xfrm\b([^>]*)>/.exec(match[0])?.[1] ?? "";
    const value = (source: string, name: string) => new RegExp(`\\s${name}\\s*=\\s*(["'])([\\s\\S]*?)\\1`).exec(source)?.[2] || undefined;
    const linkId = /<a:hlinkClick\b[^>]*\sr:id\s*=\s*["']([^"']+)["']/.exec(match[0])?.[1] ?? wrapped.get(match[0]);
    const link = linkId ? relationships.get(linkId) : undefined;
    const details: PictureDetails = { descr: value(properties, "descr"), title: value(properties, "title"), flipH: value(frame, "flipH"), flipV: value(frame, "flipV"), link: link?.external ? link.target : undefined };
    return [{ index: match.index, xml: match[0], media: resolveTarget(part, media.target), details }];
  });
}

export const STORY_PART = /^word\/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;

async function pictureKey(zip: JSZipType, name: string) {
  const bytes = await zip.file(name)?.async("uint8array");
  if (!bytes) return "";
  let hash = 2166136261;
  for (let index = 0; index < bytes.length; index += 1) hash = Math.imul(hash ^ bytes[index], 16777619);
  return `${bytes.length}:${hash >>> 0}`;
}

async function carryPictureDetails(from: JSZipType, to: JSZipType, sourceStories: string[]) {
  const known = new Map<string, PictureDetails[]>();
  const keys = new Map<string, string>();
  for (const name of sourceStories) {
    const xml = await from.file(name)?.async("string");
    if (!xml?.includes("<w:drawing")) continue;
    for (const picture of storyPictures(xml, name, parseRelationships(await from.file(relationshipsPath(name))?.async("string") ?? ""))) {
      if (!keys.has(picture.media)) keys.set(picture.media, await pictureKey(from, picture.media));
      const key = keys.get(picture.media)!;
      known.set(key, [...(known.get(key) ?? []), picture.details]);
    }
  }
  if (![...known.values()].flat().some((details) => Object.values(details).some(Boolean))) return false;
  let touched = false;
  const writtenKeys = new Map<string, string>();
  for (const name of Object.keys(to.files).filter((entry) => STORY_PART.test(entry))) {
    const xml = await to.file(name)!.async("string");
    if (!xml.includes("<w:drawing")) continue;
    let links = await to.file(relationshipsPath(name))?.async("string") ?? "";
    let out = "";
    let at = 0;
    for (const picture of storyPictures(xml, name, parseRelationships(links))) {
      if (!writtenKeys.has(picture.media)) writtenKeys.set(picture.media, await pictureKey(to, picture.media));
      const list = known.get(writtenKeys.get(picture.media)!);
      if (!list) continue;
      // Copies of one picture take their details in document order; an extra copy repeats the last.
      const details = list.length > 1 ? list.shift()! : list[0];
      let drawing = picture.xml;
      const text = (["descr", "title"] as const).filter((key) => details[key] && !picture.details[key]).map((key) => ` ${key}="${details[key]!.replace(/"/g, "&quot;")}"`).join("");
      let click = "";
      if (details.link && !picture.details.link && links) {
        let number = 1;
        while (links.includes(`"simple${number}"`)) number += 1;
        links = links.replace(/<\/Relationships>\s*$/, () => `<Relationship Id="simple${number}" Type="${HYPERLINK_TYPE}" Target="${escapeAttribute(details.link!)}" TargetMode="External"/></Relationships>`);
        to.file(relationshipsPath(name), links, { createFolders: false });
        click = `<a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="simple${number}"/>`;
      }
      if (text || click) drawing = drawing.replace(/<wp:docPr\b([^>]*?)\/>/, (_whole, attrs: string) => (click ? `<wp:docPr${attrs}${text}>${click}</wp:docPr>` : `<wp:docPr${attrs}${text}/>`));
      const flips = (["flipH", "flipV"] as const).filter((key) => details[key] && !picture.details[key]).map((key) => ` ${key}="${details[key]}"`).join("");
      if (flips) drawing = drawing.replace(/<a:xfrm\b/, (tag) => `${tag}${flips}`);
      if (drawing === picture.xml) continue;
      out += xml.slice(at, picture.index) + drawing;
      at = picture.index + picture.xml.length;
      touched = true;
    }
    if (at) to.file(name, out + xml.slice(at), { createFolders: false });
  }
  return touched;
}

/** The package without the settings that ask others not to change it (documentProtection, writeProtection). */
export async function withoutEditingRestriction(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await loadZip(bytes);
  const read = async (name: string) => await zip.file(name)?.async("string") ?? null;
  const main = await mainPart(read);
  const settings = [...parseRelationships(await read(relationshipsPath(main))).values()].find((item) => /\/settings$/i.test(item.type) && !item.external);
  const name = settings && resolveTarget(main, settings.target);
  const xml = name ? await read(name) : null;
  if (!name || !xml) return bytes;
  zip.file(name, xml.replace(/<((?:[\w.-]+:)?(?:documentProtection|writeProtection))\b[^>]*?(?:\/>|>\s*<\/\1>)/g, ""), { createFolders: false });
  // The same request as a number in the document properties.
  const properties = await read("docProps/app.xml");
  if (properties) zip.file("docProps/app.xml", properties.replace(/(<DocSecurity>)\d+(?=<)/, "$10"), { createFolders: false });
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

/** The written package with what the original package held beside the document text. */
export async function carryPackageParts(written: Uint8Array, original: Uint8Array | null | undefined): Promise<Uint8Array> {
  if (!original) return written;
  const [from, to] = await Promise.all([loadZip(original), loadZip(written)]);
  const text = async (zip: JSZipType, name: string) => await zip.file(name)?.async("string") ?? null;
  const [fromMain, toMain] = [await mainPart((name) => text(from, name)), await mainPart((name) => text(to, name))];
  let types = await text(to, "[Content_Types].xml") ?? "";
  const sourceTypes = await text(from, "[Content_Types].xml") ?? "";
  let changed = false;

  const copyType = (name: string) => {
    const quoted = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const override = new RegExp(`<Override\\b[^>]*PartName\\s*=\\s*["']/${quoted}["'][^>]*>`, "i").exec(sourceTypes)?.[0];
    const extension = name.slice(name.lastIndexOf(".") + 1);
    const byExtension = new RegExp(`<Default\\b[^>]*Extension\\s*=\\s*["']${extension}["'][^>]*>`, "i");
    if (override) types = types.replace(/<\/Types>\s*$/, () => `${override.replace(/\s*\/?>$/, "/>")}</Types>`);
    else if (!byExtension.test(types)) {
      const declared = byExtension.exec(sourceTypes)?.[0];
      if (declared) types = types.replace(/<Types\b[^>]*>/, (open) => `${open}${declared.replace(/\s*\/?>$/, "/>")}`);
    }
  };
  /** Copies a part and everything it points to; false when the name is taken. */
  const copyPart = async (name: string): Promise<boolean> => {
    if (to.file(name)) return false;
    const bytes = await from.file(name)?.async("uint8array");
    if (!bytes) return false;
    to.file(name, bytes, { createFolders: false, compression: "DEFLATE" });
    copyType(name);
    const links = await text(from, relationshipsPath(name));
    if (links) {
      to.file(relationshipsPath(name), links, { createFolders: false });
      for (const link of parseRelationships(links).values()) if (!link.external) await copyPart(resolveTarget(name, link.target));
    }
    return true;
  };
  const carry = async (fromPart: string, toPart: string, pattern: RegExp) => {
    const name = (part: string) => (part ? relationshipsPath(part) : "_rels/.rels");
    let links = await text(to, name(toPart));
    if (!links) return;
    const present = [...parseRelationships(links).values()].map((item) => item.type);
    for (const item of parseRelationships(await text(from, name(fromPart))).values()) {
      if (item.external || !pattern.test(item.type) || present.includes(item.type)) continue;
      const target = resolveTarget(fromPart, item.target);
      if (!await copyPart(target)) continue;
      let number = 1;
      while (links.includes(`"simple${number}"`)) number += 1;
      links = links.replace(/<\/Relationships>\s*$/, () => `<Relationship Id="simple${number}" Type="${item.type}" Target="/${escapeAttribute(target)}"/></Relationships>`);
      to.file(name(toPart), links, { createFolders: false });
      changed = true;
    }
  };
  await carry("", "", CARRIED_PACKAGE_PARTS);
  await carry(fromMain, toMain, CARRIED_DOCUMENT_PARTS);

  const fromRelationships = [...parseRelationships(await text(from, relationshipsPath(fromMain))).values()].filter((item) => !item.external);
  const settingsPart = fromRelationships.find((item) => /\/settings$/i.test(item.type));
  const settings = settingsPart ? await text(from, resolveTarget(fromMain, settingsPart.target)) : null;
  const writtenSettings = await text(to, "word/settings.xml");
  if (settings && writtenSettings) {
    const merged = mergeSettings(writtenSettings, settings);
    if (merged !== writtenSettings) {
      to.file("word/settings.xml", merged, { createFolders: false });
      changed = true;
    }
  }
  const stories = [fromMain, ...fromRelationships.filter((item) => /\/(?:header|footer|footnotes|endnotes)$/i.test(item.type)).map((item) => resolveTarget(fromMain, item.target))];
  if (await carryPictureDetails(from, to, [...new Set(stories)])) changed = true;
  if (!changed) return written;
  to.file("[Content_Types].xml", types, { createFolders: false });
  return to.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}
