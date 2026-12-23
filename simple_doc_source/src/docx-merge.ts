/**
 * Puts an edit into the original XML of a Word document.
 *
 * Every function here compares three versions of the same thing: the original (what is in
 * the file), the baseline (what the editor writes for the document as it was opened) and
 * the current one (what it writes now). Where baseline and current are the same, nothing
 * was edited and the original stays as it is; only a difference between them goes into the
 * original. So what the editor does not know is never touched by an edit next to it.
 *
 * docx-keep.ts uses this for a whole package.
 */
import { alternateBranch, attribute, child, collect, contains, element, elements, isElement, writeXmlTree, type XmlElement, type XmlNode } from "./docx-package.ts";
import type { Block, Row, Table } from "./docx-review.ts";

// ---- Attributes and text ---------------------------------------------------------

const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
export const decode = (text: string) => text.replace(/&(?:#x([\da-fA-F]+)|#(\d+)|(amp|lt|gt|quot|apos));/g, (_whole, hex: string, number: string, name: string) => (name ? ENTITIES[name] : String.fromCodePoint(hex ? parseInt(hex, 16) : Number(number))));
const encode = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const attributesOf = (node: XmlElement | undefined) => new Map([...(node?.attrs ?? "").matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((match) => [match[1], match[2] ?? match[3]] as const));
const writeAttributes = (values: Iterable<readonly [string, string]>) => [...values].map(([name, value]) => ` ${name}="${value.replace(/"/g, "&quot;")}"`).join("");
export function setAttribute(node: XmlElement, name: string, value: string | null) {
  const values = attributesOf(node);
  if (value === null) values.delete(name); else values.set(name, value);
  node.attrs = writeAttributes(values);
}
export const clone = <T extends XmlNode>(node: T): T => (typeof node === "string" ? node : { ...(node as XmlElement), kids: (node as XmlElement).kids.map(clone) } as T);
const xmlOf = (nodes: readonly XmlNode[] | undefined) => (nodes ?? []).map(writeXmlTree).join("");
const open = (node: XmlElement) => { node.closed = false; return node; };

// ---- Properties: three versions of one element -------------------------------------

const list = (names: string) => names.split(" ").map((name) => (name.includes(":") ? name : `w:${name}`));
/** The order of the schema; Word calls a file with another order damaged. */
const ORDER: Record<string, string[]> = {
  "w:pPr": list("pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange"),
  "w:rPr": list("ins del moveFrom moveTo rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath w14:glow w14:shadow w14:reflection w14:textOutline w14:textFill w14:scene3d w14:props3d w14:ligatures w14:numForm w14:numSpacing w14:stylisticSets w14:cntxtAlts rPrChange"),
  "w:tblPr": list("tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange"),
  "w:trPr": list("cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden ins del trPrChange"),
  "w:tcPr": list("cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange"),
  "w:sectPr": list("headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange"),
  "w:sdtPr": list("rPr alias tag id lock placeholder temporary showingPlcHdr dataBinding w15:dataBinding label tabIndex w15:color w15:appearance w15:webExtensionLinked w15:webExtensionCreated equation comboBox date docPartObj docPartList dropDownList picture richText text citation group bibliography w14:checkbox w15:repeatingSection w15:repeatingSectionItem"),
  "w:lvl": list("start numFmt lvlRestart pStyle isLgl suff lvlText lvlPicBulletId legacy lvlJc pPr rPr"),
  "w:style": list("name aliases basedOn next link autoRedefine hidden uiPriority semiHidden unhideWhenUsed qFormat locked personal personalCompose personalReply rsid pPr rPr tblPr trPr tcPr tblStylePr"),
  "w:tblStylePr": list("pPr rPr tblPr trPr tcPr"),
  "w:date": list("dateFormat lid storeMappedDataAs calendar"),
  "w14:checkbox": list("w14:checked w14:checkedState w14:uncheckedState"),
  "w:settings": list("writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge revisionView trackRevisions doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride styleLockTheme styleLockQFSet defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin doNotShadeFormData noPunctuationKerning characterSpacingControl printTwoOnOne strictFirstAndLastChars noLineBreaksAfter noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml ignoreMixedContent alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly useXSLTWhenSaving saveThroughXslt showXMLTags alwaysMergeEmptyNamespace updateFields hdrShapeDefaults footnotePr endnotePr compat docVars rsids m:mathPr attachedSchema themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator"),
};
const BORDERS = list("top left start bottom right end insideH insideV tl2br tr2bl between bar");
for (const name of ["w:tcBorders", "w:tblBorders", "w:tcMar", "w:tblCellMar"]) ORDER[name] = BORDERS;

/** Elements whose own children or attributes are merged; any other changed element is replaced. */
const MERGED = new Set([...Object.keys(ORDER), "w:spacing", "w:ind", "w:pgMar", "w:pgSz", "w:pgNumType"]);
const keyOf = (node: XmlElement) => (node.name === "w:tblStylePr" ? `${node.name} ${attribute(node, "w:type")}` : node.name === "w:lvl" ? `${node.name} ${attribute(node, "w:ilvl")}` : node.name);
const groups = (node: XmlElement | undefined) => {
  const out = new Map<string, XmlElement[]>();
  for (const kid of node ? elements(node) : []) out.set(keyOf(kid), [...(out.get(keyOf(kid)) ?? []), kid]);
  return out;
};
/** Attributes that say the same as another one and would win over it. */
const OVERRIDDEN: Record<string, Record<string, string[]>> = {
  "w:spacing": { "w:before": ["w:beforeLines"], "w:after": ["w:afterLines"], "w:line": ["w:lineRule"], "w:lineRule": ["w:line"] },
  "w:ind": { "w:left": ["w:leftChars", "w:start", "w:startChars"], "w:right": ["w:rightChars", "w:end", "w:endChars"], "w:firstLine": ["w:firstLineChars", "w:hanging", "w:hangingChars"], "w:hanging": ["w:hangingChars", "w:firstLine", "w:firstLineChars"] },
  "w:pgSz": { "w:w": ["w:code"], "w:h": ["w:code"] },
};

export function sortChildren(node: XmlElement) {
  const order = ORDER[node.name];
  if (!order) return node;
  const rank = (kid: XmlNode) => { const at = isElement(kid) ? order.indexOf(kid.name) : -1; return at < 0 ? order.length - 0.5 : at; };
  // An unknown element stays behind the one it follows, but before the change record at the end.
  node.kids = node.kids.filter(isElement).map((kid, index) => ({ kid, index })).sort((left, right) => rank(left.kid) - rank(right.kid) || left.index - right.index).map(({ kid }) => kid);
  return node;
}

/** The original with every difference between baseline and current in it; undefined when nothing is left. */
export function mergeElement(original: XmlElement | undefined, baseline: XmlElement | undefined, current: XmlElement | undefined, skip: ReadonlySet<string> = new Set()): XmlElement | undefined {
  const name = (original ?? current ?? baseline)?.name;
  if (!name) return undefined;
  const out: XmlElement = original ? { ...original, kids: [...original.kids] } : { name, attrs: "", kids: [], closed: true };
  const [before, after] = [attributesOf(baseline), attributesOf(current)];
  const values = attributesOf(original);
  const changed = [...new Set([...before.keys(), ...after.keys()])].filter((key) => before.get(key) !== after.get(key));
  for (const key of changed) {
    for (const other of OVERRIDDEN[name]?.[key] ?? []) { if (after.has(other)) values.set(other, after.get(other)!); else values.delete(other); }
    if (after.has(key)) values.set(key, after.get(key)!); else values.delete(key);
  }
  if (changed.length) out.attrs = writeAttributes(values);
  const [had, has, own] = [groups(baseline), groups(current), groups(original)];
  let touched = false;
  for (const key of new Set([...had.keys(), ...has.keys()])) {
    if (skip.has(key.split(" ")[0])) continue;
    const [old, next, mine] = [had.get(key), has.get(key), own.get(key)];
    if (xmlOf(old) === xmlOf(next)) continue;
    touched = true;
    let put = (next ?? []).map(clone);
    if (mine?.length === 1 && old?.length === 1 && next?.length === 1 && MERGED.has(next[0].name)) {
      const merged = mergeElement(mine[0], old[0], next[0]);
      put = merged ? [merged] : [];
    }
    const at = mine ? out.kids.indexOf(mine[0]) : out.kids.length;
    out.kids.splice(at, 0, ...put);
    if (mine) out.kids = out.kids.filter((kid) => !isElement(kid) || !mine.includes(kid) || put.includes(kid));
    // These draw over the plain colour of the text.
    if (key === "w:color" && name === "w:rPr") out.kids = out.kids.filter((kid) => !isElement(kid) || kid.name !== "w14:textFill");
  }
  if (touched) sortChildren(out);
  out.closed = !out.kids.length;
  return out.kids.length || out.attrs || (original && !original.kids.length) ? out : undefined;
}

// ---- What the merge works with -----------------------------------------------------

/** An element around text: a link, a control, a tracked change, a field, or one the editor does not know. */
export type Wrap = {
  kind: "sdt" | "link" | "field" | "change" | "other";
  /** What it says; two wraps of the editor are compared by it. */
  value: string;
  name: string;
  attrs: string;
  /** What stands before its content (the properties of a control, the code of a field). */
  before: XmlNode[];
  after: XmlNode[];
  content?: string;
  /** The text of a control in the original. */
  text?: string;
};
type Atom = {
  /** What the original and the editor's version of it have in common; null for what only the original has. */
  key: string | null;
  /** What the baseline and the current version have in common. */
  id: string;
  text?: string;
  /** Content of a run, or (outside) content of a paragraph. */
  nodes?: XmlNode[];
  outside?: boolean;
  style?: XmlElement;
  wraps: Wrap[];
  /** The object of the model it stands for. */
  owner?: string;
  /** Where its formatting comes from, for text that comes into a paragraph of another style. */
  look?: { original?: XmlElement; baseline?: XmlElement; current?: XmlElement; paragraph: string | null };
};
/** One block of the model as the editor wrote it. */
export type EditorBlock = { id: string; kind: string; model?: Block; side: EditorSide; node: XmlElement; beside: XmlElement[]; path: Wrap[]; xml?: string };
export type EditorSide = { models: Map<string, Block>; controls: Map<string, XmlElement> };
/** One block of the original. */
type Unit = { index: number; node: XmlElement; path: Wrap[]; before: XmlNode[]; baseline: EditorBlock[]; atoms?: Atom[]; baselineAtoms?: Atom[]; links?: Link[]; alive?: boolean; done?: boolean };
/** Atoms of the original and the ones of the baseline that stand for them. */
type Link = { original: number[]; baseline: number[] };
type Placed = { path: Wrap[]; nodes: XmlNode[]; /** The block of the original it is. */ from?: number };
/** Where new text looks for the original form of the formatting it has. */
type Hint = Unit | undefined;

export type MergeContext = {
  baseline: EditorSide;
  current: EditorSide;
  /** The number of the original block that a block of the model came from. */
  origins: ReadonlyMap<string, number>;
  /** Bookmarks the user added or removed; every other one stays where the original has it. */
  addedBookmarks: ReadonlySet<string>;
  removedBookmarks: ReadonlySet<string>;
  /** Names of the bookmarks of the original by their id. */
  bookmarkNames: ReadonlyMap<string, string>;
  /** A picture of the original: the relationship it uses here. */
  picture: (source: string, relationshipId: string) => void;
};

/** Thrown when the original and the editor's version of it do not fit together. */
export class MergeError extends Error {}

const COMMENT_MARKS = /^w:comment(?:RangeStart|RangeEnd|Reference)$/;
const HAS_COMMENT = /<w:comment(?:RangeStart|RangeEnd|Reference)\b/;
const same = (left: Wrap[], right: Wrap[]) => left.length === right.length && left.every((wrap, index) => wrap.value === right[index].value);
/** The beginning of a table of contents in its first line: its code, without the end of the field. */
function contentsHead(paragraph: XmlElement): XmlNode[] {
  const runs = paragraph.kids.filter((kid): kid is XmlElement => isElement(kid) && kid.name === "w:r");
  const type = (run: XmlElement) => elements(run).filter((kid) => kid.name === "w:fldChar").map((kid) => attribute(kid, "w:fldCharType"));
  const from = runs.findIndex((run) => type(run).includes("begin"));
  const to = runs.findIndex((run, index) => index >= from && type(run).includes("separate"));
  if (from < 0 || to < from) return [];
  const head = runs.slice(from, to + 1);
  const code = head.flatMap((run) => collect(run, "w:instrText")).map((node) => node.kids.filter((kid) => !isElement(kid)).join("")).join("");
  const depth = collect(paragraph, "w:fldChar").reduce((sum, node) => sum + (attribute(node, "w:fldCharType") === "begin" ? 1 : attribute(node, "w:fldCharType") === "end" ? -1 : 0), 0);
  return /^\s*TOC\b/.test(code) && depth === 1 ? head : [];
}
const isDeletion = (wrap: Wrap) => wrap.name === "w:del" || wrap.name === "w:moveFrom";
/** The style a paragraph of the original has. */
const styleIn = (properties?: XmlElement) => { const style = properties && child(properties, "w:pStyle"); return (style && attribute(style, "w:val")) ?? ""; };
const styleOf = (node: XmlElement) => styleIn(child(node, "w:pPr"));
const textIn = (node: XmlNode): string => (typeof node === "string" ? "" : node.name === "w:t" ? node.kids.filter((kid) => !isElement(kid)).join("") : node.name === "w:tab" ? "\t" : node.kids.map(textIn).join(""));

/** Deleted text has elements of its own. */
function forDeletion(nodes: XmlNode[], deleted: boolean): XmlNode[] {
  const names: Record<string, string> = deleted ? { "w:t": "w:delText", "w:instrText": "w:delInstrText" } : { "w:delText": "w:t", "w:delInstrText": "w:instrText" };
  return nodes.map((node) => (isElement(node) ? { ...node, name: names[node.name] ?? node.name, kids: node.name === "w:txbxContent" ? node.kids : forDeletion(node.kids, deleted) } : node));
}

/** Puts elements around the things that share them, in the order of the things. */
function nest<T extends { wraps: Wrap[] }>(items: T[], leaf: (items: T[], deleted: boolean) => XmlNode[], used: Set<Wrap>, depth = 0, deleted = false): XmlNode[] {
  const out: XmlNode[] = [];
  let at = 0;
  while (at < items.length) {
    const wrap = items[at].wraps[depth];
    let end = at + 1;
    while (end < items.length && items[end].wraps[depth] === wrap) end += 1;
    const part = items.slice(at, end);
    at = end;
    if (!wrap) { out.push(...leaf(part, deleted)); continue; }
    const gone = deleted || (wrap.kind === "change" && isDeletion(wrap));
    const inner = nest(part, leaf, used, depth + 1, gone);
    if (!wrap.name) { out.push(...forDeletion(wrap.before.map(clone), gone), ...inner, ...forDeletion(wrap.after.map(clone), gone)); continue; }
    const node = open(element(wrap.name));
    node.attrs = wrap.attrs;
    let before = wrap.before.map(clone);
    if (wrap.kind === "sdt") {
      const properties = before.find((kid): kid is XmlElement => isElement(kid) && kid.name === "w:sdtPr");
      // A control tied to data shows the data again when Word opens the file; what was typed would be gone.
      const typed = wrap.text !== undefined && inner.map(textIn).join("") !== wrap.text;
      if (properties && (typed || used.has(wrap))) properties.kids = properties.kids.filter((kid) => !isElement(kid) || !((typed && /^(?:w|w15):(?:dataBinding|showingPlcHdr)$/.test(kid.name)) || (used.has(wrap) && kid.name === "w:id")));
      used.add(wrap);
    } else if (wrap.kind === "change" && used.has(wrap)) before = [];
    node.kids = wrap.content ? [...before, { ...open(element(wrap.content)), kids: inner }, ...wrap.after.map(clone)] : [...before, ...inner, ...wrap.after.map(clone)];
    out.push(node);
  }
  return out;
}

// ---- Comparing two versions of a text ------------------------------------------------

/** Pairs of equal items as [left, right], by Myers' method; empty when the two have too little in common. */
function shortest(left: string[], right: string[]): Array<[number, number]> {
  const limit = Math.min(left.length + right.length, 3000);
  const reach = new Map<number, number>([[1, 0]]);
  const history: Array<Map<number, number>> = [];
  for (let steps = 0; steps <= limit; steps += 1) {
    history.push(new Map(reach));
    for (let line = -steps; line <= steps; line += 2) {
      let x = line === -steps || (line !== steps && (reach.get(line - 1) ?? -1) < (reach.get(line + 1) ?? -1)) ? reach.get(line + 1)! : reach.get(line - 1)! + 1;
      let y = x - line;
      while (x < left.length && y < right.length && left[x] === right[y]) { x += 1; y += 1; }
      reach.set(line, x);
      if (x < left.length || y < right.length) continue;
      const out: Array<[number, number]> = [];
      for (let step = steps; step >= 0; step -= 1) {
        const from = history[step];
        const diagonal = x - y;
        const previous = diagonal === -step || (diagonal !== step && (from.get(diagonal - 1) ?? -1) < (from.get(diagonal + 1) ?? -1)) ? diagonal + 1 : diagonal - 1;
        const startX = step ? from.get(previous)! : 0;
        const startY = step ? startX - previous : 0;
        while (x > startX && y > startY) { x -= 1; y -= 1; out.push([x, y]); }
        x = startX;
        y = startY;
      }
      return out.reverse();
    }
  }
  return [];
}

/** For every item on the right the equal one on the left, or -1. Compares words first, so that single letters do not match by chance. */
function align(left: string[], right: string[]): Int32Array {
  const out = new Int32Array(right.length).fill(-1);
  const words = (items: string[]) => {
    const found: Array<{ text: string; start: number; length: number }> = [];
    let open = false;
    items.forEach((item, index) => {
      const letter = /^c:[\p{L}\p{N}\p{M}]/u.test(item);
      const last = found[found.length - 1];
      if (letter && open) { last.text += item; last.length += 1; } else found.push({ text: item, start: index, length: 1 });
      open = letter;
    });
    return found;
  };
  let start = 0;
  while (start < left.length && start < right.length && left[start] === right[start]) { out[start] = start; start += 1; }
  let [leftEnd, rightEnd] = [left.length, right.length];
  while (leftEnd > start && rightEnd > start && left[leftEnd - 1] === right[rightEnd - 1]) { leftEnd -= 1; rightEnd -= 1; out[rightEnd] = leftEnd; }
  const [from, to] = [words(left.slice(start, leftEnd)), words(right.slice(start, rightEnd))];
  for (const [a, b] of shortest(from.map((word) => word.text), to.map((word) => word.text))) for (let index = 0; index < from[a].length; index += 1) out[start + to[b].start + index] = start + from[a].start + index;
  // A changed word keeps the letters before and after the change.
  let before = start;
  let at = start;
  while (at < rightEnd) {
    if (out[at] >= 0) { before = out[at] + 1; at += 1; continue; }
    let end = at;
    while (end < rightEnd && out[end] < 0) end += 1;
    let [low, high] = [before, end < rightEnd ? out[end] : leftEnd];
    let [first, last] = [at, end];
    while (first < last && low < high && left[low] === right[first]) { out[first] = low; first += 1; low += 1; }
    while (first < last && low < high && left[high - 1] === right[last - 1]) { last -= 1; high -= 1; out[last] = high; }
    before = high;
    at = end;
  }
  return out;
}

// ---- Reading paragraphs into atoms ---------------------------------------------------

const EMPTY_WRAPS: Wrap[] = [];
const fieldName = (code: string) => /^\s*(\S+)/.exec(code)?.[1]?.toUpperCase() ?? "";
const PAGE_FIELDS = new Set(["PAGE", "NUMPAGES"]);
const VISIBLE_WRAPPERS = new Set(["w:hyperlink", "w:smartTag", "w:customXml", "w:bdo", "w:dir", "w:sdt", "w:fldSimple", "w:ins", "w:del", "w:moveFrom", "w:moveTo"]);

/** Which object of the editor a drawing of the original becomes; null when it shows none. */
export function drawingKey(node: XmlElement): string | null {
  const shown = node.name === "mc:AlternateContent" ? alternateBranch(node, true) ?? child(node, "mc:Choice")?.kids ?? [] : [node];
  const holder = element("", "", shown);
  if (contains(holder, new Set(["wps:wsp", "wpg:wgp"]))) return "shape";
  if (contains(holder, new Set(["w:object"]))) return null;
  return contains(holder, new Set(["pic:pic", "v:imagedata"])) ? "pic" : null;
}

export class Merger {
  private context: MergeContext;
  private wraps = new Map<string, Wrap>();
  private updated = new Map<Wrap, Wrap>();
  private used = new Set<Wrap>();
  private styles = new Map<string, XmlElement | undefined>();
  private readonly every: Unit[] = [];
  private heads: Array<{ after: number; head: XmlNode[]; style: string }> = [];
  private readonly looks = new Map<string, XmlElement | undefined>();
  private readonly paragraphLooks = new Map<string, XmlElement | undefined>();
  /** Places where the original could not take the edit, so the editor's version stands there. */
  replaced = 0;

  constructor(context: MergeContext) { this.context = context; }

  // -- Atoms

  private wrapOf(node: XmlElement, original: boolean): Wrap {
    const { name, attrs } = node;
    if (name === "w:sdt") {
      const content = child(node, "w:sdtContent");
      const at = node.kids.indexOf(content!);
      if (original) return { kind: "sdt", value: "", name, attrs, before: node.kids.slice(0, at < 0 ? undefined : at), after: at < 0 ? [] : node.kids.slice(at + 1), content: "w:sdtContent", text: textIn(content ?? "") };
      const id = controlId(node) ?? "";
      return this.known(`sdt ${id}`, () => ({ kind: "sdt", value: id, name, attrs, before: [this.context.current.controls.get(id) ?? this.context.baseline.controls.get(id) ?? element("w:sdtPr")], after: [], content: "w:sdtContent" }));
    }
    const kind = name === "w:hyperlink" ? "link" : name === "w:fldSimple" ? "field" : /^w:(?:ins|del|moveFrom|moveTo)$/.test(name) ? "change" : "other";
    const value = `${name} ${kind === "field" ? fieldName(decode(attribute(node, "w:instr") ?? "")) : ["r:id", "w:anchor", "w:author", "w:date"].map((key) => attribute(node, key) ?? "").join("|")}`;
    const properties = node.kids.filter((kid) => isElement(kid) && /^w:(?:smartTagPr|customXmlPr)$/.test(kid.name));
    const make = (): Wrap => ({ kind, value, name, attrs, before: properties, after: [] });
    return original || kind === "field" ? make() : this.known(`${kind} ${value}`, make);
  }

  private known(key: string, make: () => Wrap) {
    let wrap = this.wraps.get(key);
    if (!wrap) this.wraps.set(key, wrap = make());
    return wrap;
  }

  private flatten(nodes: readonly XmlNode[], original: boolean, owner = "", wraps = EMPTY_WRAPS, out: Atom[] = []): Atom[] {
    for (const node of nodes) {
      if (!isElement(node) || node.name === "w:pPr" || COMMENT_MARKS.test(node.name) && original) continue;
      if (node.name === "w:r") { this.flattenRun(node, original, owner, wraps, out); continue; }
      if (VISIBLE_WRAPPERS.has(node.name)) {
        const wrap = this.wrapOf(node, original);
        const start = out.length;
        const content = node.name === "w:sdt" ? child(node, "w:sdtContent")?.kids ?? [] : node.kids.filter((kid) => !wrap.before.includes(kid));
        this.flatten(content, original, owner, [...wraps, wrap], out);
        const name = wrap.kind === "field" ? fieldName(decode(attribute(node, "w:instr") ?? "")) : "";
        // A wrapper without text (an empty control) and a page number stay whole.
        if (name && (PAGE_FIELDS.has(name) || !out.slice(start).some((atom) => atom.key !== null))) out.splice(start, Infinity, { key: `fld:${name}`, id: `fld:${attribute(node, "w:instr")}`, nodes: [node], outside: true, style: child(child(node, "w:r"), "w:rPr"), wraps });
        else if (out.length === start && original && wrap.kind !== "change") out.push({ key: null, id: "", nodes: [node], outside: true, wraps });
        continue;
      }
      if (/^m:oMath(?:Para)?$/.test(node.name)) { out.push({ key: "math", id: node.name === "m:oMathPara" ? `obj:${owner}` : `math:${writeXmlTree(node)}`, nodes: [node], outside: true, wraps, owner: node.name === "m:oMathPara" ? owner : undefined }); continue; }
      if (/^w:bookmark(?:Start|End)$/.test(node.name)) {
        const name = original ? this.context.bookmarkNames.get(attribute(node, "w:id") ?? "") ?? "" : attribute(node, "w:id") ?? "";
        if (original ? this.context.removedBookmarks.has(name) : !this.context.addedBookmarks.has(name)) continue;
      }
      if (node.name === "w:proofErr") continue;
      if (node.name === "mc:AlternateContent") { const key = original ? drawingKey(node) : "obj"; out.push({ key, id: "", nodes: [node], outside: true, wraps }); continue; }
      out.push({ key: original ? null : `x:${writeXmlTree(node)}`, id: `x:${writeXmlTree(node)}`, nodes: [node], outside: true, wraps });
    }
    return out;
  }

  private flattenRun(run: XmlElement, original: boolean, owner: string, wraps: Wrap[], out: Atom[]) {
    const style = child(run, "w:rPr");
    const put = (key: string | null, id: string, more: Partial<Atom>) => out.push({ key, id, style, wraps, ...more });
    for (const kid of run.kids) {
      if (!isElement(kid) || kid === style || kid.name === "w:lastRenderedPageBreak") continue;
      if (kid.name === "w:t" || kid.name === "w:delText") {
        let text = decode(kid.kids.filter((inner) => !isElement(inner)).join(""));
        if (original && attribute(kid, "xml:space") !== "preserve") text = text.trim();
        for (const letter of text) put(`c:${letter}`, `c:${letter}`, { text: letter });
      } else if (kid.name === "w:tab" || kid.name === "w:ptab") put("c:\t", "c:\t", { nodes: [kid] });
      else if (kid.name === "w:noBreakHyphen") put("c:‑", "c:‑", { nodes: [kid] });
      else if (kid.name === "w:br" || kid.name === "w:cr") put("br", "br", { nodes: [kid] });
      else if (kid.name === "w:sym") put("sym", `sym:${writeXmlTree(kid)}`, { nodes: [kid] });
      else if (/^w:(?:foot|end)noteReference$/.test(kid.name)) put(kid.name, `${kid.name} ${attribute(kid, "w:id")}`, { nodes: [kid] });
      else if (/^w:(?:drawing|pict|object)$|^mc:AlternateContent$/.test(kid.name)) {
        const key = drawingKey(kid);
        put(original ? key : key ?? "obj", `obj:${owner}`, { nodes: [kid], owner });
      } else if (COMMENT_MARKS.test(kid.name)) { if (!original) put(`x:${writeXmlTree(kid)}`, `x:${writeXmlTree(kid)}`, { nodes: [kid] }); }
      else if (kid.name === "w:ruby") put("ruby", "ruby", { nodes: [kid] });
      else put(original ? null : `x:${writeXmlTree(kid)}`, `x:${writeXmlTree(kid)}`, { nodes: [kid] });
    }
  }

  /** Complex fields: the runs from "begin" to "separate" and the one with "end" go around the result. */
  private fold(atoms: Atom[], original: boolean): Atom[] {
    const typeOf = (atom: Atom) => { const node = atom.nodes?.length === 1 ? atom.nodes[0] : undefined; return node && isElement(node) && node.name === "w:fldChar" ? attribute(node, "w:fldCharType") : undefined; };
    if (!atoms.some((atom) => typeOf(atom))) return atoms;
    type Field = { start: number; separate: number; end: number };
    const fields: Field[] = [];
    const stack: Field[] = [];
    atoms.forEach((atom, index) => {
      const type = typeOf(atom);
      if (type === "begin") stack.push({ start: index, separate: -1, end: -1 });
      else if (type === "separate" && stack.length) stack[stack.length - 1].separate = index;
      else if (type === "end" && stack.length) { const field = stack.pop()!; field.end = index; fields.push(field); }
    });
    const starts = new Map(fields.filter((field) => {
      const wraps = [field.start, field.separate, field.end].filter((at) => at >= 0).map((at) => atoms[at].wraps);
      return wraps.every((path) => path.length === wraps[0].length && path.every((wrap, index) => wrap === wraps[0][index]));
    }).map((field) => [field.start, field]));
    const build = (from: number, to: number): Atom[] => {
      const out: Atom[] = [];
      for (let at = from; at < to; at += 1) {
        const field = starts.get(at);
        if (!field || field.end >= to) { out.push(atoms[at]); continue; }
        const base = atoms[at].wraps.length;
        const inner = (first: number, last: number) => this.write(atoms.slice(first, last).map((atom) => ({ ...atom, wraps: atom.wraps.slice(base) })), false);
        const codeEnd = field.separate < 0 ? field.end : field.separate;
        const code = decode(atoms.slice(at, codeEnd).map((atom) => (atom.nodes ?? []).filter((node): node is XmlElement => isElement(node) && /^w:(?:del)?[iI]nstrText$/.test(node.name)).map((node) => node.kids.join("")).join("")).join(""));
        const name = fieldName(code);
        const result = field.separate < 0 ? [] : build(field.separate + 1, field.end);
        if (PAGE_FIELDS.has(name) || !result.some((atom) => atom.key !== null)) {
          const key = !original || PAGE_FIELDS.has(name) ? `fld:${name}` : null;
          out.push({ key, id: `fld:${code}`, nodes: inner(at, field.end + 1), outside: true, style: atoms[Math.min(field.end - 1, codeEnd + 1)].style, wraps: atoms[at].wraps });
        } else {
          const wrap: Wrap = { kind: name === "HYPERLINK" ? "link" : "field", value: name, name: "", attrs: "", before: inner(at, codeEnd + 1), after: inner(field.end, field.end + 1) };
          for (const atom of result) out.push({ ...atom, wraps: [...atom.wraps.slice(0, base), wrap, ...atom.wraps.slice(base)] });
        }
        at = field.end;
      }
      return out;
    };
    return build(0, atoms.length);
  }

  /** Atoms as the content of a paragraph. */
  private write(atoms: Atom[], deleted = false): XmlNode[] {
    return nest(atoms, (items, gone) => {
      const out: XmlNode[] = [];
      let run: XmlElement | null = null;
      let style = "";
      let text = null as XmlElement | null;
      let closed = false;
      for (const atom of items) {
        if (atom.outside) { out.push(...forDeletion(atom.nodes!.map(clone), gone)); run = null; continue; }
        const next = atom.style?.kids.length ? writeXmlTree(atom.style) : "";
        // Like Word: these have a run of their own.
        const alone = atom.nodes?.some((node) => isElement(node) && /^w:(?:commentReference|fldChar|instrText|delInstrText)$/.test(node.name)) ?? false;
        if (!run || next !== style || alone || closed) {
          closed = alone;
          out.push(run = open(element("w:r", "", next ? [clone(atom.style!)] : [])));
          style = next;
          text = null;
        }
        if (atom.text !== undefined) {
          if (!text) run.kids.push(text = element(gone ? "w:delText" : "w:t", 'xml:space="preserve"', [""]));
          text.kids[0] += encode(atom.text);
        } else {
          run.kids.push(...forDeletion(atom.nodes!.map(clone), gone));
          text = null;
        }
      }
      return out;
    }, this.used, 0, deleted);
  }

  // -- Wraps

  /** The original control with what the user set in it. */
  private control(wrap: Wrap, id: string): Wrap {
    const known = this.updated.get(wrap);
    if (known) return known;
    const [before, after] = [this.context.baseline.controls.get(id), this.context.current.controls.get(id)];
    let next = wrap;
    if (before && after && writeXmlTree(before) !== writeXmlTree(after)) {
      const properties = wrap.before.find((kid): kid is XmlElement => isElement(kid) && kid.name === "w:sdtPr");
      const merged = mergeElement(properties, before, after);
      next = { ...wrap, before: [...(merged ? [merged] : []), ...wrap.before.filter((kid) => kid !== properties)] };
    }
    this.updated.set(wrap, next);
    return next;
  }

  /** What stands around something the original has. */
  private around(original: Wrap[], baseline: Wrap[], current: Wrap[]): Wrap[] {
    if (!original.length && !baseline.length && !current.length) return original;
    let out = [...original];
    const added: Wrap[] = [];
    for (const kind of ["sdt", "link", "field", "change"] as const) {
      const [mine, before, after] = [original, baseline, current].map((path) => path.filter((wrap) => wrap.kind === kind));
      if (kind === "sdt") {
        if (mine.length === before.length) mine.forEach((wrap, index) => {
          const id = before[index].value;
          out = after.some((item) => item.value === id) ? out.map((item) => (item === wrap ? this.control(wrap, id) : item)) : out.filter((item) => item !== wrap);
        });
        added.push(...after.filter((wrap) => !before.some((item) => item.value === wrap.value)));
      } else if (!same(before, after)) {
        out = out.filter((wrap) => !mine.includes(wrap));
        added.push(...after);
      }
    }
    return [...out, ...added];
  }

  /** What stands around something new, between two neighbours that the original has. */
  private aroundNew(left: { original: Wrap[]; baseline: Wrap[] } | undefined, right: { original: Wrap[]; baseline: Wrap[] } | undefined, current: Wrap[]): Wrap[] {
    const inherited = new Set((left?.original ?? []).filter((wrap) => right?.original.includes(wrap)));
    let out: Wrap[] = [];
    const base = left ?? right;
    const taken = new Set<string>();
    if (base) {
      const kinds = new Map<Wrap["kind"], { side: typeof base; keep: boolean }>();
      for (const kind of ["sdt", "link", "field", "change"] as const) {
        const wanted = current.filter((wrap) => wrap.kind === kind);
        const side = [left, right].find((item) => item && wanted.length && same(item.baseline.filter((wrap) => wrap.kind === kind), wanted));
        if (side) { kinds.set(kind, { side, keep: true }); taken.add(kind); }
        else if (base.baseline.some((wrap) => wrap.kind === kind) || wanted.length) kinds.set(kind, { side: base, keep: false });
      }
      const paths = [...new Set([base, ...[...kinds.values()].map((item) => item.side)])];
      for (const side of paths) for (const wrap of side.original) {
        if (out.includes(wrap)) continue;
        const rule = kinds.get(wrap.kind);
        if (rule ? rule.keep && rule.side === side : inherited.has(wrap)) out.push(wrap);
      }
      out = out.map((wrap) => {
        if (wrap.kind !== "sdt") return wrap;
        const side = kinds.get("sdt")?.side ?? base;
        const [mine, before] = [side.original, side.baseline].map((path) => path.filter((item) => item.kind === "sdt"));
        return mine.length === before.length && mine.includes(wrap) ? this.control(wrap, before[mine.indexOf(wrap)].value) : wrap;
      });
    }
    // All text of a control or a link was replaced: it is still the one of the original.
    return [...out, ...current.filter((wrap) => !taken.has(wrap.kind)).map((wrap) => {
      const original = this.recognised.get(`${wrap.kind} ${wrap.value}`);
      return !original ? wrap : wrap.kind === "sdt" ? this.control(original, wrap.value) : original;
    })].filter((wrap, index, all) => wrap.kind !== "link" || all.findIndex((item) => item.kind === "link") === index);
  }

  // -- Blocks

  /** The blocks of an original container (body, cell, header, note, text box). */
  private units(kids: readonly XmlNode[], path: Wrap[], out: { units: Unit[]; loose: XmlNode[] }) {
    for (const kid of kids) {
      if (!isElement(kid) || COMMENT_MARKS.test(kid.name)) continue;
      if (kid.name === "w:p" || kid.name === "w:tbl") {
        out.units.push({ index: out.units.length, node: kid, path, before: out.loose, baseline: [] });
        out.loose = [];
      } else if (kid.name === "w:sdt" || kid.name === "w:customXml") {
        const count = out.units.length;
        const wrap = this.wrapOf(kid, true);
        this.units(kid.name === "w:sdt" ? child(kid, "w:sdtContent")?.kids ?? [] : kid.kids.filter((inner) => !wrap.before.includes(inner)), [...path, wrap], out);
        if (out.units.length === count) out.loose.push(kid);
      } else if (/^w:bookmarkStart$/.test(kid.name) && this.context.removedBookmarks.has(decode(attribute(kid, "w:name") ?? ""))) continue;
      else out.loose.push(kid);
    }
    return out;
  }

  /** The blocks in what the editor wrote for a container. */
  blocks(kids: readonly XmlNode[], side: EditorSide, path: Wrap[] = []): EditorBlock[] {
    return kids.flatMap((kid): EditorBlock[] => {
      if (!isElement(kid) || kid.name !== "w:sdt") return [];
      const content = child(kid, "w:sdtContent")?.kids ?? [];
      const ids = blockIds(kid);
      if (!ids) return this.blocks(content, side, [...path, this.wrapOf(kid, false)]);
      const nodes = content.filter(isElement);
      const parts = nodes.filter((node) => node.name === "w:p" || node.name === "w:tbl");
      const own = ids.filter((id) => !id.startsWith("review-"));
      return parts.map((node, index) => {
        const id = own[parts.length === own.length ? index : own.length - 1] ?? ids[0];
        const model = side.models.get(id);
        return { id, kind: model?.kind ?? (node.name === "w:tbl" ? "table" : "paragraph"), model, side, node, beside: parts.length === 1 ? nodes.filter((other) => other !== node) : [], path };
      });
    });
  }

  private compared(block: EditorBlock) {
    return block.xml ??= [...block.beside, block.node].map((node) => writeXmlTree(this.withoutKnown(node))).join("") + block.path.map((wrap) => ` ${wrap.value}` + writeXmlTree(block.side.controls.get(wrap.value) ?? "")).join("");
  }

  private withoutKnown(node: XmlElement): XmlElement {
    const known = (kid: XmlNode) => isElement(kid) && /^w:bookmark(?:Start|End)$/.test(kid.name) && !this.context.addedBookmarks.has(attribute(kid, "w:id") ?? "");
    if (known(node)) return element("");
    return { ...node, kids: node.kids.filter((kid) => !known(kid)).map((kid) => (isElement(kid) ? this.withoutKnown(kid) : kid)) };
  }

  private untouched(unit: Unit, blocks: EditorBlock[]) {
    if (unit.baseline.length !== blocks.length || !blocks.every((block, index) => block.id === unit.baseline[index].id && this.compared(block) === this.compared(unit.baseline[index]))) return false;
    if (blocks.some((block) => HAS_COMMENT.test(this.compared(block)))) return false;
    const xml = writeXmlTree(unit.node);
    if (HAS_COMMENT.test(xml)) return false;
    return !this.context.removedBookmarks.size || ![...xml.matchAll(/<w:bookmarkStart\b[^>]*\sw:name="([^"]*)"/g)].some((match) => this.context.removedBookmarks.has(decode(match[1])));
  }

  /** An original container with the edits of the editor's version of it. */
  container(kids: readonly XmlNode[], baseline: EditorBlock[], current: EditorBlock[], hint?: Hint, byPosition = false): XmlNode[] {
    const { units, loose } = this.units(kids, [], { units: [], loose: [] });
    this.every.push(...units);
    const byOrigin = new Map(units.map((unit) => [unit.node.origin, unit]));
    const home = new Map<string, Unit>();
    const synthetic = new Set<string>();
    if (byPosition && units.length !== baseline.length) throw new MergeError("The text of a text box could not be matched.");
    baseline.forEach((block, index) => {
      const unit = byPosition ? units[index] : byOrigin.get(this.context.origins.get(block.id) ?? -1);
      if (unit) { home.set(block.id, unit); unit.baseline.push(block); }
      else if (block.node.name !== "w:p" || this.flatten(block.node.kids, false).length || textIn(block.node)) throw new MergeError("A part of the text could not be matched with the original.");
      else synthetic.add(block.id);
    });
    const old = new Map(baseline.map((block) => [block.id, block]));
    const places: Placed[] = [];
    const contents: Array<{ after: number; head: XmlNode[]; style: string }> = [];
    let settled = 0;
    // Marks between blocks, and blocks the editor never showed, stay where they are.
    const settle = (end: number) => {
      for (; settled < end; settled += 1) {
        const unit = units[settled];
        if (unit.before.length) places.push({ path: unit.path, nodes: unit.before });
        if (!unit.baseline.length) places.push({ path: unit.path, nodes: [unit.node] });
      }
    };
    type Group = { unit?: Unit; blocks: EditorBlock[]; same: boolean };
    const sections: Group[] = [];
    for (const block of current) {
      const unit = home.get(block.id);
      if (!unit && synthetic.has(block.id) && this.compared(block) === this.compared(old.get(block.id)!)) continue;
      const last = sections[sections.length - 1];
      if (unit && last?.unit === unit) last.blocks.push(block); else sections.push({ unit, blocks: [block], same: false });
      if (unit) unit.alive = true;
    }
    const seen = new Set<Unit>();
    for (const group of sections) if (group.unit) { group.same = !seen.has(group.unit) && this.untouched(group.unit, group.blocks); seen.add(group.unit); }
    const isTable = (group: Group) => group.blocks[0].kind === "table";
    let previous: Unit | undefined = hint;
    const nextUnit = (from: number) => sections.slice(from).find((group) => group.unit)?.unit;
    for (let at = 0; at < sections.length;) {
      const group = sections[at];
      const { unit } = group;
      if (group.same || isTable(group)) {
        if (unit) settle(unit.index + 1);
        at += 1;
        const block = group.blocks[0];
        if (group.same) { if (!unit!.done) places.push({ path: unit!.path.map((wrap) => this.updated.get(wrap) ?? wrap), nodes: [unit!.node], from: unit!.index }); unit!.done = true; }
        else if (unit && !unit.done && unit.node.name === "w:tbl" && old.get(block.id)?.kind === "table") {
          places.push({ path: this.around(unit.path, old.get(block.id)!.path, block.path), nodes: [this.table(unit.node, old.get(block.id)!, block)] });
          unit.done = true;
        } else {
          const near = (item?: Unit) => item && { original: item.path, baseline: item.baseline[0]?.path ?? [] };
          places.push({ path: this.aroundNew(near(previous), near(nextUnit(at)), block.path), nodes: this.plain([block.node]) });
          if (unit) this.replaced += 1;
        }
        if (unit) previous = unit;
        continue;
      }
      let end = at;
      while (end < sections.length && !sections[end].same && !isTable(sections[end])) end += 1;
      const region = sections.slice(at, end);
      const own = new Set(region.flatMap((item) => (item.unit && !item.unit.done ? [item.unit] : [])));
      const [low, high] = [previous && units.includes(previous) ? previous.index : -1, nextUnit(end)?.index ?? units.length];
      for (const item of units) if (item.baseline.length && !item.alive && !item.done && item.index > low && item.index < high) own.add(item);
      const originals = [...own].filter((item) => item.node.name === "w:p").sort((left, right) => left.index - right.index);
      // A table in a note is a list of paragraphs in the editor.
      if (own.size > originals.length && [...own].some((item) => item.alive && item.node.name === "w:tbl")) this.replaced += 1;
      if (originals.length) settle(originals[0].index + 1);
      this.heads = [];
      places.push(...this.paragraphs(originals, region.flatMap((item) => item.blocks), home, old, previous, nextUnit(end)));
      contents.push(...this.heads);
      for (const item of own) item.done = true;
      if (originals.length) settle(originals[originals.length - 1].index + 1);
      previous = originals[originals.length - 1] ?? previous;
      at = end;
    }
    settle(units.length);
    if (loose.length) places.push({ path: [], nodes: loose });
    // The first line of a table of contents was deleted: the table begins with the next one.
    for (const unit of units) if (unit.baseline.length && !unit.alive && !unit.done && unit.node.name === "w:p") contents.push({ after: unit.index, head: contentsHead(unit.node), style: styleOf(unit.node) });
    const family = (style: string) => style.replace(/\d+$/, "");
    for (const { after, head, style } of contents) {
      const place = places.find((item) => (item.from ?? -1) > after);
      const node = place?.nodes.find((item): item is XmlElement => isElement(item) && item.name === "w:p");
      if (!head.length || !node || !family(style) || family(styleOf(node)) !== family(style)) continue;
      const at = node.kids.findIndex((kid) => isElement(kid) && kid.name === "w:pPr") + 1;
      place!.nodes = place!.nodes.map((item) => (item === node ? { ...node, kids: [...node.kids.slice(0, at), ...head.map(clone), ...node.kids.slice(at)], closed: false } : item));
    }
    return nest(places.map((place) => ({ wraps: place.path, nodes: place.nodes })), (items) => items.flatMap((item) => item.nodes), this.used);
  }

  /** What the editor wrote, without the marks that say which block is which. */
  plain(nodes: readonly XmlNode[]): XmlNode[] {
    return nodes.flatMap((node): XmlNode[] => {
      if (!isElement(node)) return [node];
      if (/^w:bookmark(?:Start|End)$/.test(node.name) && !this.context.addedBookmarks.has(attribute(node, "w:id") ?? "")) return [];
      if (node.name !== "w:sdt") return [{ ...node, kids: this.plain(node.kids) }];
      const content = this.plain(child(node, "w:sdtContent")?.kids ?? []);
      if (blockIds(node)) return content;
      const properties = this.context.current.controls.get(controlId(node) ?? "");
      return [{ ...node, kids: [properties ? clone(properties) : element("w:sdtPr"), { ...open(element("w:sdtContent")), kids: content }] }];
    });
  }

  /** The control or link of the original for each one of the editor. */
  private readonly recognised = new Map<string, Wrap>();
  private recognise(original: Wrap[], baseline: Wrap[]) {
    for (const kind of ["sdt", "link"] as const) {
      const [mine, before] = [original, baseline].map((path) => path.filter((wrap) => wrap.kind === kind));
      if (mine.length === before.length) mine.forEach((wrap, index) => { const key = `${kind} ${before[index].value}`; if (!this.recognised.has(key)) this.recognised.set(key, wrap); });
    }
  }

  private prepare(unit: Unit) {
    if (unit.links) return unit as Required<Pick<Unit, "atoms" | "baselineAtoms" | "links">> & Unit;
    const atoms = unit.atoms = unit.node.name === "w:p" ? this.fold(this.flatten(unit.node.kids, true), true) : [];
    const baseline = unit.baselineAtoms = this.joined(unit.baseline, () => true);
    const shown = atoms.flatMap((atom, index) => (atom.key === null ? [] : [index]));
    const pairs = align(shown.map((index) => atoms[index].key!), baseline.map((atom) => atom.key!));
    unit.links = [];
    // What does not fit stands for each other as a whole (a phonetic guide, a date the editor worked out).
    let last = -1;
    let waiting: number[] = [];
    const close = (until: number) => {
      const between = shown.slice(last + 1, until);
      if (between.length && waiting.length) unit.links!.push({ original: between, baseline: waiting });
      waiting = [];
    };
    pairs.forEach((left, right) => {
      if (left < 0) { waiting.push(right); return; }
      close(left);
      unit.links!.push({ original: [shown[left]], baseline: [right] });
      last = left;
    });
    close(shown.length);
    for (const link of unit.links) this.recognise(atoms[link.original[0]].wraps, baseline[link.baseline[0]].wraps);
    for (const link of unit.links) if (link.original.length === 1 && link.baseline.length === 1 && atoms[link.original[0]].key === "pic") {
      const model = this.context.baseline.models.get(baseline[link.baseline[0]].owner ?? "") as { src?: string } | undefined;
      const embed = collect(element("", "", atoms[link.original[0]].nodes), "a:blip").map((blip) => attribute(blip, "r:embed")).find(Boolean);
      if (model?.src && embed) this.context.picture(model.src, embed);
    }
    return unit as Required<Pick<Unit, "atoms" | "baselineAtoms" | "links">> & Unit;
  }

  /** The atoms of blocks that are one paragraph in the file. The editor ends a block at a line break and at a picture. */
  private joined(blocks: EditorBlock[], broken: (left: EditorBlock, right: EditorBlock) => boolean): Atom[] {
    return blocks.flatMap((block, index) => {
      const atoms = this.fold(this.flatten([...block.beside.filter((node) => node.name === "w:bookmarkStart"), ...block.node.kids, ...block.beside.filter((node) => node.name !== "w:bookmarkStart")], false, block.id), false);
      const last = blocks[index - 1];
      return last?.kind === "paragraph" && block.kind === "paragraph" && broken(last, block) ? [{ key: "br", id: "br", nodes: [element("w:br")], style: atoms[0]?.style, wraps: EMPTY_WRAPS }, ...atoms] : atoms;
    });
  }

  /**
   * For everything in the texts, one after another with a place for the end of each, the place where it
   * was in the units, or -1. A text is compared with its own paragraph first; what is left can only come
   * from another paragraph as a whole piece, when the user divided or joined them.
   */
  private pair(units: string[][], texts: Array<{ ids: string[]; own: number }>): Int32Array {
    const starts: number[] = [];
    let total = 0;
    for (const unit of units) { starts.push(total); total += unit.length + 1; }
    const out = new Int32Array(texts.reduce((sum, text) => sum + text.ids.length + 1, 0)).fill(-1);
    const taken = new Uint8Array(total);
    const begins: number[] = [];
    let begin = 0;
    for (const text of texts) { begins.push(begin); begin += text.ids.length + 1; }
    units.forEach((unit, number) => {
      const own = texts.flatMap((text, at) => (text.own === number ? [...text.ids.map((id, index) => ({ id, at: begins[at] + index })), { id: "", at: -1 }] : []));
      align([...unit, ""], own.map((item) => item.id)).forEach((from, at) => { if (from >= 0 && from < unit.length && own[at].at >= 0) { out[own[at].at] = starts[number] + from; taken[starts[number] + from] = 1; } });
    });
    const left = units.flatMap((unit, number) => [...unit.map((id, index) => ({ id, at: starts[number] + index })).filter((item) => !taken[item.at]), { id: "", at: -1 }]);
    const right = texts.flatMap((text, number) => [...text.ids.map((id, index) => ({ id, at: begins[number] + index })).filter((item) => out[item.at] < 0), { id: "", at: -1 }]);
    if (left.length === units.length || right.length === texts.length) return out;
    const found = align(left.map((item) => item.id), right.map((item) => item.id));
    for (let at = 0; at < right.length;) {
      let end = at + 1;
      if (found[at] < 0 || right[at].at < 0) { at = end; continue; }
      while (end < right.length && right[end].at === right[end - 1].at + 1 && found[end] === found[end - 1] + 1 && left[found[end]].at === left[found[end - 1]].at + 1) end += 1;
      const whole = right[at - 1]?.at !== right[at].at - 1 && right[end]?.at !== right[end - 1].at + 1;
      const rest = left[found[end - 1] + 1]?.at === -1 && left[found[at] - 1]?.at !== left[found[at]].at - 1;
      if (end - at >= 8 || whole || rest) for (let item = at; item < end; item += 1) out[right[item].at] = left[found[item]].at;
      at = end;
    }
    return out;
  }

  private paragraphs(units: Unit[], blocks: EditorBlock[], home: Map<string, Unit>, old: Map<string, EditorBlock>, previous: Unit | undefined, next: Unit | undefined): Placed[] {
    type Text = { blocks: EditorBlock[]; atoms: Atom[]; unit?: Unit };
    const properties = (block?: EditorBlock) => child(block?.node, "w:pPr");
    const startsPage = (block?: EditorBlock) => ["w:pageBreakBefore"].map((name) => Boolean(child(properties(block), name))).join();
    const texts: Text[] = [];
    let owner: EditorBlock | undefined;
    /** What the user changed about the place and the look of a part of a paragraph. */
    const changes = (block: EditorBlock) => {
      const [was, is] = [groups(properties(old.get(block.id))), groups(properties(block))];
      return [...new Set([...was.keys(), ...is.keys()])].filter((name) => !/^w:(?:spacing|pageBreakBefore|rPr|sectPr)$/.test(name) && xmlOf(was.get(name)) !== xmlOf(is.get(name))).sort().map((name) => name + xmlOf(is.get(name))).join();
    };
    for (const block of blocks) {
      const unit = home.get(block.id);
      const text = texts[texts.length - 1];
      const joins = Boolean(text && owner && unit && owner === text.blocks[text.blocks.length - 1] && home.get(owner.id) === unit && changes(owner) === changes(block) && unit.baseline.findIndex((item) => item.id === owner!.id) < unit.baseline.findIndex((item) => item.id === block.id) && startsPage(block) === startsPage(old.get(block.id)));
      if (joins) text.blocks.push(block); else texts.push({ blocks: [block], atoms: [] });
      if (unit) owner = block;
    }
    for (const text of texts) {
      text.unit = text.blocks.map((block) => home.get(block.id)).find(Boolean);
      text.atoms = this.joined(text.blocks, () => true);
    }
    const before: Array<{ unit: Unit; at: number } | null> = [];
    for (const unit of units) {
      this.prepare(unit).baselineAtoms.forEach((_atom, at) => before.push({ unit, at }));
      before.push(null);
    }
    const pairs = this.pair(units.map((unit) => unit.baselineAtoms!.map((atom) => atom.id)), texts.map((text) => ({ ids: text.atoms.map((atom) => atom.id), own: text.unit ? units.indexOf(text.unit) : -1 })));
    const kept = new Set<string>();
    for (const at of pairs) if (at >= 0 && before[at]) kept.add(`${before[at]!.unit.index} ${before[at]!.at}`);
    const linkOf = units.map((unit) => { const map = new Map<number, Link>(); for (const link of unit.links!) for (const at of link.baseline) map.set(at, link); return map; });
    const whole = (unit: Unit, link: Link) => link.baseline.every((at) => kept.has(`${unit.index} ${at}`));
    const linked = units.map((unit) => new Set(unit.links!.flatMap((link) => link.original)));
    const survives = units.map((unit, index) => unit.alive || [...unit.baselineAtoms!.keys()].some((at) => kept.has(`${unit.index} ${at}`) && linkOf[index].has(at)));
    units.forEach((unit, index) => {
      const head = survives[index] ? [] : contentsHead(unit.node);
      if (head.length) this.heads.push({ after: unit.index, head, style: styleOf(unit.node) });
    });
    const written = units.map(() => new Set<number>());
    // A page that the user no longer starts: the break is in the text of the original.
    units.forEach((unit, index) => {
      for (const block of blocks) {
        const was = old.get(block.id);
        if (home.get(block.id) !== unit || !was || startsPage(was) === startsPage(block) || startsPage(block) === "true" || child(child(unit.node, "w:pPr"), "w:pageBreakBefore")) continue;
        const at = unit.atoms!.findIndex((atom, place) => atom.key === "br" && !written[index].has(place) && atom.nodes!.some((node) => isElement(node) && attribute(node, "w:type") === "page"));
        if (at >= 0) written[index].add(at);
      }
    });
    const lastOf = new Map<Unit, Text>();
    for (const text of texts) if (text.unit) lastOf.set(text.unit, text);

    const reference = (unit: Unit | undefined, at: number) => {
      if (!unit) return undefined;
      const link = linkOf[units.indexOf(unit)]?.get(at) ?? unit.links!.find((item) => item.baseline.includes(at));
      return link && { original: unit.atoms![link.original[0]], baseline: unit.baselineAtoms![at], from: styleOf(unit.node) };
    };
    type Near = { original: Atom; baseline: Atom; from: string };
    let index = -1;
    const flat = texts.flatMap((text) => [...text.atoms, null]);
    const nearest = (from: number, step: number): { near?: Near; at: number } => {
      for (let at = from; at >= 0 && at < flat.length; at += step) {
        const place = pairs[at] >= 0 ? before[pairs[at]] : null;
        const near = place ? reference(place.unit, place.at) : undefined;
        if (near) return { near, at: pairs[at] };
        if (!flat[at]) break; // Another paragraph.
      }
      return { at: -1 };
    };
    const styleXml = (atom?: Atom) => (atom?.style ? writeXmlTree(atom.style) : "");
    const others = [previous, next].filter((unit): unit is Unit => Boolean(unit && unit.node.name === "w:p" && !units.includes(unit)));
    /** Text of the original that looked like this new text in the editor. */
    const model = (atom: Atom, from: number): Near | undefined => {
      const [left, right] = [nearest(from, -1), nearest(from, 1)];
      const wanted = styleXml(atom);
      const text = (near?: Near) => (near && near.original.key?.startsWith("c:") ? near : undefined);
      const candidates: Array<Near | undefined> = [];
      for (let at = left.at + 1; left.at >= 0 && at < (right.at < 0 ? before.length : right.at); at += 1) { const place = before[at]; if (place) candidates.push(text(reference(place.unit, place.at))); }
      candidates.push(text(left.near), text(right.near));
      const exact = candidates.find((near) => near && styleXml(near.baseline) === wanted);
      if (exact) return exact;
      for (const unit of [...units, ...others]) {
        const { baselineAtoms, links } = this.prepare(unit);
        for (const link of links) if (styleXml(baselineAtoms[link.baseline[0]]) === wanted) { const near = text({ original: unit.atoms![link.original[0]], baseline: baselineAtoms[link.baseline[0]], from: styleOf(unit.node) }); if (near) return near; }
      }
      return candidates.find(Boolean);
    };

    return texts.map((text): Placed => {
      const out: Atom[] = [];
      let place: { unit: Unit; at: number } | null = null; // The last original atom in this paragraph.
      const flush = (at: number, unitAt: number) => {
        units.forEach((unit, number) => {
          if (number > unitAt || !survives[number]) return;
          // What belongs to another paragraph of its own waits for it.
          if (unit !== text.unit && lastOf.has(unit) && number !== unitAt) return;
          unit.atoms!.forEach((atom, position) => {
            if (number === unitAt && position >= at) return;
            if (linked[number].has(position) || written[number].has(position)) return;
            written[number].add(position);
            out.push(atom);
          });
        });
      };
      for (const atom of text.atoms) {
        index += 1;
        const source = pairs[index] >= 0 ? before[pairs[index]] : null;
        const unitAt = source ? units.indexOf(source.unit) : -1;
        const link = source ? linkOf[unitAt].get(source.at) : undefined;
        // Only the editor writes this; comments are written anew on every save.
        if (source && !link && !(atom.nodes ?? []).some((node) => isElement(node) && COMMENT_MARKS.test(node.name))) continue;
        if (source && link && whole(source.unit, link)) {
          const first = link.baseline[0];
          if (source.at !== first) continue;
          const was = source.unit.baselineAtoms![first];
          flush(link.original[0], unitAt);
          for (const position of link.original) {
            const mine = source.unit.atoms![position];
            written[unitAt].add(position);
            const wraps = this.around(mine.wraps, was.wraps, atom.wraps);
            const fresh = this.style(mine.style, was.style, atom.style);
            const single = link.original.length === 1 && link.baseline.length === 1;
            const nodes = mine.outside && fresh !== mine.style && mine.key?.startsWith("fld:") ? this.styledRuns(mine.nodes!, was.style, atom.style) : single && mine.nodes && atom.owner && atom.id === was.id && mine.key !== null ? this.object(mine, was, atom) : mine.nodes;
            out.push({ ...mine, nodes, wraps, style: fresh, look: { original: mine.style, baseline: was.style, current: atom.style, paragraph: styleOf(source.unit.node) } });
          }
          place = { unit: source.unit, at: link.original[link.original.length - 1] };
          continue;
        }
        // New here. It stands before the marks at this place, except the ends of what came before. At the
        // end of a paragraph it stands before those too: a longer heading is whole in its bookmark.
        if (place && [...linked[units.indexOf(place.unit)]].some((position) => position > place!.at)) {
          const { unit } = place;
          const number = units.indexOf(unit);
          for (let position = place.at + 1; position < unit.atoms!.length; position += 1) {
            const mark = unit.atoms![position];
            const node = mark.nodes?.[0];
            if (mark.key !== null || !node || !isElement(node) || !/^w:(?:bookmarkEnd|permEnd)$/.test(node.name)) break;
            if (written[number].has(position)) continue;
            written[number].add(position);
            out.push(mark);
          }
        }
        const [left, right] = [nearest(index, -1).near, nearest(index, 1).near];
        const near = (item?: Near) => item && { original: item.original.wraps, baseline: item.baseline.wraps };
        const like = atom.key?.startsWith("x:") ? undefined : model(atom, index);
        out.push({ ...atom, nodes: atom.nodes && this.plain(atom.nodes), wraps: this.aroundNew(near(left), near(right), atom.wraps), style: like ? this.style(like.original.style, like.baseline.style, atom.style) : atom.style, look: atom.text === undefined ? undefined : { original: like?.original.style, baseline: like?.baseline.style, current: atom.style, paragraph: like?.from ?? null } });
      }
      index += 1;
      if (text.unit || place) {
        const unit = place?.unit ?? text.unit!;
        const number = units.indexOf(unit);
        if (number >= 0) {
          // Marks behind the end of a divided paragraph belong to its last part.
          let end = Infinity;
          for (let at = index + 1; at < flat.length; at += 1) {
            const source = pairs[at] >= 0 ? before[pairs[at]] : null;
            const link = source?.unit === unit ? linkOf[number].get(source.at) : undefined;
            if (link) { end = place ? place.at + 1 : link.original[0]; break; }
          }
          flush(end, Math.max(number, text.unit && end === Infinity ? units.indexOf(text.unit) : -1));
        }
      }
      return this.paragraph(text, out, place, units, old, lastOf, previous, next, home);
    });
  }

  private paragraph(text: { blocks: EditorBlock[]; unit?: Unit }, atoms: Atom[], place: { unit: Unit; at: number } | null, units: Unit[], old: Map<string, EditorBlock>, lastOf: Map<Unit, unknown>, previous: Unit | undefined, next: Unit | undefined, home: Map<string, Unit>): Placed {
    const properties = (block?: EditorBlock) => child(block?.node, "w:pPr");
    const lead = text.blocks.find((block) => home.get(block.id) === text.unit && block.kind === "paragraph") ?? text.blocks[0];
    const first = (unit?: Unit) => unit?.baseline.find((block) => block.kind === "paragraph") ?? unit?.baseline[0];
    const comparable = (node?: XmlElement) => (node ? node.kids.filter((kid) => !isElement(kid) || kid.name !== "w:rPr").map(writeXmlTree).join("") : "");
    let unit = text.unit ?? place?.unit;
    let before = unit && home.has(lead.id) && home.get(lead.id) === unit && lead.kind !== "paragraph" ? properties(old.get(lead.id)) : properties(first(unit));
    const after = properties(lead);
    if (!unit) {
      unit = [previous, ...units, next].find((item) => item?.node.name === "w:p" && comparable(properties(first(item))) === comparable(after));
      before = properties(first(unit));
    }
    const mine = unit && child(unit.node, "w:pPr");
    let merged = unit ? mergeElement(mine, before, after, new Set(["w:rPr"])) : after && clone(after);
    // A picture moves with the paragraph it is in.
    if (unit && lead.kind === "paragraph") for (const block of text.blocks) {
      const was = old.get(block.id);
      if (block.kind !== "paragraph" && was) merged = mergeElement(merged, properties(was), properties(block), new Set(["w:rPr", "w:spacing"])) ?? merged;
    }
    const target = styleIn(merged);
    if (merged && (!unit || target !== styleOf(unit.node))) merged = this.withoutUsual(merged, before, after, target);
    const [markBefore, markAfter, markMine] = [child(before, "w:rPr"), child(after, "w:rPr"), child(mine, "w:rPr")];
    const isMark = (kid: XmlNode) => isElement(kid) && /^w:(?:ins|del|moveFrom|moveTo)$/.test(kid.name);
    const marks = (node?: XmlElement) => (node?.kids ?? []).filter(isMark);
    const formatting = (node?: XmlElement) => (node && node.kids.some((kid) => !isMark(kid)) ? { ...node, kids: node.kids.filter((kid) => !isMark(kid)) } : undefined);
    let mark: XmlElement | undefined;
    if (unit && unit === text.unit) {
      mark = formatting(markMine);
      if (formatting(markBefore) && formatting(markAfter)) mark = mergeElement(mark, formatting(markBefore), formatting(markAfter));
      const changes = xmlOf(marks(markBefore)) === xmlOf(marks(markAfter)) ? marks(markMine) : marks(markAfter);
      if (changes.length) mark = { ...(mark ?? element("w:rPr")), closed: false, kids: [...changes, ...(mark?.kids ?? [])] };
    } else {
      mark = unit ? formatting(markMine) : undefined;
      if (!mark && !atoms.length) mark = formatting(markAfter);
      if (marks(markAfter).length) mark = { ...(mark ?? element("w:rPr")), closed: false, kids: [...marks(markAfter), ...(mark?.kids ?? [])] };
    }
    if (merged) {
      const drop = new Set(["w:rPr"]);
      if (unit !== text.unit) drop.add("w:pPrChange");
      // A section ends once, at the last part of a divided paragraph.
      if (child(mine, "w:sectPr") && !child(before, "w:sectPr") && (unit !== text.unit || lastOf.get(unit!) !== text)) drop.add("w:sectPr");
      merged = { ...merged, kids: merged.kids.filter((kid) => !isElement(kid) || !drop.has(kid.name)) };
      if (mark?.kids.length) merged.kids.push(mark);
      sortChildren(merged);
    } else if (mark?.kids.length) merged = element("w:pPr", "", [mark]);
    // A link is never in a link; the inner one is the text's own.
    for (const atom of atoms) {
      const links = atom.wraps.filter((wrap) => wrap.name === "w:hyperlink");
      if (links.length > 1) atom.wraps = atom.wraps.filter((wrap) => wrap.name !== "w:hyperlink" || wrap === links[links.length - 1]);
    }
    for (const atom of atoms) if (atom.look && atom.look.paragraph !== target) atom.style = this.restyled(atom, target);
    const node: XmlElement = { name: "w:p", attrs: unit && unit === text.unit ? unit.node.attrs : "", kids: [...(merged?.kids.length ? [open(merged)] : []), ...this.write(atoms)], closed: false };
    const was = old.get(lead.id);
    const near = (item?: Unit) => item && { original: item.path, baseline: item.baseline[0]?.path ?? [] };
    const path = text.unit && was ? this.around(text.unit.path, was.path, lead.path) : this.aroundNew(near(place?.unit ?? units.find((item) => item.done) ?? previous ?? units[0]), near(next ?? units[units.length - 1]), lead.path);
    return { path, nodes: [node], from: text.unit?.index };
  }

  /** A field that is kept whole, with the formatting the user gave it. */
  private styledRuns(nodes: XmlNode[], baseline?: XmlElement, current?: XmlElement): XmlNode[] {
    return nodes.map((node) => {
      if (!isElement(node)) return node;
      if (node.name !== "w:r") return { ...node, kids: this.styledRuns(node.kids, baseline, current) };
      const style = this.style(child(node, "w:rPr"), baseline, current);
      return { ...node, kids: [...(style?.kids.length ? [clone(style)] : []), ...node.kids.filter((kid) => !isElement(kid) || kid.name !== "w:rPr")], closed: false };
    });
  }

  /** How plain text looks in paragraphs of a style, as the editor writes it. */
  private lookOf(paragraph: string): XmlElement | undefined {
    if (!this.looks.has(paragraph)) this.looks.set(paragraph, this.every.filter((unit) => unit.node.name === "w:p" && styleOf(unit.node) === paragraph && unit.baseline.length).flatMap((unit) => {
      const { atoms, baselineAtoms, links } = this.prepare(unit);
      return links.filter((link) => { const atom = atoms[link.original[0]]; return atom.key?.startsWith("c:") && !atom.style?.kids.length; }).slice(0, 1).map((link) => baselineAtoms[link.baseline[0]].style);
    })[0]);
    return this.looks.get(paragraph);
  }

  /** What a paragraph says besides its style, when it now has another one. */
  private withoutUsual(properties: XmlElement, before: XmlElement | undefined, after: XmlElement | undefined, paragraph: string): XmlElement {
    if (!this.paragraphLooks.has(paragraph)) {
      const plain = this.every.find((unit) => unit.node.name === "w:p" && styleOf(unit.node) === paragraph && unit.baseline.length === 1 && unit.baseline[0].kind === "paragraph" && elements(child(unit.node, "w:pPr") ?? element("")).every((kid) => /^w:(?:pStyle|rPr|sectPr|pPrChange)$/.test(kid.name)));
      this.paragraphLooks.set(paragraph, child(plain?.baseline[0].node, "w:pPr"));
    }
    const [usual, had, has] = [groups(this.paragraphLooks.get(paragraph)), groups(before), groups(after)];
    const drop = new Set([...usual.keys()].filter((name) => name !== "w:pStyle" && xmlOf(usual.get(name)) === xmlOf(has.get(name)) && xmlOf(had.get(name)) !== xmlOf(has.get(name))));
    return { ...properties, kids: properties.kids.filter((kid) => !isElement(kid) || !drop.has(keyOf(kid))) };
  }

  /** The formatting of text that is now in a paragraph of another style: it says what the style does not. */
  private restyled(atom: Atom, paragraph: string): XmlElement | undefined {
    const { original, baseline, current } = atom.look!;
    const native = this.lookOf(paragraph);
    if (!native || !current) return atom.look!.paragraph === null || original !== atom.style ? atom.style : mergeElement(original, undefined, current);
    const [plain, had, has] = [groups(native), groups(baseline), groups(current)];
    const out: XmlElement = original ? { ...original, kids: [...original.kids] } : element("w:rPr");
    for (const name of new Set([...plain.keys(), ...has.keys()])) {
      const next = has.get(name);
      const usual = xmlOf(next) === xmlOf(plain.get(name));
      if (usual && xmlOf(had.get(name)) === xmlOf(next)) continue;
      out.kids = out.kids.filter((kid) => !isElement(kid) || !(groups({ ...out, kids: [kid] }).has(name)));
      if (!usual) out.kids.push(...(next ?? []).map(clone));
    }
    sortChildren(out);
    out.closed = !out.kids.length;
    return out.kids.length ? out : undefined;
  }

  /** The formatting of text: the original's, with what the user changed. */
  private style(original?: XmlElement, baseline?: XmlElement, current?: XmlElement): XmlElement | undefined {
    const [left, right] = [baseline, current].map((node) => (node ? writeXmlTree(node) : ""));
    if (left === right) return original;
    const key = `${original ? writeXmlTree(original) : ""}\n${left}\n${right}`;
    if (!this.styles.has(key)) this.styles.set(key, mergeElement(original, baseline, current));
    return this.styles.get(key);
  }

  // -- Pictures and text boxes

  private object(mine: Atom, was: Atom, now: Atom): XmlNode[] {
    const xml = (nodes: XmlNode[]) => nodes.map((node) => writeXmlTree(isElement(node) ? this.withoutKnown(node) : node)).join("");
    const nodes = mine.nodes!;
    if (xml(was.nodes!) === xml(now.nodes!) && !HAS_COMMENT.test(xml(now.nodes!)) && !HAS_COMMENT.test(xml(nodes))) return nodes;
    const holder = (from: XmlNode[]) => element("", "", from);
    const boxes = (from: XmlNode[]) => collect(holder(from), "w:txbxContent");
    const without = (node: XmlNode, names: ReadonlySet<string>): XmlNode => (isElement(node) ? { ...node, kids: names.has(node.name) ? [] : node.kids.map((kid) => without(kid, names)), attrs: names.has(node.name) && node.name !== "w:txbxContent" ? "" : node.attrs, closed: false } : node);
    const bare = (from: XmlNode[], ...names: string[]) => from.map((node) => writeXmlTree(without(node, new Set(names)))).join("");
    if (mine.key === "shape" && bare(was.nodes!, "w:txbxContent") === bare(now.nodes!, "w:txbxContent")) {
      const out = nodes.map(clone);
      const [targets, before, after] = [boxes(out), boxes(was.nodes!), boxes(now.nodes!)];
      // The same text stands a second time in the form for older programs.
      if (before.length && targets.length % before.length === 0 && before.length === after.length) {
        try {
          const texts = before.map((box, index) => open({ ...targets[index], kids: this.container(targets[index].kids, this.blocks(box.kids, this.context.baseline), this.blocks(after[index].kids, this.context.current), undefined, true) }));
          targets.forEach((target, index) => { target.kids = texts[index % texts.length].kids.map(clone); target.closed = false; });
          return out;
        } catch (error) {
          if (!(error instanceof MergeError)) throw error;
          targets.forEach((target, index) => { target.kids = this.plain(after[index % after.length].kids); target.closed = false; });
          this.replaced += 1;
          return out;
        }
      }
    }
    const drawing = collect(holder(nodes), "w:drawing")[0];
    const next = collect(holder(now.nodes!), "w:drawing")[0];
    const loose = ["wp:extent", "a:ext", "a:srcRect"];
    const turned = (from: XmlNode[]) => bare(from, ...loose).replace(/(<a:xfrm)[^>]*/g, "$1");
    if (mine.key === "pic" && drawing && next && turned(was.nodes!) === turned(now.nodes!)) {
      const out = nodes.map(clone);
      const target = collect(holder(out), "w:drawing")[0];
      const [size, frame, crop] = [collect(next, "wp:extent")[0], collect(next, "a:xfrm")[0], collect(next, "a:srcRect")[0]];
      for (const extent of collect(target, "wp:extent")) extent.attrs = size.attrs;
      for (const transform of collect(target, "a:xfrm").slice(0, 1)) {
        setAttribute(transform, "rot", attribute(frame, "rot") ?? null);
        for (const extent of collect(transform, "a:ext")) extent.attrs = child(frame, "a:ext")!.attrs;
      }
      const fill = collect(target, "pic:blipFill")[0];
      if (fill) {
        fill.kids = fill.kids.filter((kid) => !isElement(kid) || kid.name !== "a:srcRect");
        if (crop) fill.kids.splice(fill.kids.findIndex((kid) => isElement(kid) && kid.name === "a:blip") + 1, 0, clone(crop));
      }
      return out;
    }
    // Something else about it changed: the editor's version, with the words of the original about it.
    const out = this.plain(now.nodes!);
    const about = collect(holder(nodes), "wp:docPr")[0];
    const target = collect(holder(out), "wp:docPr")[0];
    if (about && target) {
      for (const name of ["name", "descr", "title"]) if (attribute(about, name)) setAttribute(target, name, attribute(about, name)!);
      target.kids = about.kids.map(clone);
      target.closed = !target.kids.length;
    }
    const [from, to] = [collect(holder(nodes), "a:xfrm")[0], collect(holder(out), "a:xfrm")[0]];
    for (const name of ["flipH", "flipV"]) if (from && to && attribute(from, name)) setAttribute(to, name, attribute(from, name)!);
    this.replaced += mine.key === "math" ? 0 : 1;
    return out;
  }

  // -- Tables

  private table(original: XmlElement, was: EditorBlock, now: EditorBlock): XmlElement {
    const [before, after] = [was.model, now.model] as Table[];
    const rowsIn = (node: XmlElement): XmlElement[] => elements(node).flatMap((kid) => (kid.name === "w:tr" ? [kid] : kid.name === "w:sdt" || kid.name === "w:sdtContent" || kid.name === "w:customXml" || kid.name === "w:ins" ? rowsIn(kid) : []));
    const cellsIn = (node: XmlElement): XmlElement[] => elements(node).flatMap((kid) => (kid.name === "w:tc" ? [kid] : kid.name === "w:sdt" || kid.name === "w:sdtContent" || kid.name === "w:customXml" ? cellsIn(kid) : []));
    const table = clone(original);
    const [mine, old, next] = [rowsIn(table), rowsIn(was.node), rowsIn(now.node)];
    if (mine.length !== old.length || old.length !== before.rows.length || next.length !== after.rows.length) { this.replaced += 1; return this.plain([now.node])[0] as XmlElement; }
    const put = (parent: XmlElement, kid: XmlElement | undefined, name: string) => {
      const at = parent.kids.findIndex((item) => isElement(item) && item.name === name);
      if (at >= 0) parent.kids.splice(at, 1);
      if (kid) parent.kids.splice(at >= 0 ? at : name === "w:trPr" ? parent.kids.findIndex((item) => isElement(item) && item.name === "w:tblPrEx") + 1 : 0, 0, kid);
      parent.closed = false;
    };
    put(table, mergeElement(child(table, "w:tblPr"), child(was.node, "w:tblPr"), child(now.node, "w:tblPr")) ?? element("w:tblPr"), "w:tblPr");
    const grid = child(table, "w:tblGrid");
    const widths = (node: XmlElement | undefined) => (node ? elements(node).filter((kid) => kid.name === "w:gridCol").map((column) => Number(attribute(column, "w:w")) || 0) : []);
    const [oldWidths, newWidths] = [widths(child(was.node, "w:tblGrid")), widths(child(now.node, "w:tblGrid"))];
    let columns: number[] | null = null;
    if (grid && oldWidths.join() !== newWidths.join()) {
      const total = widths(grid).reduce((sum, width) => sum + width, 0) || 9000;
      const scale = total / (newWidths.reduce((sum, width) => sum + width, 0) || 1);
      columns = newWidths.map((width) => Math.max(1, Math.round(width * scale)));
      grid.kids = columns.map((width) => element("w:gridCol", `w:w="${width}"`));
      grid.closed = false;
    }

    /** The cells of a written row with the cell of the model each of them is; none for the lower part of a merged one. */
    const known = (node: XmlElement, row: Row) => {
      let at = 0;
      return cellsIn(node).map((cell) => {
        const merge = child(child(cell, "w:tcPr"), "w:vMerge");
        return { node: cell, id: merge && attribute(merge, "w:val") !== "restart" ? undefined : row.cells[at++]?.id };
      });
    };
    type Known = { original?: XmlElement; baseline: XmlElement };
    const oldRows = old.map((node, index) => known(node, before.rows[index]));
    const mineCells = mine.map(cellsIn);
    // The cells of the table as they were; the ones above change while the rows are written.
    const originals = mineCells.map((row) => row.map((cell) => ({ ...cell })));
    const cells = new Map<string, Known>();
    const rowOf = new Map<string, number>();
    oldRows.forEach((row, index) => row.forEach((cell, at) => { if (cell.id) { cells.set(cell.id, { original: originals[index][at], baseline: cell.node }); rowOf.set(cell.id, index); } }));
    const content = (cell: XmlElement) => cell.kids.filter((kid) => !isElement(kid) || kid.name !== "w:tcPr");
    const write = (from: Known | undefined, cell: XmlElement, model?: Known): XmlElement => {
      const base = from?.original ?? undefined;
      const like = base ? from : model;
      const properties = like?.original ? mergeElement(child(like.original, "w:tcPr"), child(like.baseline, "w:tcPr"), child(cell, "w:tcPr")) : child(cell, "w:tcPr") && clone(child(cell, "w:tcPr")!);
      if (properties && !base) properties.kids = properties.kids.filter((kid) => !isElement(kid) || !/^w:(?:cellIns|cellDel|cellMerge|tcPrChange)$/.test(kid.name));
      const next = this.blocks(content(cell), this.context.current);
      let hint: Hint;
      if (!base && model?.original) {
        const [unit] = this.units(content(model.original), [], { units: [], loose: [] }).units;
        const blocks = this.blocks(content(model.baseline), this.context.baseline);
        if (unit?.node.name === "w:p" && blocks.length) hint = { ...unit, path: [], baseline: [blocks[0]] };
      }
      let kids = next.length || base ? this.container(base ? content(base) : [], base ? this.blocks(content(from!.baseline), this.context.baseline) : [], next, hint) : this.plain(content(cell));
      const last = [...kids].reverse().find(isElement);
      if (last?.name !== "w:p" && !(last?.name === "w:sdt")) kids = [...kids, element("w:p")];
      return { name: "w:tc", attrs: base?.attrs ?? "", kids: [...(properties ? [properties] : []), ...kids], closed: false };
    };
    const free = new Set(mine.keys());
    let anchor: XmlElement | null = null;
    const parentOf = (node: XmlElement, from: XmlElement = table): XmlElement | null => { for (const kid of elements(from)) { if (kid === node) return from; const found = kid.name === "w:tc" ? null : parentOf(node, kid); if (found) return found; } return null; };
    const pending: XmlElement[] = [];
    next.forEach((node, number) => {
      const row = known(node, after.rows[number]);
      const index = row.map((cell) => (cell.id ? rowOf.get(cell.id) : undefined)).find((at) => at !== undefined && free.has(at));
      let target: XmlElement;
      if (index !== undefined) {
        free.delete(index);
        target = mine[index];
        const olds = oldRows[index];
        const properties = mergeElement(child(target, "w:trPr"), child(old[index], "w:trPr"), child(node, "w:trPr"));
        put(target, properties, "w:trPr");
        const alike = row.length === olds.length && row.every((cell, at) => cell.id === olds[at].id);
        const next = row.flatMap((cell, at) => {
          const from = cell.id ? cells.get(cell.id) : row.length === olds.length && !olds[at].id ? { original: originals[index][at], baseline: olds[at].node } : undefined;
          // Cells the editor added to a short row are not in the file until something is in them.
          if (alike && from && !from.original && writeXmlTree(from.baseline) === writeXmlTree(cell.node)) return [];
          const beside = [...olds.keys()].map((step) => olds[Math.max(0, at - 1 - step)]).find((other) => other?.id);
          return [write(from, cell.node, beside?.id ? cells.get(beside.id) : undefined)];
        });
        if (alike && next.length === mineCells[index].length) mineCells[index].forEach((cell, at) => { cell.kids = next[at].kids; cell.closed = false; });
        else {
          const holds = (kid: XmlNode): boolean => isElement(kid) && (kid.name === "w:tc" || (/^w:(?:sdt|sdtContent|customXml)$/.test(kid.name) && kid.kids.some(holds)));
          const at = target.kids.findIndex(holds);
          target.kids = target.kids.filter((kid) => !holds(kid));
          target.kids.splice(at < 0 ? target.kids.length : at, 0, ...next);
        }
        if (!anchor) { const parent = parentOf(target)!; parent.kids.splice(parent.kids.indexOf(target), 0, ...pending.splice(0)); }
        else { const [from, to] = [parentOf(target)!, parentOf(anchor)!]; if (from.kids.indexOf(target) < from.kids.indexOf(anchor) && from === to) { from.kids.splice(from.kids.indexOf(target), 1); to.kids.splice(to.kids.indexOf(anchor) + 1, 0, target); } }
        anchor = target;
        return;
      }
      // A new row looks like the one it was made from.
      const near = [number - 1, number + 1].map((at) => next[at] && known(next[at], after.rows[at]).find((cell) => cell.id && rowOf.has(cell.id))?.id).map((id) => (id ? rowOf.get(id) : undefined)).find((at) => at !== undefined);
      const models = near === undefined ? [] : oldRows[near].map((cell, at) => ({ original: originals[near][at], baseline: cell.node }));
      target = { ...node, attrs: "", kids: [...(child(node, "w:trPr") ? [clone(child(node, "w:trPr")!)] : []), ...row.map((cell, at) => write(undefined, cell.node, models.length === row.length ? models[at] : undefined))], closed: false };
      if (anchor) { const parent = parentOf(anchor)!; parent.kids.splice(parent.kids.indexOf(anchor) + 1, 0, target); anchor = target; } else pending.push(target);
    });
    if (pending.length) table.kids.push(...pending);
    for (const index of free) { const parent = parentOf(mine[index]); if (parent) parent.kids.splice(parent.kids.indexOf(mine[index]), 1); }
    // A wrapper that lost all its rows.
    const tidy = (node: XmlElement) => { node.kids = node.kids.filter((kid) => !isElement(kid) || !/^w:(?:sdt|customXml)$/.test(kid.name) || rowsIn(kid).length > 0); };
    tidy(table);
    if (columns) for (const row of rowsIn(table)) {
      const skip = child(child(row, "w:trPr"), "w:gridBefore");
      let at = skip ? Number(attribute(skip, "w:val")) || 0 : 0;
      for (const cell of cellsIn(row)) {
        const span = Number(attribute(child(child(cell, "w:tcPr"), "w:gridSpan") ?? element(""), "w:val")) || 1;
        const width = columns.slice(at, at + span).reduce((sum, value) => sum + value, 0);
        at += span;
        let properties = child(cell, "w:tcPr");
        if (!properties) cell.kids.unshift(properties = open(element("w:tcPr")));
        const own = child(properties, "w:tcW");
        if (own && attribute(own, "w:type") === "pct") { properties.kids = properties.kids.filter((kid) => kid !== own); }
        else if (own) own.attrs = ` w:w="${width}" w:type="dxa"`;
        else { properties.kids.push(element("w:tcW", `w:w="${width}" w:type="dxa"`)); sortChildren(properties); }
      }
    }
    return table;
  }
}

// ---- Which block and control is which ------------------------------------------------

export const BLOCK_TAG = "simple-block:";
export const CONTROL_TAG = "simple-control:";
const tagOf = (control: XmlElement) => decode(attribute(child(child(control, "w:sdtPr"), "w:tag") ?? element(""), "w:val") ?? "");
export function blockIds(control: XmlElement): string[] | null {
  const tag = tagOf(control);
  return tag.startsWith(BLOCK_TAG) ? tag.slice(BLOCK_TAG.length).split(",").map(decodeURIComponent) : null;
}
export function controlId(control: XmlElement): string | null {
  const tag = tagOf(control);
  return tag.startsWith(CONTROL_TAG) ? decodeURIComponent(tag.slice(CONTROL_TAG.length).split("|")[0]) : null;
}
