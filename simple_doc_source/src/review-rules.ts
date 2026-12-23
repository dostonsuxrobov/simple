/**
 * What comments and suggestions do while the document is edited: how accepting and
 * rejecting change it, what an edit in Suggesting mode is recorded as, and how anchors
 * follow edits. The engine's own rules replay the edit as it was made, which goes wrong
 * once anything around it changed; these look at the document as it is now.
 * scripts/patch-wordcanvas.cjs (SIMPLE_WORDCANVAS_REVIEW_V1) calls them.
 */
import {
  coveredBy, forEachList, textOf,
  type Block, type Cell, type Doc, type Paragraph, type Place, type Position, type Review, type Row, type Run, type Structural, type Style, type Suggestion, type Table,
} from "./docx-review.ts";
import type { AuthorIdentity } from "./ui/author.ts";

export type Op = { type: string } & Record<string, any>;
export type ReviewOp = { type: string } & Record<string, any>;
type Applied = { doc: Doc; mapPosition: (position: Position) => Position };
export type Transaction = { ops: Op[]; selectionAfter: ({ anchor: Position; focus: Position } & Record<string, unknown>) | null; origin: string };
type Outcome = { ops: Op[]; reviewOps: ReviewOp[] };

type Found = { place: Place; index: number; block: Block };
function find(doc: Doc, blockId: string): Found | null {
  let found: Found | null = null;
  forEachList(doc, (place) => {
    if (found) return;
    const index = place.blocks.findIndex((block) => block.id === blockId);
    if (index >= 0) found = { place, index, block: place.blocks[index] };
  });
  return found;
}
const rowOf = (table: Table, cellId?: string) => table.rows.findIndex((row) => row.cells.some((cell) => cell.id === cellId));
const newId = () => `r${Math.random().toString(36).slice(2)}${Date.now().toString(36)}`;
const emptyParagraph = (like?: Paragraph): Paragraph => ({
  kind: "paragraph", id: newId(), revision: 0,
  runs: [{ text: "", style: like?.runs[0]?.style ?? { fontFamily: "Carlito", fontSizePx: 14.666666666666666, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000" } }],
  style: like ? { ...like.style, sectionBreak: undefined } : { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
});

// ---- Accept and reject ------------------------------------------------------------

/** Takes a block out of the list it lies in; a list never stays empty. */
function without({ place, index, block }: Found): Op[] {
  const left = place.blocks.filter((item) => item !== block);
  if (block.kind === "paragraph" && !left.length) return textOf(block) ? [{ type: "deleteRange", blockId: block.id, start: 0, end: textOf(block).length }] : [];
  if (place.cell && place.table) {
    if (!left.length) left.push(emptyParagraph());
    const row = place.table.rows[place.row!];
    return [{ type: "setTableRow", tableId: place.table.id, rowIndex: place.row, row: { ...row, cells: row.cells.map((cell) => (cell === place.cell ? { ...cell, blocks: left } : cell)) } }];
  }
  if (place.noteId) return [{ type: place.where === "footnotes" ? "setFootnote" : "setEndnote", noteId: place.noteId, paras: left }];
  if (place.shape) return [{ type: "setShapeProps", blockId: place.shape.id, patch: { text: { ...place.shape.text, blocks: left } } }];
  return [...(left.length ? [] : [{ type: "insertBlock", index: index + 1, block: emptyParagraph(), where: place.where }]), { type: "removeBlock", blockId: block.id }];
}

/** Joins a paragraph with the next one. The formatting of the second one wins when the first has no text of its own. */
function join(first: Paragraph, second: Paragraph, takeSecond: boolean): Op[] {
  const ops: Op[] = [{ type: "mergeParagraphs", firstBlockId: first.id }];
  if (takeSecond) ops.push({ type: "setParaStyle", blockId: first.id, patch: { ...Object.fromEntries(Object.keys(first.style).map((key) => [key, undefined])), ...second.style } });
  return ops;
}

/** The table without a row. Cells that reach over several rows keep the others. */
function withoutRow(found: Found, index: number): Op[] {
  const table = found.block as Table;
  if (table.rows.length === 1) return without(found);
  const spans = table.rows.some((row) => row.cells.some((cell) => (cell.rowSpan ?? 1) > 1));
  if (!spans) return [{ type: "removeTableRow", tableId: table.id, rowIndex: index }];
  // Where every cell starts, in columns of the grid.
  const busy: number[] = [];
  const starts = new Map<Cell, number>();
  for (const row of table.rows) {
    let column = 0;
    const next: Array<[number, number]> = [];
    for (const cell of row.cells) {
      while (busy[column] > 0) column += 1;
      starts.set(cell, column);
      for (let at = 0; at < (cell.colSpan ?? 1); at += 1) next.push([column + at, cell.rowSpan ?? 1]);
      column += cell.colSpan ?? 1;
    }
    for (const [at, rows] of next) busy[at] = rows;
    for (let at = 0; at < busy.length; at += 1) if (busy[at] > 0) busy[at] -= 1;
  }
  const shorter = (cell: Cell) => ({ ...cell, rowSpan: (cell.rowSpan ?? 1) > 2 ? cell.rowSpan! - 1 : undefined }) as Cell;
  const moved = table.rows[index].cells.filter((cell) => (cell.rowSpan ?? 1) > 1);
  const rows = table.rows.flatMap((row, at): Row[] => {
    if (at === index) return [];
    if (at < index) return [{ ...row, cells: row.cells.map((cell) => (at + (cell.rowSpan ?? 1) > index ? shorter(cell) : cell)) }];
    if (at !== index + 1 || !moved.length) return [row];
    return [{ ...row, cells: [...row.cells.map((cell) => ({ cell, at: starts.get(cell)! })), ...moved.map((cell) => ({ cell: shorter(cell), at: starts.get(cell)! }))].sort((left, right) => left.at - right.at).map((item) => item.cell) }];
  });
  const { colFractions } = table as Table & { colFractions?: number[] };
  return [{ type: "setTableStructure", tableId: table.id, rows, ...(colFractions ? { colFractions } : {}) }];
}

/** The anchor in pieces, one for every paragraph it touches; the last comes first. */
function pieces(doc: Doc, { anchor }: Suggestion) {
  const [first, last] = [find(doc, anchor.start.blockId), find(doc, anchor.end.blockId)];
  if (!first || !last || first.place.blocks !== last.place.blocks) return [];
  return first.place.blocks.slice(first.index, last.index + 1).flatMap((block, index, all) => {
    if (block.kind !== "paragraph") return [];
    const length = textOf(block).length;
    const start = index ? 0 : Math.min(anchor.start.offset, length);
    const end = index === all.length - 1 ? Math.min(anchor.end.offset, length) : length;
    return end > start ? [{ block, start, end }] : [];
  }).reverse();
}

function restyled(runs: Run[], start: number, end: number, patch: Style): Run[] {
  let at = 0;
  return runs.flatMap((run) => {
    const [from, to] = [Math.max(start - at, 0), Math.min(end - at, run.text.length)];
    at += run.text.length;
    if (to <= from) return [run];
    const style: Style = { ...run.style, ...patch };
    for (const key of Object.keys(style)) if (style[key] === undefined) delete style[key];
    return [{ ...run, text: run.text.slice(0, from) }, { text: run.text.slice(from, to), style }, { ...run, text: run.text.slice(to) }].filter((item) => item.text);
  });
}

function changeBlocks(doc: Doc, review: Review, { op, blockId, pending, cellId }: Structural, accept: boolean): Op[] | null {
  const found = find(doc, blockId);
  const inserted = /^(?:splitParagraph|insert)/.test(op.type);
  if (/Column$/.test(op.type)) return null;
  // An insertion is in the document already, a deletion is not.
  if (!found || accept === inserted || (!inserted && !pending)) return [];
  if (op.type === "insertBlock" || op.type === "removeBlock") return without(found);
  if (op.type === "insertTableRow" || op.type === "removeTableRow") {
    const row = found.block.kind === "table" ? rowOf(found.block, cellId) : -1;
    return row < 0 ? [] : withoutRow(found, row);
  }
  const first = inserted ? found.place.blocks[found.index - 1] : found.block;
  const second = inserted ? found.block : found.place.blocks[found.index + 1];
  const kind = inserted ? "insert" : "delete";
  if (first?.kind === "paragraph" && second?.kind === "paragraph") return join(first, second, coveredBy(kind, first, review.suggestions));
  return found.block.kind === "paragraph" && coveredBy(kind, found.block, review.suggestions) ? without(found) : [];
}

/** What accepting or rejecting a suggestion does; null leaves it to the engine. */
export function resolve(doc: Doc, review: Review, id: string, accept: boolean): Outcome | null {
  const item = review.suggestions.find((entry) => entry.id === id);
  if (!item) return null;
  const reviewOps = [{ type: "removeSuggestion", id }];
  if (item.structural) {
    const ops = changeBlocks(doc, review, item.structural, accept);
    return ops && { ops, reviewOps };
  }
  if (item.kind === (accept ? "delete" : "insert")) return { ops: pieces(doc, item).map(({ block, start, end }) => ({ type: "deleteRange", blockId: block.id, start, end })), reviewOps };
  if (item.kind === "format" && !accept && item.inverse) {
    return { ops: pieces(doc, item).map(({ block, start, end }) => ({ type: "setRuns", blockId: block.id, runs: restyled(block.runs, start, end, item.inverse!) })), reviewOps };
  }
  return { ops: [], reviewOps };
}

/** The order to accept or reject everything in: blocks, then paragraph marks (which then meet), then text; the last ones first. */
export function resolveOrder(doc: Doc, review: Review): string[] {
  const order = new Map<string, number>();
  forEachList(doc, ({ blocks }) => blocks.forEach((block) => { if (!order.has(block.id)) order.set(block.id, order.size); }));
  const table = (item: Suggestion) => { const block = item.structural?.cellId ? find(doc, item.structural.blockId)?.block : undefined; return block?.kind === "table" ? rowOf(block, item.structural!.cellId) : 0; };
  const at = (item: Suggestion) => order.get(item.structural?.blockId ?? item.anchor.start.blockId) ?? -1;
  const step = ({ structural }: Suggestion) => (!structural ? 2 : /Paragraphs?$/.test(structural.op.type) ? 1 : 0);
  return [...review.suggestions].sort((left, right) => step(left) - step(right) || at(right) - at(left) || table(right) - table(left) || right.anchor.start.offset - left.anchor.start.offset).map((item) => item.id);
}

// ---- Anchors ----------------------------------------------------------------------

/**
 * The review items after an edit. A range does not grow when something is typed at its end;
 * items about a paragraph mark follow the mark. Items that did not move stay the same objects.
 */
export function follow(review: Review, map: (position: Position) => Position, op?: Op, before?: Doc): Review {
  const same = (left: Position, right: Position) => left.blockId === right.blockId && left.offset === right.offset;
  const moved = <T extends { anchor: { start: Position; end: Position } }>(item: T): T => {
    const { start, end } = item.anchor;
    const next = map(start);
    let last = map(end);
    if (end.offset > 0 && !same(start, end)) {
      const inner = map({ blockId: end.blockId, offset: end.offset - 1 });
      if (inner.blockId !== last.blockId || inner.offset + 1 < last.offset) last = { blockId: inner.blockId, offset: inner.offset + 1 };
    }
    return same(next, start) && same(last, end) ? item : { ...item, anchor: { start: same(next, start) ? start : next, end: same(last, end) ? end : last } };
  };
  let suggestions = review.suggestions.map(moved).filter((item) => item.structural || !same(item.anchor.start, item.anchor.end));
  if (suggestions.some((item) => item.structural) && (op?.type === "mergeParagraphs" || op?.type === "splitParagraph") && before) {
    const [from, to] = op.type === "splitParagraph" ? [op.at.blockId, op.newBlockId] : [followerOf(before, op.firstBlockId), op.firstBlockId];
    suggestions = suggestions.flatMap((item) => {
      const { structural } = item;
      if (!structural) return [item];
      // Joining removes the mark of the first paragraph; the joined one ends with the mark of the second.
      if (op.type === "mergeParagraphs" && ((structural.blockId === to && structural.op.type === "mergeParagraphs") || (structural.blockId === from && structural.op.type !== "mergeParagraphs"))) return [];
      if (structural.blockId !== from || structural.op.type !== "mergeParagraphs") return [item];
      return [{ ...item, anchor: { start: { blockId: to, offset: 0 }, end: { blockId: to, offset: 0 } }, structural: { ...structural, blockId: to } }];
    });
  }
  const threads = review.threads.map(moved);
  const unchanged = <T>(left: T[], right: T[]) => left.length === right.length && left.every((item, index) => item === right[index]);
  if (unchanged(suggestions, review.suggestions) && unchanged(threads, review.threads)) return review;
  return { ...review, suggestions, threads };
}
const followerOf = (doc: Doc, blockId: string) => { const found = find(doc, blockId); return found?.place.blocks[found.index + 1]?.id; };

/** Drops suggestions about blocks and rows that are gone. */
export function prune(review: Review, doc: Doc): Review {
  if (!review.suggestions.some((item) => item.structural)) return review;
  const suggestions = review.suggestions.filter(({ structural }) => {
    if (!structural) return true;
    const block = find(doc, structural.blockId)?.block;
    return Boolean(block) && (!structural.cellId || (block!.kind === "table" && rowOf(block as Table, structural.cellId) >= 0));
  });
  return suggestions.length === review.suggestions.length ? review : { ...review, suggestions };
}

// ---- Suggesting -------------------------------------------------------------------

/** Style changes of the same text, one for every stretch that changes the same way. */
function styleChanges(before: Run[], after: Run[]) {
  const changes: Array<{ start: number; end: number; patch: Style; inverse: Style }> = [];
  const ends = (runs: Run[]) => { let at = 0; return runs.map((run) => ({ end: (at += run.text.length), style: run.style })); };
  const [old, next] = [ends(before), ends(after)];
  const length = old.at(-1)?.end ?? 0;
  for (let at = 0; at < length;) {
    const [left, right] = [old.find((run) => run.end > at)!, next.find((run) => run.end > at)!];
    const end = Math.min(left.end, right.end);
    const keys = [...new Set([...Object.keys(left.style), ...Object.keys(right.style)])].filter((key) => JSON.stringify(left.style[key]) !== JSON.stringify(right.style[key]));
    if (keys.length) {
      const pick = (style: Style) => Object.fromEntries(keys.map((key) => [key, style[key]])) as Style;
      const change = { start: at, end, patch: pick(right.style), inverse: pick(left.style) };
      const last = changes.at(-1);
      if (last?.end === at && keys.every((key) => key in last.patch) && Object.keys(last.patch).length === keys.length && [[last.patch, change.patch], [last.inverse, change.inverse]].every(([one, two]) => keys.every((key) => JSON.stringify(one[key]) === JSON.stringify(two[key])))) last.end = end;
      else changes.push(change);
    }
    at = end;
  }
  return changes;
}

/**
 * An edit made in Suggesting mode. What it adds goes into the document and is recorded as an
 * insertion; what it removes stays and is recorded as a deletion, except the author's own
 * insertions, which just go. The commands expect that everything was removed, so their later
 * steps are translated to the places in the document as it really is.
 */
export function suggest(transaction: Transaction, review: Review, doc: Doc, author: AuthorIdentity, now: number, engine: { apply: (doc: Doc, op: Op) => Applied; reduce: (review: Review, op: ReviewOp) => Review }): { core: Transaction; reviewOps: ReviewOp[] } {
  let actual = doc;
  let expected = doc;
  let layer = review;
  const ops: Op[] = [];
  const touched = new Set<string>();
  /** Text this edit removed that is still there, and paragraphs it joined that are still two. */
  let hidden: Array<{ blockId: string; start: number; end: number }> = [];
  const joined = new Map<string, string>();
  const mine = (item: Suggestion) => item.author.id === author.id;

  const apply = (op: Op) => {
    const before = actual;
    const result = engine.apply(actual, op);
    actual = result.doc;
    layer = prune(follow(layer, result.mapPosition, op, before), actual);
    hidden = hidden.map((piece) => { const start = result.mapPosition({ blockId: piece.blockId, offset: piece.start }); return { ...start, start: start.offset, end: start.offset + piece.end - piece.start }; });
    ops.push(op);
  };
  const record = (item: Suggestion) => { touched.add(item.id); layer = engine.reduce(layer, { type: "addSuggestion", s: item }); };
  const forget = (id: string) => { touched.add(id); layer = engine.reduce(layer, { type: "removeSuggestion", id }); };
  const add = (kind: Suggestion["kind"], blockId: string, start: number, end: number, details: Partial<Suggestion> = {}) => record({ id: newId(), kind, anchor: { start: { blockId, offset: start }, end: { blockId, offset: end } }, author, createdAt: now, ...details });
  const addStructural = (type: string, blockId: string, details: Partial<Structural> = {}) => add("structural", blockId, 0, 0, { structural: { op: { type }, inverse: { type }, blockId, ...details } });
  const structuralOf = (blockId: string, types: string[], cellId?: string) => layer.suggestions.find((item) => item.structural?.blockId === blockId && types.includes(item.structural.op.type) && item.structural.cellId === cellId);

  const length = (blockId: string) => { const block = find(actual, blockId)?.block; return block?.kind === "paragraph" ? textOf(block).length : 0; };
  const hiddenIn = (blockId: string) => hidden.filter((piece) => piece.blockId === blockId).sort((left, right) => left.start - right.start);
  const visible = (blockId: string) => length(blockId) - hiddenIn(blockId).reduce((sum, piece) => sum + piece.end - piece.start, 0);
  /** A place the command means, in the document as it is; "after" puts it behind removed text. */
  const locate = (position: Position, after: boolean): Position => {
    let { blockId, offset } = position;
    while (joined.has(blockId) && (offset > visible(blockId) || (after && offset === visible(blockId)))) {
      offset -= visible(blockId);
      blockId = joined.get(blockId)!;
    }
    for (const piece of hiddenIn(blockId)) if (piece.start < offset || (after && piece.start === offset)) offset += piece.end - piece.start;
    return { blockId, offset };
  };

  const inserted = (at: Position, count: number) => {
    const own = layer.suggestions.find((item) => item.kind === "insert" && mine(item) && item.anchor.start.blockId === at.blockId && item.anchor.end.blockId === at.blockId
      && (item.anchor.end.offset === at.offset || (item.anchor.start.offset < at.offset && item.anchor.end.offset >= at.offset + count)));
    if (!own) add("insert", at.blockId, at.offset, at.offset + count);
    else if (own.anchor.end.offset === at.offset) record({ ...own, anchor: { ...own.anchor, end: { blockId: at.blockId, offset: at.offset + count } } });
  };
  /** Removes own insertions from the range and marks the rest as deleted. */
  const removeText = (blockId: string, start: number, end: number) => {
    const within = (kind: string, own: boolean) => layer.suggestions.filter((item) => item.kind === kind && (!own || mine(item)) && item.anchor.start.blockId === blockId && item.anchor.end.blockId === blockId).map((item) => [item.anchor.start.offset, item.anchor.end.offset]);
    const [own, gone] = [within("insert", true), within("delete", false)];
    const inside = (ranges: number[][], at: number) => ranges.some(([from, to]) => from <= at && to > at);
    const edges = [...new Set([start, end, ...[...own, ...gone].flat().filter((at) => at > start && at < end)])].sort((left, right) => left - right);
    for (let index = edges.length - 2; index >= 0; index -= 1) {
      const [from, to] = [edges[index], edges[index + 1]];
      if (from === to) continue;
      if (inside(own, from)) { apply({ type: "deleteRange", blockId, start: from, end: to }); continue; }
      hidden.push({ blockId, start: from, end: to });
      if (inside(gone, from)) continue;
      const near = layer.suggestions.filter((item) => item.kind === "delete" && mine(item) && item.anchor.start.blockId === blockId && item.anchor.end.blockId === blockId && (item.anchor.end.offset === from || item.anchor.start.offset === to));
      const range = [Math.min(from, ...near.map((item) => item.anchor.start.offset)), Math.max(to, ...near.map((item) => item.anchor.end.offset))];
      for (const item of near.slice(1)) forget(item.id);
      if (near.length) record({ ...near[0], anchor: { start: { blockId, offset: range[0] }, end: { blockId, offset: range[1] } } });
      else add("delete", blockId, from, to);
    }
    // Pieces that touch count as one, so that a place at their edge has one side.
    hidden = hidden.sort((left, right) => (left.blockId === right.blockId ? left.start - right.start : left.blockId < right.blockId ? -1 : 1)).reduce<typeof hidden>((list, piece) => {
      const last = list.at(-1);
      if (last?.blockId === piece.blockId && last.end >= piece.start) last.end = Math.max(last.end, piece.end); else list.push({ ...piece });
      return list;
    }, []);
  };
  const removeMark = (first: string) => {
    const found = find(actual, first);
    if (!found) return;
    // Blocks marked as removed do not part two paragraphs.
    const second = found.place.blocks.slice(found.index + 1).find((block) => block.kind === "paragraph" || !structuralOf(block.id, ["removeBlock"]));
    const own = second && structuralOf(second.id, structuralOf(first, ["insertBlock"]) ? ["splitParagraph", "insertBlock"] : ["splitParagraph"]);
    if (own && mine(own) && second.kind === "paragraph" && found.place.blocks[found.index + 1] === second) {
      const size = length(first);
      hidden = hidden.map((piece) => (piece.blockId === second.id ? { blockId: first, start: piece.start + size, end: piece.end + size } : piece));
      const after = joined.get(second.id);
      const pieces = hidden;
      hidden = [];
      apply({ type: "mergeParagraphs", firstBlockId: first });
      hidden = pieces;
      joined.delete(second.id);
      if (after) joined.set(first, after); else joined.delete(first);
      return;
    }
    if (second?.kind === "paragraph") joined.set(first, second.id);
    if (!structuralOf(first, ["mergeParagraphs"])) addStructural("mergeParagraphs", first, { pending: true });
  };

  /** The place in the real list for a block that comes at an index of the expected one. */
  const listOf = (from: Doc, where: string) => (where === "body" ? from.blocks : (from.section[where] as Block[] | undefined) ?? []);
  const indexFor = (where: string, index: number) => {
    const list = listOf(actual, where);
    let previous = listOf(expected, where)[index - 1]?.id;
    if (!previous) return 0;
    while (joined.has(previous)) previous = joined.get(previous)!;
    let at = list.findIndex((block) => block.id === previous) + 1;
    // Behind what this edit removed there.
    while (at < list.length && !listOf(expected, where).some((block) => block.id === list[at].id)) at += 1;
    return at || Math.min(index, list.length);
  };
  const rowFor = (tableId: string, index: number) => {
    const [real, meant] = [find(actual, tableId)?.block as Table | undefined, find(expected, tableId)?.block as Table | undefined];
    const cell = meant?.rows[index]?.cells[0]?.id;
    return { table: real, cellId: cell, index: real && cell ? rowOf(real, cell) : -1 };
  };

  for (const op of transaction.ops) {
    const passes = (id: string) => transaction.ops.some((other) => other !== op && ((other.type === "insertBlock" && other.block.id === id) || (other.type === "removeBlock" && other.blockId === id)));
    switch (op.type) {
      case "insertText":
      case "insertRuns": {
        const at = locate(op.at, true);
        const count = op.type === "insertText" ? op.text.length : (op.runs as Run[]).reduce((sum, run) => sum + run.text.length, 0);
        apply({ ...op, at });
        if (count) inserted(at, count);
        break;
      }
      case "deleteRange": {
        const [start, end] = [locate({ blockId: op.blockId, offset: op.start }, true), locate({ blockId: op.blockId, offset: op.end }, false)];
        const parts = [];
        for (let blockId: string | undefined = start.blockId; blockId; blockId = blockId === end.blockId ? undefined : joined.get(blockId)) parts.unshift({ blockId, start: blockId === start.blockId ? start.offset : 0, end: blockId === end.blockId ? end.offset : length(blockId) });
        for (const part of parts) if (part.end > part.start) removeText(part.blockId, part.start, part.end);
        break;
      }
      case "setRuns": {
        let runs = op.runs as Run[];
        const cut = (list: Run[], from: number, to: number) => { let at = 0; return list.flatMap((run) => { const text = run.text.slice(Math.max(0, from - at), Math.max(0, to - at)); at += run.text.length; return text ? [{ ...run, text }] : []; }); };
        for (let blockId: string | undefined = op.blockId as string; blockId; blockId = joined.get(blockId)) {
          const block = find(actual, blockId)?.block as Paragraph | undefined;
          if (!block) break;
          const size = joined.has(blockId) ? visible(blockId) : Infinity;
          let own = joined.has(blockId) || blockId !== op.blockId ? cut(runs, 0, size) : runs;
          runs = cut(runs, size, Infinity);
          // The removed text goes back to its place.
          for (const piece of hiddenIn(blockId)) own = [...cut(own, 0, piece.start), ...cut(block.runs, piece.start, piece.end), ...cut(own, piece.start, Infinity)];
          if (!own.length) own = block.runs;
          const changes = own.map((run) => run.text).join("") === textOf(block) ? styleChanges(block.runs, own) : [];
          apply({ ...op, blockId, runs: own });
          for (const { start, end, patch, inverse } of changes) {
            const earlier = layer.suggestions.find((item) => item.kind === "format" && mine(item) && item.inverse && item.anchor.start.blockId === blockId && item.anchor.end.blockId === blockId && item.anchor.start.offset === start && item.anchor.end.offset === end);
            if (earlier) {
              const [now, before] = [{ ...earlier.patch, ...patch } as Style, { ...inverse, ...earlier.inverse } as Style];
              for (const key of Object.keys(now)) if (JSON.stringify(now[key]) === JSON.stringify(before[key])) { delete now[key]; delete before[key]; }
              if (Object.keys(now).length) record({ ...earlier, patch: now, inverse: before }); else forget(earlier.id);
            }
            else add("format", blockId, start, end, { patch, inverse });
          }
        }
        break;
      }
      case "splitParagraph": {
        const at = locate(op.at, true);
        const after = joined.get(at.blockId);
        apply({ ...op, at });
        if (after) { joined.delete(at.blockId); joined.set(op.newBlockId, after); }
        // One item for each paragraph.
        for (const item of layer.suggestions) {
          const { start, end } = item.anchor;
          if (item.structural || start.blockId !== at.blockId || end.blockId !== op.newBlockId) continue;
          if (start.offset < at.offset) record({ ...item, anchor: { start, end: at } }); else forget(item.id);
          if (end.offset) record({ ...item, id: newId(), anchor: { start: { blockId: op.newBlockId, offset: 0 }, end } });
        }
        // Half of a new paragraph is a new paragraph too.
        addStructural(structuralOf(at.blockId, ["insertBlock"]) ? "insertBlock" : "splitParagraph", op.newBlockId);
        break;
      }
      case "mergeParagraphs": {
        let first = op.firstBlockId as string;
        while (joined.has(first)) first = joined.get(first)!;
        removeMark(first);
        break;
      }
      case "insertBlock": {
        const moved = passes(op.block.id);
        apply({ ...op, index: indexFor(op.where ?? "body", op.index) });
        if (moved) break;
        addStructural("insertBlock", op.block.id);
        if (op.block.kind === "paragraph" && length(op.block.id)) add("insert", op.block.id, 0, length(op.block.id));
        break;
      }
      case "removeBlock": {
        const found = find(actual, op.blockId);
        const own = structuralOf(op.blockId, ["insertBlock"]);
        if (!found) break;
        if (passes(op.blockId) || (own && mine(own))) apply(op);
        else if (joined.has(op.blockId)) {
          let last = op.blockId as string;
          for (;;) {
            removeText(last, 0, length(last));
            if (!joined.has(last)) break;
            last = joined.get(last)!;
          }
          removeMark(last);
        } else if (found.block.kind === "paragraph") {
          const previous = found.place.blocks[found.index - 1];
          const size = length(op.blockId);
          if (size) removeText(op.blockId, 0, size);
          const split = structuralOf(op.blockId, ["splitParagraph"]);
          if (split && mine(split) && previous?.kind === "paragraph" && !length(op.blockId)) apply(op);
          else removeMark(op.blockId);
        } else if (!structuralOf(op.blockId, ["removeBlock"])) addStructural("removeBlock", op.blockId, { pending: true });
        break;
      }
      case "insertTableRow": {
        const above = op.rowIndex ? rowFor(op.tableId, op.rowIndex - 1).index + 1 : 0;
        apply({ ...op, rowIndex: above });
        addStructural("insertTableRow", op.tableId, { cellId: op.row.cells[0]?.id });
        break;
      }
      case "removeTableRow": {
        const { table, cellId, index } = rowFor(op.tableId, op.rowIndex);
        if (!table || index < 0) break;
        const ids = table.rows[index].cells.map((cell) => cell.id);
        const known = layer.suggestions.find((item) => item.structural?.cellId && ids.includes(item.structural.cellId) && /TableRow$/.test(item.structural.op.type));
        if (known?.structural!.op.type === "insertTableRow" && mine(known)) apply({ ...op, rowIndex: index });
        else if (known?.structural!.op.type !== "removeTableRow") addStructural("removeTableRow", op.tableId, { cellId, pending: true });
        break;
      }
      case "insertTableColumn":
      case "removeTableColumn": {
        const { doc: _doc, ...result } = engine.apply(actual, op) as Applied & { inverse?: Structural["inverse"] };
        apply(op);
        add("structural", op.tableId, 0, 0, { structural: { op, inverse: result.inverse ?? { type: op.type }, blockId: op.tableId } });
        break;
      }
      case "setTableRow": {
        const { index } = rowFor(op.tableId, op.rowIndex);
        apply(index < 0 ? op : { ...op, rowIndex: index });
        break;
      }
      default: apply(op);
    }
    expected = engine.apply(expected, op).doc;
  }

  const { selectionAfter } = transaction;
  const known = (position: Position) => (find(actual, position.blockId) ? locate(position, false) : position);
  // The items this edit touched, as they are now.
  const reviewOps = [...touched].map((id): ReviewOp => {
    const item = layer.suggestions.find((entry) => entry.id === id);
    return item ? { type: "addSuggestion", s: item } : { type: "removeSuggestion", id };
  });
  return {
    core: { ...transaction, ops, selectionAfter: selectionAfter && (hidden.length || joined.size) ? { ...selectionAfter, anchor: known(selectionAfter.anchor), focus: known(selectionAfter.focus) } : selectionAfter },
    reviewOps,
  };
}

/** The text a suggestion is about, for the list of suggestions. */
export function suggestionText(doc: Doc, item: Suggestion, limit = 80): string {
  const { structural } = item;
  const blockText = (block?: Block): string => (block?.kind === "paragraph" ? textOf(block) : block?.kind === "table" ? block.rows.map((row) => rowText(row)).join(" ") : block?.kind === "image" ? "Picture" : block?.kind === "shape" ? "Shape" : block?.kind === "equation" ? "Equation" : "");
  const rowText = (row?: Row) => row?.cells.map((cell) => cell.blocks.map(blockText).join(" ")).join(" ") ?? "";
  let text = "";
  if (structural) {
    const block = find(doc, structural.blockId)?.block;
    if (/^(?:split|merge)Paragraph/.test(structural.op.type)) text = "Paragraph break";
    else if (/Column$/.test(structural.op.type)) text = "Table column";
    else if (structural.cellId && block?.kind === "table") text = `Table row: ${rowText(block.rows[rowOf(block, structural.cellId)])}`;
    else text = block?.kind === "table" ? `Table: ${blockText(block)}` : blockText(block) || "Paragraph";
  } else text = pieces(doc, item).reverse().map(({ block, start, end }) => textOf(block).slice(start, end)).join(" ");
  text = text.replace(/\s+/g, " ").trim();
  return text.length > limit ? `${text.slice(0, limit).trimEnd()}…` : text;
}

/** Whether a suggestion adds, removes or restyles. */
export const suggestionKind = (item: Suggestion) => (item.structural ? (/^(?:split|insert)/.test(item.structural.op.type) ? "Insertion" : "Deletion") : item.kind === "insert" ? "Insertion" : item.kind === "delete" ? "Deletion" : "Formatting");
