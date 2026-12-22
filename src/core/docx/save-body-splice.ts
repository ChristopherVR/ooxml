/**
 * Saves an edit of a few body blocks without parsing and serialising all of `document.xml`.
 *
 * A full save parses the whole part into a DOM, lets the writer patch the changed blocks and
 * serialises the whole DOM again: hundreds of milliseconds and megabytes on a long document for a
 * one-character edit. Here the source is indexed once per loaded package (element offsets from the
 * lightweight parser), and each save parses only the changed blocks, with the markup between them
 * and their unchanged neighbours, inside the part's own root and body start tags. The same writer
 * patches them, told the whole story (comment ranges, annotation ids, relationship and drawing ids)
 * so it makes the choices it makes in the full DOM, and the rewritten markup replaces those
 * stretches of the source text. Everything else keeps its source bytes.
 *
 * An edit inside a block content control that stays as it was gives the writer the whole control.
 * Only the changed blocks' own elements take the written markup when the writer left the rest of
 * what it was given (controls, other blocks, markup between blocks, the final section properties)
 * as the source has it, so a source a serialiser would write otherwise keeps its bytes there.
 *
 * Whatever the writer could do outside those stretches sends the save down the full path: copies,
 * edited block content controls, section or page colour edits, added, removed or moved blocks, a
 * changed root element, and a source the lightweight parser declines.
 */
import { deepEqual } from './deep-equal';
import { equivalentBlocks } from './equivalent-blocks';
import { pageColorChanged } from './page-background';
import { keepUntouchedElement } from './save-part-splice';
import { flatBlocks } from './parse-content-control';
import { commentContinuations, continuationKey } from './comment-spans';
import type { Block, DocumentModel, HeaderFooterContent, HeaderFooterSlots } from './model';
import type { PackageContext } from './parse';
import type { BodyIndex } from './save-body-index';
import { buildXml, parseXml, WORD_NS, type XmlDocument, type XmlElement } from './xml';
import type { ApplyModelResult, WriteScope } from './write';

const SENTINEL = 'ooxml-body-splice-';
/**
 * What the body's section properties hold: a header or footer is referenced by its part, and its
 * text lives in that part, which `applyHeaderFooterEdits` saves on its own. Editing a header's
 * text therefore leaves the body to be spliced (before, it rewrote the whole of document.xml).
 */
function sectionsInBody(sections: DocumentModel['sections']): unknown {
	// A section without headers may come back with no slots at all or an empty set of them (an
	// editor that rebuilt every section's slots after editing another section's header).
	const parts = (slots: HeaderFooterSlots | undefined) => {
		const entries = Object.entries(slots ?? {}).filter(
			(entry): entry is [string, HeaderFooterContent] => entry[1] !== undefined,
		);
		return entries.length
			? Object.fromEntries(
					entries.map(([slot, content]) => [
						slot,
						{ partName: content.partName, sourcePartName: content.sourcePartName },
					]),
				)
			: undefined;
	};
	return sections?.map(({ headers, footers, ...section }) => ({
		...section,
		headers: parts(headers),
		footers: parts(footers),
	}));
}

/** Blocks `[from, to)` of the model written in place of blocks `[from, to)` of the source. */
export interface BlockRegion {
	model: readonly [number, number];
	base: readonly [number, number];
	/**
	 * The blocks of the region that changed: only their own elements take the written markup when
	 * the writer left the rest of the region (block controls around them, unchanged blocks, the
	 * markup between blocks) as the source has it.
	 */
	changed?: readonly number[];
}

/**
 * The regions of the body a full write would rewrite (`writeParagraphImpl` and `writeTable` return
 * the other blocks untouched), or undefined when this save must take the full path.
 */
export function changedBlocks(
	model: DocumentModel,
	base: DocumentModel,
	index: BodyIndex,
): BlockRegion[] | undefined {
	if (
		index.blocks.length !== base.blocks.length ||
		pageColorChanged(model, base) ||
		!deepEqual(sectionsInBody(model.sections), sectionsInBody(base.sections))
	)
		return undefined;
	// Every section break in the source ends a section of the model (the writer removes others).
	const ends = new Set((model.sections ?? []).slice(0, -1).map((entry) => entry.endsAtBlockId));
	for (const at of index.sectionBreaks) if (!ends.has(base.blocks[at]!.id)) return undefined;
	const next = commentContinuations(model.blocks);
	const original = commentContinuations(base.blocks);
	const same = (block: Block, before: Block) =>
		block.id === before.id &&
		block.type === before.type &&
		equivalentBlocks(block, before) &&
		(block.type !== 'paragraph' ||
			continuationKey(next.get(block.id)) === continuationKey(original.get(block.id)));
	// Row and cell controls take fresh ids from every control in the part.
	const tableControls = (block: Block, before?: Block) =>
		block.type === 'table' && JSON.stringify([block, before]).includes('"contentControl"');
	if (model.blocks.length !== base.blocks.length)
		return addedOrRemoved(model.blocks, base.blocks, index, same, tableControls);
	const changed: number[] = [];
	const controls = new Set<number>();
	for (let at = 0; at < model.blocks.length; at++) {
		const block = model.blocks[at]!;
		const before = base.blocks[at]!;
		if (block.id !== before.id || block.type !== before.type) return undefined;
		if (same(block, before)) continue;
		if (tableControls(block, before)) return undefined;
		if (block.contentControl || before.contentControl || block.outerContentControls) {
			// An edit inside a block control that stays as it was gives the writer the whole control,
			// which places its blocks by id (`placeControlledById`) as in the full body.
			if (
				!block.contentControl ||
				!deepEqual(block.contentControl, before.contentControl) ||
				!deepEqual(block.outerContentControls, before.outerContentControls)
			)
				return undefined;
			controls.add(index.blocks[at]!);
		}
		changed.push(at);
	}
	const whole = new Set(changed);
	if (controls.size)
		index.blocks.forEach((child, at) => {
			if (controls.has(child)) whole.add(at);
		});
	const sorted = [...whole].sort((a, b) => a - b);
	const regions: BlockRegion[] = [];
	for (let at = 0; at < sorted.length; at++) {
		const from = sorted[at]!;
		let to = from;
		while (sorted[at + 1] === to + 1) to = sorted[++at]!;
		const inside = changed.filter((block) => block >= from && block <= to);
		regions.push({
			model: [from, to + 1],
			base: [from, to + 1],
			changed: inside,
		});
	}
	return regions;
}

/**
 * Paragraphs added or removed (Enter, Backspace across paragraphs, paste): the blocks between the
 * unchanged start and end of the body, written in place of the source's. Moves, and blocks in
 * controls, take the full path.
 */
function addedOrRemoved(
	blocks: readonly Block[],
	base: readonly Block[],
	index: BodyIndex,
	same: (block: Block, before: Block) => boolean,
	tableControls: (block: Block) => boolean,
): BlockRegion[] | undefined {
	const shortest = Math.min(blocks.length, base.length);
	let head = 0;
	while (head < shortest && same(blocks[head]!, base[head]!)) head++;
	let tail = 0;
	while (
		tail < shortest - head &&
		same(blocks[blocks.length - 1 - tail]!, base[base.length - 1 - tail]!)
	)
		tail++;
	// The writer places new blocks after the source blocks it was given: give it one at least.
	if (head === base.length - tail) {
		if (head > 0) head--;
		else if (tail > 0) tail--;
		else return undefined;
	}
	const region: BlockRegion = {
		model: [head, blocks.length - tail],
		base: [head, base.length - tail],
	};
	const written = blocks.slice(...region.model);
	const replaced = base.slice(...region.base);
	const kept = new Set(
		[...base.slice(0, head), ...base.slice(base.length - tail)].map((b) => b.id),
	);
	const ids = new Set<string>();
	for (const block of [...written, ...replaced]) {
		if (block.contentControl || block.outerContentControls || tableControls(block))
			return undefined;
	}
	for (const block of written) {
		if (kept.has(block.id) || ids.has(block.id)) return undefined;
		ids.add(block.id);
	}
	// The region's edges are body children of their own (not inside a control).
	const edge = (at: number) => index.blocks[at];
	if (head > 0 && edge(head - 1) === edge(head)) return undefined;
	if (tail > 0 && edge(base.length - tail - 1) === edge(base.length - tail)) return undefined;
	return [region];
}

/** The ids of a table's cells: those of the first paragraph of each. */
const cellIds = (table: Block): string[] =>
	table.type === 'table'
		? table.rows.flatMap((row) => row.map((cell) => cell.paragraphs[0]?.id ?? ''))
		: [];

/**
 * Whether the edit takes a row or cell out of a table with an edge of a comment or bookmark. The
 * edge moves beside what is left, which can depend on where the other edge is and end in another
 * block: the writer needs the whole body for that.
 */
function movesRangeEdges(
	source: string,
	index: BodyIndex,
	blocks: readonly Block[],
	base: readonly Block[],
	regions: readonly BlockRegion[],
): boolean {
	return regions.some(({ model, base: [from, to] }) => {
		const written = new Map(blocks.slice(...model).map((block) => [block.id, block]));
		return base.slice(from, to).some((before, at) => {
			const table = written.get(before.id);
			if (before.type !== 'table' || !table) return false;
			const kept = new Set(cellIds(table));
			if (cellIds(before).every((id) => kept.has(id))) return false;
			const { start, end } = index.spans[from + at]!;
			return /comment(?:Range|Reference)|bookmark(?:Start|End)/.test(source.slice(start, end));
		});
	});
}

export type SpliceWrite = (
	document: XmlDocument,
	model: DocumentModel,
	original: Block[],
	scope: WriteScope,
) => ApplyModelResult;

const attributeText = (element: XmlElement) =>
	Array.from(element.attributes, (attribute) => `${attribute.name}=${attribute.value}`).join('\0');

/** The body element, after the page colour (`w:background`) when there is one. */
const bodyOf = (document: XmlDocument): XmlElement | undefined => {
	for (let child = document.documentElement?.firstChild; child; child = child.nextSibling)
		if (
			child.nodeType === 1 &&
			(child as XmlElement).localName === 'body' &&
			(child as XmlElement).namespaceURI === WORD_NS
		)
			return child as XmlElement;
	return undefined;
};

/** What the writer may not change in the part around the stretches it was given. */
const frame = (document: XmlDocument) => {
	const root = document.documentElement;
	const body = bodyOf(document);
	if (!root || !body) return undefined;
	// The page colour before the body is the full save's to change (`pageColorChanged`), not ours.
	let siblings = '';
	for (let child = root.firstChild; child; child = child.nextSibling)
		if (child !== body && child.nodeType === 1)
			siblings += `\u0002${buildXml(child as XmlElement)}`;
	return `${root.childNodes.length}\u0001${attributeText(root)}\u0001${attributeText(body)}${siblings}`;
};

/** Changed paragraphs hold a section break exactly where the model ends a section. */
function sectionBreaksKept(
	document: XmlDocument,
	blocks: readonly Block[],
	ends: ReadonlySet<string>,
): boolean {
	// Through block controls, as the writer reads the body.
	const body = bodyOf(document);
	const written = body ? flatBlocks(body).map((entry) => entry.element) : [];
	if (written.length !== blocks.length) return false;
	return blocks.every((block, at) => {
		const element = written[at]!;
		const properties = element.localName === 'p' ? firstWord(element, 'pPr') : undefined;
		return Boolean(properties && firstWord(properties, 'sectPr')) === ends.has(block.id);
	});
}

/** The comment `text` among the body's children (a stretch's end marker). */
function endMarker(document: XmlDocument, text: string): XmlElement | undefined {
	const data = text.slice('<!--'.length, -'-->'.length);
	for (let node = bodyOf(document)?.firstChild; node; node = node.nextSibling)
		if (node.nodeType === 8 && (node as unknown as { data: string }).data === data)
			return node as unknown as XmlElement;
	return undefined;
}

function firstWord(element: XmlElement, local: string): XmlElement | undefined {
	for (let child = element.firstChild; child; child = child.nextSibling)
		if (
			child.nodeType === 1 &&
			(child as XmlElement).localName === local &&
			(child as XmlElement).namespaceURI === WORD_NS
		)
			return child as XmlElement;
	return undefined;
}

/**
 * Writes the `changed` blocks of `model` with `write` into a document of only their stretches of
 * the source body (and its final section properties), and returns the source with those
 * stretches replaced, or undefined when the writer changed anything outside them.
 */
export function spliceBody(
	binding: PackageContext,
	index: BodyIndex,
	model: DocumentModel,
	regions: readonly BlockRegion[],
	write: SpliceWrite,
): { xml: string; result: ApplyModelResult } | undefined {
	const source = binding.sourceXml;
	if (source.includes(SENTINEL)) return undefined;
	const base = binding.base.blocks;
	if (movesRangeEdges(source, index, model.blocks, base, regions)) return undefined;
	const childOf = (block: number) => index.children[index.blocks[block]!]!;
	const section = index.children[index.section]!;
	// Each region of changed blocks, with the markup between it and its unchanged neighbours.
	const stretches: { start: number; end: number }[] = regions.map(({ base: [from, to] }) => ({
		start: from === 0 ? index.innerStart : childOf(from - 1).end,
		end: to === base.length ? section.start : childOf(to).start,
	}));
	stretches.push({ start: section.start, end: section.end });
	let documentMaxId = index.outsideMaxId;
	for (const child of index.children)
		if (!stretches.some((stretch) => child.start >= stretch.start && child.end <= stretch.end))
			documentMaxId = Math.max(documentMaxId, child.maxId);
	const marker = (at: number, end = false) => `<!--${SENTINEL}${at}${end ? '.' : ''}-->`;
	const fragment =
		source.slice(0, index.innerStart) +
		stretches
			.map(
				(stretch, at) => marker(at) + source.slice(stretch.start, stretch.end) + marker(at, true),
			)
			.join('') +
		source.slice(index.innerEnd);
	const document = parseXml(fragment);
	// The fragment as the source has it, to tell what the writer changed around the changed blocks.
	const pristine = parseXml(fragment);
	const before = frame(document);
	const blocks = regions.flatMap(({ model: [from, to] }) => model.blocks.slice(from, to));
	// New blocks go after the source blocks of their region, before its end marker.
	const grows = regions.findIndex(
		({ model: [from, to], base: [start, end] }) => to - from > end - start,
	);
	const anchor = grows < 0 ? undefined : endMarker(document, marker(grows, true));
	if (grows >= 0 && !anchor) return undefined;
	const { sections: _sections, ...rest } = model;
	const result = write(
		document,
		{ ...rest, blocks },
		regions.flatMap(({ base: [from, to] }) => base.slice(from, to)),
		{
			blocks: model.blocks,
			original: base,
			documentMaxId,
			outside: index.outsideComments,
			bookmarks: index.bookmarks,
			...(anchor && { anchor }),
		},
	);
	const ends = new Set((model.sections ?? []).slice(0, -1).map((entry) => entry.endsAtBlockId));
	if (
		before === undefined ||
		frame(document) !== before ||
		!sectionBreaksKept(document, blocks, ends)
	)
		return undefined;
	const pieces = changedPieces(document, pristine, regions, index, marker);
	const written = buildXml(document);
	let xml = '';
	let cursor = 0;
	let from = 0;
	for (const [at, stretch] of stretches.entries()) {
		const open = written.indexOf(marker(at), from);
		const close = open < 0 ? -1 : written.indexOf(marker(at, true), open);
		if (close < 0) return undefined;
		xml += source.slice(cursor, stretch.start);
		const own = pieces.get(at);
		if (own) {
			// Only the changed blocks' own elements: the rest of their controls keeps its bytes.
			let inner = stretch.start;
			for (const piece of own) {
				const begin = written.indexOf(piece.open, open);
				const end = begin < 0 ? -1 : written.indexOf(piece.close, begin);
				if (end < 0 || end > close) return undefined;
				// Inside a changed block too, what the writer left as it was keeps its bytes (a
				// picture's `&#xA;` beside the typed run).
				const block = keepUntouchedElement(
					source.slice(piece.start, piece.end),
					written.slice(begin + piece.open.length, end),
					source.slice(0, index.innerStart),
					source.slice(index.innerEnd),
				);
				xml += source.slice(inner, piece.start) + block;
				inner = piece.end;
			}
			xml += source.slice(inner, stretch.end);
		} else xml += written.slice(open + marker(at).length, close);
		cursor = stretch.end;
		from = close;
	}
	return { xml: xml + source.slice(cursor), result };
}

interface Piece {
	/** The source span of the block's own element. */
	start: number;
	end: number;
	/** The markers around its written element. */
	open: string;
	close: string;
}

/** The markup of `stretch` among the body's children, with `holes` written as one placeholder. */
function stretchText(
	document: XmlDocument,
	open: string,
	close: string,
	holes: readonly XmlElement[],
): string {
	const swaps = holes.map((element) => {
		const hole = document.createComment(`${SENTINEL}hole`);
		element.parentNode!.replaceChild(hole, element);
		return [element, hole] as const;
	});
	let text = '';
	let inside = false;
	for (let node = bodyOf(document)?.firstChild; node; node = node.nextSibling) {
		const data = node.nodeType === 8 ? (node as unknown as { data: string }).data : undefined;
		if (data === open) inside = true;
		else if (data === close) break;
		else if (inside) text += `\u0001${buildXml(node as XmlElement)}`;
	}
	for (const [element, hole] of swaps) hole.parentNode!.replaceChild(element, hole);
	return text;
}

/**
 * For each region whose writer changed nothing but its changed blocks' own elements (the block
 * controls around them, the other blocks and the markup between blocks as the source has them),
 * markers around those written elements, by stretch; none for the final section properties when
 * they are as the source has them. A stretch the writer changed more of is written whole.
 */
function changedPieces(
	document: XmlDocument,
	pristine: XmlDocument,
	regions: readonly BlockRegion[],
	index: BodyIndex,
	marker: (at: number, end?: boolean) => string,
): Map<number, Piece[]> {
	const pieces = new Map<number, Piece[]>();
	const writtenBody = bodyOf(document);
	const sourceBody = bodyOf(pristine);
	if (!writtenBody || !sourceBody) return pieces;
	const written = flatBlocks(writtenBody).map((entry) => entry.element);
	const source = flatBlocks(sourceBody).map((entry) => entry.element);
	const data = (text: string) => text.slice('<!--'.length, -'-->'.length);
	let writtenAt = 0;
	let sourceAt = 0;
	regions.forEach((region, at) => {
		const { model, base, changed } = region;
		if (changed?.length && model[1] - model[0] === base[1] - base[0]) {
			const local = changed.map((block) => block - model[0]);
			const mine = local.map((k) => written[writtenAt + k]);
			const theirs = local.map((k) => source[sourceAt + k]);
			const open = data(marker(at));
			const close = data(marker(at, true));
			if (
				mine.every(Boolean) &&
				theirs.every(Boolean) &&
				stretchText(document, open, close, mine as XmlElement[]) ===
					stretchText(pristine, open, close, theirs as XmlElement[])
			)
				pieces.set(
					at,
					(mine as XmlElement[]).map((element, k) => {
						const mark = `${SENTINEL}${at}.${local[k]}`;
						const before = document.createComment(`${mark}<`);
						const after = document.createComment(`${mark}>`);
						element.parentNode!.insertBefore(before, element);
						element.parentNode!.insertBefore(after, element.nextSibling);
						const span = index.spans[base[0] + local[k]!]!;
						return { ...span, open: `<!--${mark}<-->`, close: `<!--${mark}>-->` };
					}),
				);
		}
		writtenAt += model[1] - model[0];
		sourceAt += base[1] - base[0];
	});
	// The final section properties, which the writer reads but this save does not change.
	const last = regions.length;
	const [open, close] = [data(marker(last)), data(marker(last, true))];
	if (stretchText(document, open, close, []) === stretchText(pristine, open, close, []))
		pieces.set(last, []);
	return pieces;
}
