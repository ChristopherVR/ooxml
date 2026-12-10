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
 * Whatever the writer could do outside those stretches sends the save down the full path: copies,
 * block content controls, section or page colour edits, added, removed or moved blocks, a changed
 * root element, and a source the lightweight parser declines.
 */
import { deepEqual } from './deep-equal';
import { equivalentBlocks } from './equivalent-blocks';
import { pageColorChanged } from './page-background';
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
	const parts = (slots: HeaderFooterSlots | undefined) =>
		slots &&
		Object.fromEntries(
			Object.entries(slots).map(([slot, content]: [string, HeaderFooterContent | undefined]) => [
				slot,
				content && { partName: content.partName, sourcePartName: content.sourcePartName },
			]),
		);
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
			// An edit inside a block control that stays as it was rewrites the whole control, which
			// the writer places by id among its blocks (`placeBlocksById`) as in the full body.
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
		regions.push({ model: [from, to + 1], base: [from, to + 1] });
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
	const kept = new Set([...base.slice(0, head), ...base.slice(base.length - tail)].map((b) => b.id));
	const ids = new Set<string>();
	for (const block of [...written, ...replaced]) {
		if (block.contentControl || block.outerContentControls || tableControls(block)) return undefined;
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
	const document = parseXml(
		source.slice(0, index.innerStart) +
			stretches
				.map(
					(stretch, at) => marker(at) + source.slice(stretch.start, stretch.end) + marker(at, true),
				)
				.join('') +
			source.slice(index.innerEnd),
	);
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
	const written = buildXml(document);
	let xml = '';
	let cursor = 0;
	let from = 0;
	for (const [at, stretch] of stretches.entries()) {
		const open = written.indexOf(marker(at), from);
		const close = open < 0 ? -1 : written.indexOf(marker(at, true), open);
		if (close < 0) return undefined;
		xml += source.slice(cursor, stretch.start) + written.slice(open + marker(at).length, close);
		cursor = stretch.end;
		from = close;
	}
	return { xml: xml + source.slice(cursor), result };
}
