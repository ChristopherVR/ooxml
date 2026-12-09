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

/**
 * The body blocks a full write would rewrite (`writeParagraphImpl` and `writeTable` return the
 * others untouched), or undefined when this save must take the full path.
 */
export function changedBlocks(
	model: DocumentModel,
	base: DocumentModel,
	index: BodyIndex,
): number[] | undefined {
	if (
		model.blocks.length !== base.blocks.length ||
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
	const changed: number[] = [];
	const controls = new Set<number>();
	for (let at = 0; at < model.blocks.length; at++) {
		const block = model.blocks[at]!;
		const before = base.blocks[at]!;
		if (block.id !== before.id || block.type !== before.type) return undefined;
		const same =
			equivalentBlocks(block, before) &&
			(block.type !== 'paragraph' ||
				continuationKey(next.get(block.id)) === continuationKey(original.get(block.id)));
		if (same) continue;
		// Row and cell controls take fresh ids from every control in the part.
		if (block.type === 'table' && JSON.stringify([block, before]).includes('"contentControl"'))
			return undefined;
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
	if (!controls.size) return changed;
	const whole = new Set(changed);
	index.blocks.forEach((child, at) => {
		if (controls.has(child)) whole.add(at);
	});
	return [...whole].sort((a, b) => a - b);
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
	changed: readonly number[],
	write: SpliceWrite,
): { xml: string; result: ApplyModelResult } | undefined {
	const source = binding.sourceXml;
	if (source.includes(SENTINEL)) return undefined;
	const base = binding.base.blocks;
	const childOf = (block: number) => index.children[index.blocks[block]!]!;
	const section = index.children[index.section]!;
	// Each run of changed blocks, with the markup between it and its unchanged neighbours.
	const stretches: { start: number; end: number }[] = [];
	for (let at = 0; at < changed.length; at++) {
		const from = changed[at]!;
		let to = from;
		while (changed[at + 1] === to + 1) to = changed[++at]!;
		stretches.push({
			start: from === 0 ? index.innerStart : childOf(from - 1).end,
			end: to === base.length - 1 ? section.start : childOf(to + 1).start,
		});
	}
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
	const blocks = changed.map((at) => model.blocks[at]!);
	const { sections: _sections, ...rest } = model;
	const result = write(
		document,
		{ ...rest, blocks },
		changed.map((at) => base[at]!),
		{ blocks: model.blocks, original: base, documentMaxId, outside: index.outsideComments },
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
