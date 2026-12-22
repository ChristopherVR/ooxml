// Finds the `w:altChunk` elements of a document: in the body, headers, footers and notes, in their
// table cells and in the text boxes of any of them, each with the blocks it stands between.
import type JSZip from 'jszip';
import type { Relationship } from '../../opc/index';
import { relationshipsPartFor } from '../../opc/index';
import type { ImportedContent } from '../imported-content';
import type { InlineImage, TextBoxContent } from '../inline-model';
import type { Block, DocumentModel, Note, Paragraph, Table } from '../model';
import { documentPartPath, storyRelationships } from '../package-parts';
import { flatCells, flatChildren, flatRows } from '../parse-content-control';
import type { ShapeSpec } from '../shape-model';
import { children, getW, isElement, named, parseReadOnly, WORD_NS, type XmlElement } from '../xml';

type Relationships = ReadonlyMap<string, Relationship>;

export interface FoundChunk extends Pick<
	ImportedContent,
	'inCell' | 'inBox' | 'story' | 'siblings'
> {
	element: XmlElement;
	/** The relationships of the part the element is in. */
	rels: Relationships;
	before?: Block;
	after?: Block;
	index: number;
	/** It stands in a text box the model does not show as blocks. */
	unplaced?: true;
}

type Where = Pick<FoundChunk, 'rels' | 'story' | 'inCell' | 'inBox'>;

/** The stories of the text boxes in `paragraph`, in document order; a fallback copy is skipped. */
function boxElements(paragraph: XmlElement): XmlElement[] {
	const found: XmlElement[] = [];
	const visit = (parent: XmlElement): void => {
		const inner = Array.from(parent.childNodes).filter(isElement);
		const choice = inner.some((child) => child.localName === 'Choice');
		for (const child of inner) {
			if (choice && child.localName === 'Fallback') continue;
			if (named(child, 'txbxContent')) found.push(child);
			else visit(child);
		}
	};
	visit(paragraph);
	return found;
}

/** The text boxes of a paragraph as the model holds them, in the same order. */
function boxContents(paragraph: Paragraph): TextBoxContent[] {
	const found: TextBoxContent[] = [];
	const visit = (image: Pick<InlineImage, 'textBoxContent'> & { shape?: ShapeSpec }): void => {
		// The later boxes of a linked chain have no story of their own.
		if (image.textBoxContent && !image.textBoxContent.link?.seq) found.push(image.textBoxContent);
		for (const child of image.shape?.groupChildren ?? []) if (child.shape) visit(child);
	};
	for (const run of paragraph.runs) if (run.image) visit(run.image);
	return found;
}

const holdsChunk = (element: XmlElement): boolean =>
	element.getElementsByTagNameNS(WORD_NS, 'altChunk').length > 0;

function visitBlocks(
	container: XmlElement,
	own: readonly Block[],
	where: Where,
	found: FoundChunk[],
): void {
	let index = 0;
	for (const { element } of flatChildren(container, ['p', 'tbl', 'altChunk'])) {
		const block = own[index];
		if (named(element, 'altChunk')) {
			const previous = own[index - 1];
			found.push({
				...where,
				element,
				...(block && { before: block }),
				...(previous && { after: previous }),
				...(where.story !== undefined && { siblings: own.length }),
				index,
			});
			continue;
		}
		index++;
		if (!holdsChunk(element)) continue;
		if (block?.type === 'table') visitTable(element, block, where, found);
		else if (block) visitBoxes(element, block, where, found);
	}
}

function visitTable(element: XmlElement, table: Table, where: Where, found: FoundChunk[]): void {
	for (const [row, { element: tr }] of flatRows(element).entries())
		for (const [column, { element: tc }] of flatCells(tr).entries()) {
			const cell = table.rows[row]?.[column];
			if (cell)
				visitBlocks(tc, cell.sourceBlocks ?? cell.paragraphs, { ...where, inCell: true }, found);
		}
}

function visitBoxes(
	element: XmlElement,
	paragraph: Paragraph,
	where: Where,
	found: FoundChunk[],
): void {
	const elements = boxElements(element);
	const contents = boxContents(paragraph);
	const inBox: Where = { ...where, inBox: true };
	for (const [index, story] of elements.entries()) {
		if (!holdsChunk(story)) continue;
		// A box without blocks in the model would shift every later one, so none is guessed.
		const content = elements.length === contents.length ? contents[index] : undefined;
		if (content?.blocks.length) visitBlocks(story, content.blocks, inBox, found);
		else found.push({ ...inBox, element: story, index: 0, unplaced: true });
	}
}

async function readStory(
	zip: JSZip,
	partName: string,
): Promise<{ root: XmlElement; rels: Relationships } | undefined> {
	const xml = await zip.file(partName)?.async('string');
	if (!xml?.includes('altChunk')) return undefined;
	const rels = await zip.file(relationshipsPartFor(partName))?.async('string');
	return {
		root: parseReadOnly(xml).documentElement,
		rels: storyRelationships(rels, partName),
	};
}

/** Every `w:altChunk` of the document, the body's first. */
export async function findChunks(
	body: XmlElement,
	model: DocumentModel,
	zip: JSZip,
	rels: Relationships,
): Promise<FoundChunk[]> {
	const found: FoundChunk[] = [];
	visitBlocks(body, model.blocks, { rels }, found);
	const seen = new Set<string>();
	for (const { headers, footers } of model.sections ?? [])
		for (const slots of [headers, footers])
			for (const content of [slots?.default, slots?.first, slots?.even]) {
				const partName = content?.partName;
				if (!content || !partName || seen.has(partName)) continue;
				seen.add(partName);
				const story = await readStory(zip, partName);
				if (story)
					visitBlocks(story.root, content.blocks, { rels: story.rels, story: partName }, found);
			}
	const notes = async (kind: 'footnote' | 'endnote', own: readonly Note[] | undefined) => {
		if (!own?.length) return;
		const story = await readStory(zip, documentPartPath(rels, `${kind}s`, `word/${kind}s.xml`));
		if (!story) return;
		const byId = new Map(own.map((note) => [note.id, note]));
		for (const element of children(story.root, kind)) {
			const note = byId.get(getW(element, 'id') ?? '');
			if (note)
				visitBlocks(element, note.blocks, { rels: story.rels, story: `${kind}:${note.id}` }, found);
		}
	};
	await notes('footnote', model.footnotes);
	await notes('endnote', model.endnotes);
	return found;
}
