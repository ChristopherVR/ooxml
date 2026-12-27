// Reads how the opened file wrote the drawings that a save moves (`kept-drawing.ts`).
import type JSZip from 'jszip';
import { parseRelationships, relationshipsPartFor, resolvePartPath } from '../opc/relationships';
import { deepEqual } from './deep-equal';
import type { DocPrIdAllocator } from './docpr-ids';
import { documentRevisionBlockLists } from './document-paragraphs';
import type { InlineImage } from './inline-model';
import { isKeptDrawing, rememberMoved } from './kept-drawing';
import type { Block, DocumentModel, Paragraph } from './model';
import type { PackageContext } from './parse';

const paragraphsOf = (blocks: readonly Block[]): Paragraph[] =>
	blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block]
			: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
	);

const keptIn = ({ runs }: Paragraph) =>
	runs.flatMap(({ image }) => (image && isKeptDrawing(image) ? [image] : []));

const paragraphsById = (model: DocumentModel) =>
	new Map(
		documentRevisionBlockLists(model)
			.flatMap(paragraphsOf)
			.map((paragraph) => [paragraph.id, paragraph]),
	);

/** The kept drawings of `model` that the same paragraph of `other` does not hold. */
function onlyIn(model: DocumentModel, other: DocumentModel): InlineImage[] {
	const others = paragraphsById(other);
	return [...paragraphsById(model).values()].flatMap((paragraph) => {
		const same = others.get(paragraph.id);
		const held = same ? keptIn(same) : [];
		return keptIn(paragraph).filter((image) => {
			const at = held.findIndex((each) => deepEqual(each, image));
			if (at >= 0) held.splice(at, 1);
			return at < 0;
		});
	});
}

/** Whether a paragraph with a kept drawing changed: its writer may not find the drawing where it was. */
function changesPlace(model: DocumentModel, base: DocumentModel): boolean {
	const paragraphs = [...paragraphsById(model).values()].filter((each) => keptIn(each).length);
	if (!paragraphs.length) return false;
	const before = paragraphsById(base);
	return paragraphs.some(({ id, runs }) => !deepEqual(runs, before.get(id)?.runs));
}

/** What a drawing shows, without where it stands, how large it is and what it is called. */
function artwork({
	widthPx: _width,
	heightPx: _height,
	placement: _placement,
	transform: _transform,
	altText: _alt,
	title: _title,
	decorative: _decorative,
	drawingName: _name,
	...image
}: InlineImage) {
	return image;
}

/** Reads how the opened file wrote the drawings, when one may have moved. */
export async function readMovedDrawings(
	zip: JSZip,
	mainPart: string,
	model: DocumentModel,
	binding: PackageContext | undefined,
	docPrIds: DocPrIdAllocator,
): Promise<void> {
	if (!binding || !changesPlace(model, binding.base)) return;
	const { readDrawingSources } = await import('./compare/drawing-source');
	const nameOf = (part: string) => (part === 'word/document.xml' ? mainPart : part);
	const relationships = async (part: string) =>
		parseRelationships(await zip.file(relationshipsPartFor(nameOf(part)))?.async('string'));
	const sources = await readDrawingSources(
		{
			xml: async (part) =>
				nameOf(part) === mainPart ? binding.sourceXml : zip.file(part)?.async('string'),
			relationships,
			relationship: async (part, id) => {
				const found = (await relationships(part)).get(id);
				if (!found) return undefined;
				const { type, mode, target } = found;
				return mode === 'External'
					? { type, target }
					: { type, partName: resolvePartPath(nameOf(part), target) };
			},
		},
		binding.base,
	);
	// Two drawings that this model cannot tell apart look the same: the one that left its place moved.
	const left = new Set(onlyIn(binding.base, model));
	const entries = [...sources]
		.map(([image, source]) => ({ ...source, image }))
		.sort((a, b) => Number(left.has(b.image)) - Number(left.has(a.image)));
	rememberMoved(
		docPrIds,
		(image) =>
			entries.find((entry) => deepEqual(entry.image, image)) ??
			entries.find((entry) => deepEqual(artwork(entry.image), artwork(image))) ??
			entries.find((entry) => image.drawingId && entry.image.drawingId === image.drawingId),
	);
}
