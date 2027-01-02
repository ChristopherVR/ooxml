// Reads how the opened file wrote the drawings that a save moves (`kept-drawing.ts`). `save.ts` loads it
// as `#moved-drawings` for a document with such a drawing, and hands it what both use.
import type JSZip from 'jszip';
import { readDrawingSources } from './compare/drawing-source';
import { parseRelationships, relationshipsPartFor, resolvePartPath } from '../opc/relationships';
import { deepEqual } from './deep-equal';
import { withoutBookmarks } from './drawing-stories';
import type { InlineImage } from './inline-model';
import { hasOwnParts, type CarriedSource, type FindSourceDrawing } from './kept-drawing';
import type { Block, DocumentModel, Paragraph, PendingMediaPart } from './model';
import type { PackageContext } from './parse';
import { placeCarriedParts } from './place-carried';

const paragraphsOf = (blocks: readonly Block[]): Paragraph[] =>
	blocks.flatMap((block) =>
		block.type === 'paragraph'
			? [block]
			: block.rows.flatMap((row) => row.flatMap((cell) => cell.paragraphs)),
	);

/** The paragraphs of all stories of a document, and which of their drawings are only kept. */
export interface KeptIn {
	stories(model: DocumentModel): readonly (readonly Block[])[];
	isKept(image: InlineImage): boolean;
}

class Paragraphs {
	private readonly byId: ReadonlyMap<string, Paragraph>;

	constructor(
		model: DocumentModel,
		private readonly how: KeptIn,
	) {
		const paragraphs = how.stories(model).flatMap(paragraphsOf);
		this.byId = new Map(paragraphs.map((paragraph) => [paragraph.id, paragraph]));
	}

	private keptIn({ runs }: Paragraph): InlineImage[] {
		return runs.flatMap(({ image }) => (image && this.how.isKept(image) ? [image] : []));
	}

	/** Whether one with a kept drawing is not as in `before`: its writer may not find the drawing. */
	changed(before: Paragraphs): boolean {
		return [...this.byId.values()].some(
			(each) => this.keptIn(each).length && !deepEqual(each.runs, before.byId.get(each.id)?.runs),
		);
	}

	/** The kept drawings that the same paragraph of `other` does not hold. */
	notIn(other: Paragraphs): InlineImage[] {
		return [...this.byId.values()].flatMap((paragraph) => {
			const same = other.byId.get(paragraph.id);
			const held = same ? this.keptIn(same) : [];
			return this.keptIn(paragraph).filter((image) => {
				const at = held.findIndex((each) => deepEqual(each, image));
				if (at >= 0) held.splice(at, 1);
				return at < 0;
			});
		});
	}
}

/**
 * What a drawing shows, without where it stands, how large it is, what it is called and its bookmarks,
 * of which a copy in the same document has none.
 */
const artwork = (image: InlineImage) => unplaced(withoutBookmarks(image, () => true));

function unplaced({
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

/** Puts the parts of the pasted drawings among `images` in `zip`, and returns how to write these. */
export async function placeCarried(
	zip: JSZip,
	images: readonly InlineImage[],
	pending: ReadonlyMap<string, PendingMediaPart>,
): Promise<ReadonlyMap<string, CarriedSource>> {
	const used = new Map<string, CarriedSource>();
	for (const { drawingId } of images) {
		const drawing = drawingId && pending.get(drawingId)?.drawing;
		if (!drawing || used.has(drawingId)) continue;
		used.set(drawingId, drawing);
		await placeCarriedParts(zip, drawing.parts);
	}
	return used;
}

/** Reads how the opened file wrote the drawings, when one may have moved. */
export async function readMovedDrawings(
	zip: JSZip,
	mainPart: string,
	model: DocumentModel,
	binding: PackageContext,
	how: KeptIn,
): Promise<FindSourceDrawing | undefined> {
	const after = new Paragraphs(model, how);
	const before = new Paragraphs(binding.base, how);
	if (!after.changed(before)) return undefined;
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
	const left = new Set(before.notIn(after));
	const entries = [...sources]
		.map(([image, source]) => ({ ...source, image, inPlace: !left.has(image) }))
		.sort((a, b) => Number(a.inPlace) - Number(b.inPlace));
	return (image) =>
		entries.find((entry) => deepEqual(entry.image, image)) ??
		entries.find((entry) => deepEqual(artwork(entry.image), artwork(image))) ??
		entries.find((entry) => image.drawingId && entry.image.drawingId === image.drawingId);
}

/**
 * `find` for a save with the `kept` drawings, which gives a chart or SmartArt to one place alone: a host
 * can have put it in two, and a second drawing with the same parts is left out of the file.
 */
export function inOnePlace(
	find: FindSourceDrawing,
	kept: readonly InlineImage[],
): FindSourceDrawing {
	const places = new Map<object, number>();
	for (const image of kept) {
		const source = hasOwnParts(image) && find(image);
		if (source) places.set(source, (places.get(source) ?? 0) + 1);
	}
	const given = new Set<object>();
	return (image) => {
		const source = find(image);
		if (!source || (places.get(source) ?? 0) < 2) return source;
		if (source.inPlace || given.has(source)) return undefined;
		given.add(source);
		return source;
	};
}
