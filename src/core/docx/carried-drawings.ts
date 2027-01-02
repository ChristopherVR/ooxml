// Drawings that only their markup describes, carried to a document they do not come from: a box with
// a shadow, a group with a picture or a chart, SmartArt. Each comes with the parts it names, under
// names and relationship ids that no document has yet, so that a paste is a matter of names.
// What is read is a package, be it a save of the document it was copied from or what another window
// put on the clipboard: both are held to the same rules (`carried-markup.ts`) and limits. Loaded as
// `#carried-drawings` for the first copy or paste of one.
import JSZip from 'jszip';
import { RELATIONSHIP_TYPES } from '../opc/relationship-types';
import { openZip } from '../opc/zip-limits';
import { Allowance, MAX_PARTS, MAX_TOTAL } from './carried-limits';
import { cleanMarkup, declareNamedPrefixes } from './carried-markup';
import { Carrier, OPEN_XML, relationshipsOf, type Owner } from './carried-parts';
import { drawingTexts, mapDrawingStories } from './drawing-stories';
import type { InlineImage } from './inline-model';
import { isKeptDrawing, type CarriedPart, type CarriedSource } from './kept-drawing';
import type { Block, LoadedDocument, PendingMediaPart } from './model';
import { locateMainDocumentPart } from './package-parts';
import { placeCarriedParts } from './place-carried';
import { children, elements, first, makeW, parseXml, WORD_NS, type XmlElement } from './xml';

export { Allowance };

const RECEIVED_LIMITS = {
	maxInputBytes: MAX_TOTAL,
	maxTotalBytes: 2 * MAX_TOTAL,
	maxEntries: 3 * MAX_PARTS,
	label: 'Copied drawing',
} as const;

/** The `w:drawing` of a run, also when older programs are offered another one in its place. */
function drawingOf(paragraph: XmlElement): XmlElement | undefined {
	for (const run of children(paragraph, 'r'))
		for (const child of elements(run)) {
			if (child.localName === 'drawing' && child.namespaceURI === WORD_NS) return child;
			if (child.localName !== 'AlternateContent') continue;
			for (const choice of elements(child)) {
				const drawing = choice.localName === 'Choice' && first(choice, 'drawing');
				if (drawing) return drawing;
			}
		}
	return undefined;
}

/** A document with `source` and nothing else. */
async function packageWith({ xml, relationships, parts }: Omit<CarriedSource, 'image'>) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
	);
	const main: CarriedPart = {
		name: 'word/document.xml',
		content: `<w:document xmlns:w="${WORD_NS}"><w:body><w:p>${xml}</w:p><w:sectPr/></w:body></w:document>`,
		contentType: `${OPEN_XML}wordprocessingml.document.main+xml`,
		relationships,
	};
	const root = { rId1: { type: RELATIONSHIP_TYPES.officeDocument, partName: main.name } };
	await placeCarriedParts(zip, [
		{ name: '', content: '', contentType: '', relationships: root },
		main,
		...parts,
	]);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

/** A pasted drawing, and what the document has to keep for it until it is saved. */
export interface CarriedCopy {
	image: InlineImage;
	media: Map<string, PendingMediaPart>;
}

/** A drawing that can go into any document. */
export class CarriedDrawing {
	constructor(
		private readonly source: CarriedSource,
		/** What begins each of its names. */
		private readonly token: string,
		/** It as a document of its own, for another window; undefined when it may not leave the page. */
		readonly file: Uint8Array | undefined,
	) {}

	/** The drawing, with the text in its boxes that `texts` are; undefined when there are other boxes. */
	withTexts(texts: readonly (readonly Block[])[]): InlineImage | undefined {
		const { image } = this.source;
		let next = 0;
		const filled = mapDrawingStories(image, () => [...(texts[next++] ?? [])]);
		return next === texts.length ? filled : undefined;
	}

	/**
	 * A new drawing with the text in the boxes of `original` as `story` copies it, which is undefined
	 * where that cannot be whole. `name` is one that nothing in any document has.
	 */
	copy(
		original: InlineImage,
		name: string,
		story: (blocks: Block[], index: number) => Block[] | undefined,
	): CarriedCopy | undefined {
		const token = tokenFor(name);
		const texts: Block[][] = [];
		for (const [index, blocks] of drawingTexts(original).entries()) {
			const text = story(blocks, index);
			if (!text) return undefined;
			texts.push(text);
		}
		const renamed = <T>(value: T): T =>
			JSON.parse(JSON.stringify(value).replaceAll(this.token, token)) as T;
		const { image, xml, relationships, parts } = this.source;
		const source: CarriedSource = {
			image: { ...renamed(image), drawingId: token },
			xml: renamed(xml),
			relationships: renamed(relationships),
			parts: parts.map(({ content, ...part }) => ({
				...renamed(part),
				content: typeof content === 'string' ? content.replaceAll(this.token, token) : content,
			})),
		};
		const filled = new CarriedDrawing(source, token, undefined).withTexts(texts);
		if (!filled) return undefined;
		const media = new Map<string, PendingMediaPart>([
			[token, { bytes: new Uint8Array(), contentType: '', drawing: source }],
		]);
		for (const { name: partName, content, contentType } of source.parts)
			if (typeof content !== 'string' && contentType.startsWith('image/'))
				media.set(partName, { bytes: content, contentType });
		return { image: filled, media };
	}
}

/** Delimited, so that no name is the start of another. */
const tokenFor = (name: string) => `c${name}x`;

/**
 * The drawings of `file`, a document with one in each paragraph; undefined for one that cannot go to
 * another document whole. `received` is for a file of another window, which has one drawing and may hold
 * nothing that a copy made here would not; it is what is left for all files of the paste. `load` is
 * `loadDocx`, which the page has already.
 */
export async function carryDrawings(
	file: Uint8Array,
	newName: () => string,
	load: (file: Uint8Array) => Promise<LoadedDocument>,
	received?: Allowance,
): Promise<(CarriedDrawing | undefined)[]> {
	const zip = await openZip(file, received ? RECEIVED_LIMITS : {});
	// What tells where the document is counts too.
	for (const name of ['[Content_Types].xml', '_rels/.rels'])
		if (received && zip.file(name)) await received.readText(zip, name);
	const part = await locateMainDocumentPart(zip);
	// The save of a whole document may be larger than one drawing.
	const text = received
		? await received.readText(zip, part)
		: await zip.file(part)?.async('string');
	const document = parseXml(text ?? '');
	const relationships = await relationshipsOf(zip, part, received ?? new Allowance());
	const body = first(document.documentElement, 'body');
	const paragraphs = body ? children(body, 'p') : [];
	if (received && paragraphs.length > 1) throw new Error('More than one copied drawing in a file.');
	const found: (CarriedDrawing | undefined)[] = [];
	for (const paragraph of paragraphs)
		found.push(
			await carry(
				zip,
				{ part, relationships },
				drawingOf(paragraph),
				newName(),
				load,
				received ?? new Allowance(),
			).then(
				(drawing) => (received && !drawing?.file ? undefined : drawing),
				() => undefined,
			),
		);
	return found;
}

async function carry(
	zip: JSZip,
	from: Pick<Owner, 'part' | 'relationships'>,
	drawing: XmlElement | undefined,
	name: string,
	load: (file: Uint8Array) => Promise<LoadedDocument>,
	allowance: Allowance,
): Promise<CarriedDrawing | undefined> {
	if (!drawing) return undefined;
	const token = tokenFor(name);
	const host: Owner = { ...from, brought: {}, prefix: `${token}r` };
	const carrier = new Carrier(zip, host, token, allowance);
	const run = makeW(drawing.ownerDocument, 'r');
	const [content, ...others] = elements(drawing);
	if (!content || others.length) return undefined;
	const references = cleanMarkup(content);
	declareNamedPrefixes(content, run);
	await carrier.resolve(references, host);
	run.appendChild(drawing);
	const source = {
		xml: carrier.written(run),
		relationships: host.brought,
		parts: carrier.parts,
	};
	const file = await packageWith(source);
	const { model } = await load(file);
	const block = model.blocks[0];
	const image = block?.type === 'paragraph' ? block.runs[0]?.image : undefined;
	if (!image || !isKeptDrawing(image)) return undefined;
	return new CarriedDrawing({ ...source, image }, token, carrier.plain ? file : undefined);
}
