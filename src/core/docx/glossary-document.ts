// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The document's own building blocks: the entries of its glossary document
// (`word/glossary/document.xml`, `w:docPart`). Quick Parts, AutoText and the Building Blocks
// Organizer read them, insert them and add new ones from a selection. `glossary-write.ts` saves the
// entries added or deleted, in a module of its own that loading a document does not need. Pictures
// inside an entry are not resolved here, since the glossary part has its own relationships:
// `glossary-entry-content.ts` reads them when the entry is inserted.
import type JSZip from 'jszip';
import type { Block, DocumentModel, Paragraph } from './model';
import { mapStoryBlocks } from './cell-blocks';
import { parseBlocksFromContainer } from './block-parser';
import { declaredEntrySize } from '../opc/index';
import { resolveInternalTarget, type Relationship } from './package-parts';
import { children, first, getW, parseXml, type XmlElement } from './xml';

export const GLOSSARY_RELATIONSHIP =
	'http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument';
export const GLOSSARY_PART = 'word/glossary/document.xml';
/** The glossary's own size limit: a part larger than this is left alone and not listed. */
export const GLOSSARY_XML_LIMIT = 8_000_000;

/** Word's building block galleries that Quick Parts and AutoText show. */
export type GlossaryGallery = 'docParts' | 'autoTxt';

export interface GlossaryEntry {
	name: string;
	/** `w:docPartGallery`: `docParts` is the Quick Parts gallery, `autoTxt` AutoText; others are kept. */
	gallery: string;
	category: string;
	description?: string;
	blocks: Block[];
	/** Read from the file (and so already in the part); entries added in the editor lack it. */
	loaded?: true;
	/** Its part has pictures, link targets, notes or comments of it, which `blocks` or a copy lack. */
	partial?: true;
}

/** An entry's identity inside a glossary: Word keys building blocks by name, gallery and category. */
export const glossaryEntryKey = (entry: Pick<GlossaryEntry, 'name' | 'gallery' | 'category'>) =>
	`${entry.gallery}\u0000${entry.category}\u0000${entry.name}`;

/**
 * A `w:docPart`'s name, gallery and category, when it has a name and a body. Saving compares
 * entries by these alone, which keeps the block parser out of the save path.
 */
function headingOf(part: XmlElement) {
	const properties = first(part, 'docPartPr');
	const name = getW(first(properties, 'name'), 'val');
	const body = first(part, 'docPartBody');
	if (!name || !body) return undefined;
	const category = first(properties, 'category');
	const heading = {
		name,
		gallery: getW(first(category, 'gallery'), 'val') ?? 'placeholder',
		category: getW(first(category, 'name'), 'val') ?? 'General',
	};
	return { heading, properties, body };
}

/** The key of a `w:docPart` that has a name and a body. */
export const partKey = (part: XmlElement): string | undefined => {
	const read = headingOf(part);
	return read && glossaryEntryKey(read.heading);
};

/** Whether an element in `body` names a relationship, a note or a comment of its part. */
const namesOthers = (body: XmlElement): boolean =>
	Array.from(body.getElementsByTagNameNS('*', '*')).some(
		(element) =>
			/^(footnote|endnote|comment)Reference$/.test(element.localName ?? '') ||
			Array.from(element.attributes).some((attribute) =>
				attribute.namespaceURI?.endsWith('/relationships'),
			),
	);

function entryOf(part: XmlElement, index: number): GlossaryEntry | undefined {
	const read = headingOf(part);
	if (!read) return undefined;
	const description = getW(first(read.properties, 'description'), 'val');
	return {
		...read.heading,
		...(description ? { description } : {}),
		blocks: parseBlocksFromContainer(read.body, `gl${index}-`),
		loaded: true,
		...(namesOthers(read.body) && { partial: true }),
	};
}

/** The glossary document's entries; a part that cannot be read yields none. */
export async function readGlossaryEntries(
	zip: JSZip,
	relationships: ReadonlyMap<string, Relationship>,
	model: DocumentModel,
): Promise<void> {
	const relationship = [...relationships.values()].find(
		(entry) => entry.type === GLOSSARY_RELATIONSHIP && entry.mode === 'Internal',
	);
	const partName = relationship && resolveInternalTarget(relationship.target);
	const file = partName && zip.file(partName);
	if (!file) return;
	model.glossaryPart = partName;
	// The size is checked from the zip directory, before the part is inflated.
	if (declaredEntrySize(file) > GLOSSARY_XML_LIMIT) return;
	try {
		const xml = await file.async('string');
		if (xml.length > GLOSSARY_XML_LIMIT) throw new Error('the part is too large');
		const parts = first(parseXml(xml).documentElement, 'docParts');
		const entries = (parts ? children(parts, 'docPart') : []).flatMap((part, index) => {
			const entry = entryOf(part, index);
			return entry ? [entry] : [];
		});
		if (entries.length) model.glossary = entries;
	} catch {
		// An unreadable part is left as it is and its entries are not listed; `readPlaceholderTexts`
		// is the one that reports a glossary it needs.
	}
}

const textOf = (paragraph: Paragraph): string => paragraph.runs.map((run) => run.text).join('');

/** The first line of an entry, for the Organizer's preview. */
export const glossaryPreview = (entry: GlossaryEntry): string =>
	entry.blocks.flatMap((block) => (block.type === 'paragraph' ? [textOf(block)] : []))[0] ?? '';

/**
 * Whether `blocks` can be written into a glossary entry: no pictures or drawings, links, notes or
 * comments, since those need relationships or parts the glossary part does not have.
 */
export function glossaryBlocksWritable(blocks: readonly Block[]): boolean {
	const paragraphs = (list: readonly Block[]): Paragraph[] =>
		list.flatMap((block) =>
			block.type === 'paragraph' ? [block] : block.rows.flat().flatMap((cell) => cell.paragraphs),
		);
	return paragraphs(blocks).every((paragraph) =>
		paragraph.runs.every(
			(run) => !run.image && !run.link && !run.noteReference && !run.commentIds?.length,
		),
	);
}

/**
 * `blocks` as an inserted copy: every paragraph and table has a new id, so none repeats one in use.
 * Notes and comments are left out: their ids name those of the glossary's own parts, and the
 * document's note or comment with that id is another one.
 */
export function glossaryBlocksCopy(blocks: readonly Block[], prefix: string): Block[] {
	let next = 0;
	const id = () => `${prefix}${next++}`;
	return mapStoryBlocks(
		structuredClone(blocks) as Block[],
		(paragraph) => ({
			...paragraph,
			id: id(),
			runs: paragraph.runs
				.filter((run) => !run.noteReference)
				.map(({ commentIds: _comments, ...run }) => run),
		}),
		id,
	);
}
