// `w:altChunk` (ISO 29500-1, 17.17.2): a part in another format whose content a document shows in
// place. Read when the document loads and only for a document that has one. The parts are untrusted
// files inside an untrusted file, so one budget covers all of them, those nested in them included,
// and a part that is damaged, too large or not understood is reported and left out. The element and
// its part are never changed: saving copies them. The loader passes `readPackage` in and this module
// is the only lazy one: importing the loader from here would make a build that does not split keep
// every module of it (`docx-lazy-engines-inline` in `tsup.config.ts`).
import type JSZip from 'jszip';
import { declaredEntrySize, openZip } from '../../opc/zip-limits';
import { decodeXmlPartText, xmlEncodingOf } from '../../xml/decode';
import { withImportedContent, type ImportedContent } from '../imported-content';
import { readRtf } from '../load/rtf';
import { rtfStart } from '../load/rtf-header';
import type { Block, DocumentModel } from '../model';
import { prepareListNumberFormats } from '../numbering-list-format';
import type { DocxLoadLimits, ResolvedDocxLimits } from '../package-limits';
import { contentTypeForPart, resolveInternalTarget } from '../package-parts';
import type { DrawingContext } from '../drawing';
import { onOffElement } from '../simple-types';
import { first, getR, type XmlElement } from '../xml';
import { adoptContent } from './adopt';
import { chunkCopySize } from './copy-size';
import { findChunks } from './find';
import {
	blockLimit,
	ChunkRefused,
	decodeHtml,
	decodePlain,
	MAX_CHUNK_BLOCKS,
	readArchiveChunk,
	readHtmlChunk,
	readTextChunk,
	type ReadChunk,
	type Reason,
} from './formats';

type ReadPackage = typeof import('../parse').readPackage;

const MIB = 1024 * 1024;
/** The most chunk elements read, in the document and in its chunks together. */
const MAX_CHUNKS = 64;
/** A chunk may hold a document with chunks of its own, this many levels deep. */
const MAX_DEPTH = 3;
/** The largest single part, and the most bytes read from all of them, inflated. */
const MAX_PART_BYTES = 8 * MIB;
const MAX_TOTAL_BYTES = 64 * MIB;
/** The most model objects (runs, their formats, styles) all the copies shown may add together. */
const MAX_COPIED_ITEMS = 1_000_000;
/**
 * List ids no document uses: Word numbers its own from 1, and the lists of a shared document begin
 * far above what the chunks of a file have room for (`canBeRoomList`).
 */
const FIRST_NUM_ID = 1_000_000_000;

/** What is left for the chunks of one file. Shared by the chunks nested in it. */
export interface ChunkBudget {
	depth: number;
	chunks: number;
	bytes: number;
	blocks: number;
	items: number;
	numId: number;
}

/** A part as it was read, with what reading it took, the chunks nested in it included. */
interface KnownChunk {
	chunk: ReadChunk;
	bytes: number;
	chunks: number;
	items: number;
}

const REASONS: Record<Reason, string> = {
	limit: 'is larger or nested deeper than this reader shows',
	external: 'is outside the file and is never fetched',
	format: 'is in a format this reader does not show',
	damaged: 'is missing or damaged',
	place: 'is in a text box this reader does not show as text',
};

const SHOWN =
	'Imported content (altChunk) is shown in place, read only, and saved as it was. Its headers and footers are not shown, its comments only in a PDF export, and its layout can differ from Word.';

function countBlocks(blocks: readonly Block[]): number {
	let count = 0;
	const pending: (readonly Block[])[] = [blocks];
	for (let list = pending.pop(); list; list = pending.pop()) {
		count += list.length;
		for (const block of list)
			if (block.type === 'table')
				for (const row of block.rows)
					for (const cell of row) pending.push(cell.sourceBlocks ?? cell.paragraphs);
	}
	return count;
}

/** UTF-16, or the first byte that is no space is the `<` of XML, after a UTF-8 byte order mark. */
function isXml(bytes: Uint8Array): boolean {
	if (xmlEncodingOf(bytes) !== 'utf-8') return true;
	const start = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
	return bytes.subarray(start, start + 64).find((byte) => byte > 0x20) === 0x3c;
}

/** Refuses a package whose Word parts hold more than `most` paragraphs and tables, unread. */
async function checkPackageBlocks(archive: JSZip, most: number): Promise<void> {
	const block = blockLimit(most);
	for (const entry of Object.values(archive.files)) {
		// The building blocks of a template are not part of its text.
		if (entry.dir || /(?:^|\/)glossary\//i.test(entry.name)) continue;
		const bytes = await entry.async('uint8array');
		if (!isXml(bytes)) continue;
		const xml = decodeXmlPartText(bytes);
		// A namespace written with character references is still the namespace.
		if (!xml.includes('wordprocessingml') && !xml.includes('&#')) continue;
		for (const _ of xml.matchAll(/<(?:[^\s<>/:]{1,64}:)?(?:p|tbl)(?=[\s/>])/g)) block();
	}
}

/** A nested WordprocessingML package, with what its own chunks show already in place. */
async function readPackageChunk(
	bytes: Uint8Array,
	budget: ChunkBudget,
	readPackage: ReadPackage,
): Promise<ReadChunk> {
	// The parts are counted before any is inflated, against what is left for all the chunks.
	const limits = { maxInputBytes: MAX_PART_BYTES, maxTotalBytes: budget.bytes };
	const archive = await openZip(bytes, { ...limits, label: 'altChunk' });
	const declared = Object.values(archive.files).reduce(
		(total, entry) => total + declaredEntrySize(entry),
		0,
	);
	if (declared > budget.bytes) throw new ChunkRefused('limit');
	budget.bytes -= declared;
	await checkPackageBlocks(archive, budget.blocks);
	const packageLimits: DocxLoadLimits = {
		maxInputBytes: MAX_PART_BYTES,
		maxTotalBytes: Math.max(1, declared),
		maxDocumentPartBytes: MAX_PART_BYTES,
	};
	budget.depth++;
	try {
		const { model, media } = await readPackage(bytes, {
			limits: packageLimits,
			chunkBudget: budget,
		});
		return { model: withImportedContent(model), media };
	} finally {
		budget.depth--;
	}
}

async function readChunk(
	bytes: Uint8Array,
	contentType: string,
	budget: ChunkBudget,
	readPackage: ReadPackage,
): Promise<ReadChunk> {
	if (bytes[0] === 0x50 && bytes[1] === 0x4b) return readPackageChunk(bytes, budget, readPackage);
	if (rtfStart(bytes) !== undefined) {
		const { model, media } = await readRtf(bytes, { maxInputBytes: MAX_PART_BYTES }, true, {
			onParagraph: blockLimit(budget.blocks),
		});
		return { model, media, incomplete: model.warnings.some((text) => /skipped/.test(text)) };
	}
	if (/^(?:message\/rfc822|multipart\/related|application\/x-mimearchive)\b/i.test(contentType))
		return readArchiveChunk(bytes, budget.blocks);
	if (/^(?:text\/html|application\/xhtml\+xml)\b/i.test(contentType))
		return readHtmlChunk(decodeHtml(bytes), budget.blocks);
	if (/^text\/plain\b/i.test(contentType)) return readTextChunk(decodePlain(bytes), budget.blocks);
	throw new ChunkRefused('format');
}

/**
 * Reads the `w:altChunk` parts of the document (`find.ts`) into `model.importedContent` and their
 * pictures into `media`, and adds a load notice for what is shown and for what is not.
 */
export async function readAltChunks(
	body: XmlElement,
	model: DocumentModel,
	media: Map<string, Uint8Array>,
	zip: JSZip,
	{ rels, contentTypes }: Pick<DrawingContext, 'rels' | 'contentTypes'>,
	limits: ResolvedDocxLimits,
	readPackage: ReadPackage,
	budget: ChunkBudget = {
		depth: 0,
		chunks: MAX_CHUNKS,
		bytes: Math.min(MAX_TOTAL_BYTES, limits.zip.maxTotalBytes),
		blocks: MAX_CHUNK_BLOCKS,
		items: MAX_COPIED_ITEMS,
		numId: FIRST_NUM_ID,
	},
): Promise<void> {
	const contents: ImportedContent[] = [];
	const refused = new Set<Reason>();
	const notices = new Set<string>();
	/** Each part as it was read, or why it was not: several elements can name the same one. */
	const parts = new Map<string, KnownChunk | ChunkRefused>();
	const read = async (partName: string): Promise<KnownChunk> => {
		const { bytes, chunks } = budget;
		const file = zip.file(partName);
		if (!file) throw new ChunkRefused('damaged');
		const size = declaredEntrySize(file);
		if (budget.blocks <= 0 || size > MAX_PART_BYTES || size > budget.bytes)
			throw new ChunkRefused('limit');
		budget.bytes -= size;
		const type = contentTypeForPart(contentTypes, partName) ?? '';
		const chunk = await readChunk(await file.async('uint8array'), type, budget, readPackage);
		const items = chunkCopySize(chunk, budget.items);
		// What cannot be shown once is not kept in memory for the elements that follow.
		if (items > budget.items) throw new ChunkRefused('limit');
		return { chunk, bytes: bytes - budget.bytes, chunks: chunks - budget.chunks, items };
	};
	/** Charges showing a part again as if it were read again: a copy costs what the first one did. */
	const chargeAgain = ({ bytes, chunks }: KnownChunk): void => {
		if (bytes > budget.bytes || chunks > budget.chunks) throw new ChunkRefused('limit');
		budget.bytes -= bytes;
		budget.chunks -= chunks;
	};
	for (const [order, found] of (await findChunks(body, model, zip, rels)).entries()) {
		// The work a refused chunk took stays counted, not the blocks it does not show.
		const { blocks: before } = budget;
		try {
			if (found.unplaced) throw new ChunkRefused('place');
			if (budget.depth >= MAX_DEPTH || --budget.chunks < 0) throw new ChunkRefused('limit');
			const rel = found.rels.get(getR(found.element, 'id') ?? '');
			if (rel?.mode === 'External') throw new ChunkRefused('external');
			const partName = rel && resolveInternalTarget(rel.target);
			if (partName === undefined) throw new ChunkRefused('damaged');
			let known = parts.get(partName);
			if (known && !(known instanceof ChunkRefused)) chargeAgain(known);
			else if (!known) {
				known = await read(partName).catch((error: unknown) =>
					error instanceof ChunkRefused ? error : new ChunkRefused('damaged'),
				);
				parts.set(partName, known);
			}
			if (known instanceof ChunkRefused) throw known;
			const { chunk, items } = known;
			// The blocks of the chunks inside it are counted here with its own.
			budget.blocks = before;
			// Word has no notes or comments in headers and footers, nor notes in notes and text boxes.
			const withNotes = !found.story && !found.inBox;
			for (const blocks of [
				chunk.model.blocks,
				...(withNotes
					? [...(chunk.model.footnotes ?? []), ...(chunk.model.endnotes ?? [])].map(
							(note) => note.blocks,
						)
					: []),
			])
				budget.blocks -= countBlocks(blocks);
			if (budget.blocks < 0 || items > budget.items) throw new ChunkRefused('limit');
			budget.items -= items;
			const prefix = `altChunk${order + 1}-`;
			const matchSource = first(first(found.element, 'altChunkPr'), 'matchSrc');
			const adopted = adoptContent(chunk.model, chunk.media, model, {
				prefix,
				numId: () => budget.numId++,
				keepSource: onOffElement(matchSource) ?? false,
				notes: withNotes,
			});
			await prepareListNumberFormats(adopted.numbering && { ...adopted.numbering, warnings: [] });
			for (const [name, part] of chunk.media)
				media.set(prefix + name, part instanceof Uint8Array ? part : part.bytes);
			contents.push({
				partName,
				...(found.before && { before: found.before.id }),
				...(found.after && { after: found.after.id }),
				index: found.index,
				...(found.inCell && { inCell: true as const }),
				...(found.inBox && { inBox: true as const }),
				...(found.story !== undefined && { story: found.story }),
				...(found.siblings !== undefined && { siblings: found.siblings }),
				...adopted,
			});
			if (chunk.incomplete)
				notices.add('Some pictures or objects of imported content (altChunk) are not shown.');
			if (chunk.truncated)
				notices.add(
					'Imported HTML (altChunk) is longer than this reader formats: its end is shown as plain text.',
				);
			// What the chunks inside it could not show.
			for (const warning of chunk.model.warnings)
				if (warning.includes('(altChunk)') && warning !== SHOWN) notices.add(warning);
		} catch (error) {
			budget.blocks = before;
			refused.add(error instanceof ChunkRefused ? error.reason : 'damaged');
		}
	}
	if (contents.length) {
		model.importedContent = contents;
		model.warnings.push(SHOWN);
	}
	for (const reason of refused)
		notices.add(
			`Imported content (altChunk) that ${REASONS[reason]} is not shown; it is saved as it was.`,
		);
	model.warnings.push(...notices);
}
