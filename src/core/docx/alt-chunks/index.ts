// `w:altChunk` (ISO 29500-1, 17.17.2): a part in another format whose content a document shows in
// place. Read when the document loads and only for a document that has one. The parts are untrusted
// files inside an untrusted file, so one budget covers all of them, those nested in them included,
// and a part that is damaged, too large or not understood is reported and left out. The element and
// its part are never changed: saving copies them. The loader passes `readPackage` in and this module
// is the only lazy one: importing the loader from here would make a build that does not split keep
// every module of it (`docx-lazy-engines-inline` in `tsup.config.ts`).
import type JSZip from 'jszip';
import { declaredEntrySize, openZip } from '../../opc/zip-limits';
import { withImportedContent, type ImportedContent } from '../imported-content';
import { readRtf } from '../load/rtf';
import { rtfStart } from '../load/rtf-header';
import type { Block, DocumentModel, Table } from '../model';
import { prepareListNumberFormats } from '../numbering-list-format';
import type { DocxLoadLimits, ResolvedDocxLimits } from '../package-limits';
import { contentTypeForPart, resolveInternalTarget } from '../package-parts';
import type { DrawingContext } from '../drawing';
import { onOffElement } from '../simple-types';
import { flatCells, flatChildren, flatRows } from '../parse-content-control';
import { first, getR, named, type XmlElement } from '../xml';
import { adoptContent } from './adopt';
import {
	decodeHtml,
	decodePlain,
	MAX_CHUNK_BLOCKS,
	readArchiveChunk,
	readHtmlChunk,
	readTextChunk,
	type ReadChunk,
} from './formats';

type ReadPackage = typeof import('../parse').readPackage;

const MIB = 1024 * 1024;
/** The most chunks shown, in the document and in its chunks together. */
const MAX_CHUNKS = 64;
/** A chunk may hold a document with chunks of its own, this many levels deep. */
const MAX_DEPTH = 3;
/** The largest single part, and the most bytes read from all of them, inflated. */
const MAX_PART_BYTES = 8 * MIB;
const MAX_TOTAL_BYTES = 64 * MIB;
/** List ids no document uses: Word numbers its own from 1. */
const FIRST_NUM_ID = 1_000_000_000;

/** What is left for the chunks of one file. Shared by the chunks nested in it. */
export interface ChunkBudget {
	depth: number;
	chunks: number;
	bytes: number;
	blocks: number;
	numId: number;
}

type Reason = 'limit' | 'external' | 'format' | 'damaged';

class ChunkRefused extends Error {
	constructor(readonly reason: Reason) {
		super(reason);
	}
}

const REASONS: Record<Reason, string> = {
	limit: 'is larger or nested deeper than this reader shows',
	external: 'is outside the file and is never fetched',
	format: 'is in a format this reader does not show',
	damaged: 'is missing or damaged',
};

interface Found {
	element: XmlElement;
	before?: Block;
	after?: Block;
	index: number;
	inCell?: true;
}

/** Every `w:altChunk` of the body and its table cells, with the blocks around it. */
function findChunks(body: XmlElement, blocks: readonly Block[]): Found[] {
	const found: Found[] = [];
	const visit = (container: XmlElement, own: readonly Block[], inCell: boolean): void => {
		let index = 0;
		for (const { element } of flatChildren(container, ['p', 'tbl', 'altChunk'])) {
			const block = own[index];
			if (named(element, 'altChunk')) {
				const previous = own[index - 1];
				found.push({
					element,
					...(block && { before: block }),
					...(previous && { after: previous }),
					index,
					...(inCell && { inCell }),
				});
				continue;
			}
			index++;
			if (named(element, 'tbl') && block?.type === 'table') visitTable(element, block);
		}
	};
	const visitTable = (element: XmlElement, table: Table): void => {
		for (const [row, { element: tr }] of flatRows(element).entries())
			for (const [column, { element: tc }] of flatCells(tr).entries()) {
				const cell = table.rows[row]?.[column];
				if (cell) visit(tc, cell.sourceBlocks ?? cell.paragraphs, true);
			}
	};
	visit(body, blocks, false);
	return found;
}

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
		const { model, media } = await readRtf(bytes, { maxInputBytes: MAX_PART_BYTES }, true);
		return { model, media };
	}
	if (/^(?:message\/rfc822|multipart\/related|application\/x-mimearchive)\b/i.test(contentType))
		return readArchiveChunk(bytes);
	if (/^(?:text\/html|application\/xhtml\+xml)\b/i.test(contentType))
		return readHtmlChunk(decodeHtml(bytes));
	if (/^text\/plain\b/i.test(contentType)) return readTextChunk(decodePlain(bytes));
	throw new ChunkRefused('format');
}

/**
 * Reads the `w:altChunk` parts of `body` into `model.importedContent` and their pictures into
 * `media`, and adds a load notice for what is shown and for what is not.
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
		numId: FIRST_NUM_ID,
	},
): Promise<void> {
	const contents: ImportedContent[] = [];
	const refused = new Set<Reason>();
	for (const [order, found] of findChunks(body, model.blocks).entries()) {
		try {
			if (budget.depth >= MAX_DEPTH || --budget.chunks < 0) throw new ChunkRefused('limit');
			const rel = rels.get(getR(found.element, 'id') ?? '');
			if (rel?.mode === 'External') throw new ChunkRefused('external');
			const partName = rel && resolveInternalTarget(rel.target);
			const file = partName === undefined ? undefined : zip.file(partName);
			if (!file || partName === undefined) throw new ChunkRefused('damaged');
			const size = declaredEntrySize(file);
			if (size > MAX_PART_BYTES || size > budget.bytes) throw new ChunkRefused('limit');
			budget.bytes -= size;
			const type = contentTypeForPart(contentTypes, partName) ?? '';
			const chunk = await readChunk(await file.async('uint8array'), type, budget, readPackage);
			budget.blocks -= countBlocks(chunk.model.blocks);
			if (budget.blocks < 0) throw new ChunkRefused('limit');
			const prefix = `altChunk${order + 1}-`;
			const matchSource = first(first(found.element, 'altChunkPr'), 'matchSrc');
			const adopted = adoptContent(chunk.model, chunk.media, model, {
				prefix,
				numId: () => budget.numId++,
				keepSource: onOffElement(matchSource) ?? false,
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
				...adopted,
			});
		} catch (error) {
			refused.add(error instanceof ChunkRefused ? error.reason : 'damaged');
		}
	}
	if (contents.length) {
		model.importedContent = contents;
		model.warnings.push(
			'Imported content (altChunk) is shown in place, read only, and saved as it was. Its headers, footers, notes and comments are not shown, and its layout can differ from Word.',
		);
	}
	for (const reason of refused)
		model.warnings.push(
			`Imported content (altChunk) that ${REASONS[reason]} is not shown; it is saved as it was.`,
		);
}
