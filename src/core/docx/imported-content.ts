// The content of `w:altChunk` parts as documents show it: read into blocks when the document
// loads (`alt-chunks/`), kept beside the model's own blocks so that saving never sees it, and put
// in place only in the copy of the model a layout, an export or a preview draws.
import { cellSourceBlocks } from './cell-blocks';
import { implicitNormalParagraphStyles, implicitNormalRunStyles } from './default-styles';
import type { Block, DocumentModel, Table, TableCell } from './model';
import type { ParagraphStyleDefinition } from './model-paragraph';
import type { NumberingCatalog } from './numbering-model';
import type { CharacterStyleDefinition } from './run-style-model';
import type { TableStyleDefinition } from './table-model';

/** One `w:altChunk` read for display. Read only: the element and its part are saved as they are. */
export interface ImportedContent {
	/** The package part the content came from. */
	partName: string;
	/** The block the chunk stands before, and the one it follows, in the body or its table cell. */
	before?: string;
	after?: string;
	/** How many blocks of the body come before it, for a chunk whose neighbours were deleted. */
	index: number;
	/** It stands in a table cell, so it goes when its neighbours do. */
	inCell?: true;
	blocks: Block[];
	/** The styles the content uses that the document does not define, under ids of their own. */
	paragraphStyles: Record<string, ParagraphStyleDefinition>;
	characterStyles: Record<string, CharacterStyleDefinition>;
	tableStyles: Record<string, TableStyleDefinition>;
	/** Its lists, under ids of their own. */
	numbering?: Pick<NumberingCatalog, 'abstractNums' | 'nums' | 'pictureBullets'>;
}

/** Where a chunk is shown: before or after `block`, or at the end of the body without one. */
export interface ImportedContentPlace {
	content: ImportedContent;
	block?: string;
	after?: true;
}

/** A body block's place in the source, from the id the loader gave it. */
const sourceIndex = (id: string): number => {
	const digits = /^[pt](\d{1,9})$/.exec(id)?.[1];
	return digits === undefined ? -1 : Number(digits);
};

/**
 * Where each chunk goes among the blocks a document has now: beside the block it stood next to,
 * else before the first body block that followed it. `ids` holds every block, `body` the body's.
 */
export function importedContentPlaces(
	contents: readonly ImportedContent[],
	ids: ReadonlySet<string>,
	body: readonly string[],
): ImportedContentPlace[] {
	return contents.flatMap((content): ImportedContentPlace[] => {
		if (content.before !== undefined && ids.has(content.before))
			return [{ content, block: content.before }];
		if (content.after !== undefined && ids.has(content.after))
			return [{ content, block: content.after, after: true }];
		if (content.inCell) return [];
		const next = body.find((id) => sourceIndex(id) >= content.index);
		return [next === undefined ? { content } : { content, block: next }];
	});
}

type Catalogs = Pick<
	DocumentModel,
	'paragraphStyles' | 'characterStyles' | 'tableStyles' | 'numberingCatalog'
>;
const merged = new WeakMap<readonly ImportedContent[], { host: Catalogs; catalogs: Catalogs }>();

/** The document's catalogs with the chunks' styles and lists. The same objects until one changes. */
function catalogsWith(model: DocumentModel, contents: readonly ImportedContent[]): Catalogs {
	const known = merged.get(contents);
	if (
		known &&
		known.host.paragraphStyles === model.paragraphStyles &&
		known.host.characterStyles === model.characterStyles &&
		known.host.tableStyles === model.tableStyles &&
		known.host.numberingCatalog === model.numberingCatalog
	)
		return known.catalogs;
	const catalogs: Catalogs = {};
	const empty = { docDefaults: {}, styles: {}, warnings: [] };
	const implicit = model.usesImplicitNormalStyle;
	const add = <T>(pick: (content: ImportedContent) => Record<string, T>): Record<string, T> =>
		Object.assign({}, ...contents.map(pick));
	const paragraphs = add((content) => content.paragraphStyles);
	if (Object.keys(paragraphs).length) {
		const own = model.paragraphStyles ?? (implicit ? implicitNormalParagraphStyles : empty);
		catalogs.paragraphStyles = { ...own, styles: { ...own.styles, ...paragraphs } };
	}
	const characters = add((content) => content.characterStyles);
	if (Object.keys(characters).length) {
		const own = model.characterStyles ?? (implicit ? implicitNormalRunStyles : empty);
		catalogs.characterStyles = { ...own, styles: { ...own.styles, ...characters } };
	}
	const tables = add((content) => content.tableStyles);
	if (Object.keys(tables).length) {
		const own = model.tableStyles ?? { styles: {}, warnings: [] };
		catalogs.tableStyles = { ...own, styles: { ...own.styles, ...tables } };
	}
	if (contents.some((content) => content.numbering)) {
		const own = model.numberingCatalog ?? { abstractNums: {}, nums: {}, warnings: [] };
		const bullets = {
			...own.pictureBullets,
			...add((content) => content.numbering?.pictureBullets ?? {}),
		};
		catalogs.numberingCatalog = {
			...own,
			abstractNums: {
				...own.abstractNums,
				...add((content) => content.numbering?.abstractNums ?? {}),
			},
			nums: { ...own.nums, ...add((content) => content.numbering?.nums ?? {}) },
			...(Object.keys(bullets).length ? { pictureBullets: bullets } : {}),
		};
	}
	const { paragraphStyles, characterStyles, tableStyles, numberingCatalog } = model;
	const host: Catalogs = {
		...(paragraphStyles && { paragraphStyles }),
		...(characterStyles && { characterStyles }),
		...(tableStyles && { tableStyles }),
		...(numberingCatalog && { numberingCatalog }),
	};
	merged.set(contents, { host, catalogs });
	return catalogs;
}

function collectIds(blocks: readonly Block[], cells: boolean, ids: Set<string>): Set<string> {
	for (const block of blocks) {
		ids.add(block.id);
		if (cells && block.type === 'table')
			for (const row of block.rows)
				for (const cell of row) collectIds(cellSourceBlocks(cell), true, ids);
	}
	return ids;
}

/**
 * `model` with the content of its `w:altChunk` parts in place, for drawing only: never save it.
 * The model itself when it has none.
 */
export function withImportedContent(model: DocumentModel): DocumentModel {
	const { importedContent: contents, ...host } = model;
	if (!contents) return model;
	if (!contents.length) return host;
	const before = new Map<string, Block[]>();
	const after = new Map<string, Block[]>();
	const end: Block[] = [];
	const cells = contents.some((content) => content.inCell);
	const ids = collectIds(model.blocks, cells, new Set());
	const body = model.blocks.map((block) => block.id);
	for (const place of importedContentPlaces(contents, ids, body)) {
		if (place.block === undefined) {
			for (const block of place.content.blocks) end.push(block);
			continue;
		}
		const side = place.after ? after : before;
		side.set(place.block, [...(side.get(place.block) ?? []), ...place.content.blocks]);
	}
	const inCell = (cell: TableCell): TableCell => {
		const source = cellSourceBlocks(cell);
		const next = insert(source);
		if (next === source) return cell;
		return {
			...cell,
			paragraphs: next.filter((block) => block.type === 'paragraph'),
			...(cell.sourceBlocks || next.some((block) => block.type === 'table')
				? { sourceBlocks: next }
				: {}),
		};
	};
	const inTable = (table: Table): Table => {
		let changed = false;
		const rows = table.rows.map((row) =>
			row.map((cell) => {
				const next = inCell(cell);
				changed ||= next !== cell;
				return next;
			}),
		);
		return changed ? { ...table, rows } : table;
	};
	function insert(list: Block[]): Block[] {
		let changed = false;
		const result: Block[] = [];
		for (const block of list) {
			const first = before.get(block.id);
			const last = after.get(block.id);
			const own = cells && block.type === 'table' ? inTable(block) : block;
			changed ||= Boolean(first ?? last) || own !== block;
			for (const item of first ?? []) result.push(item);
			result.push(own);
			for (const item of last ?? []) result.push(item);
		}
		return changed ? result : list;
	}
	const blocks = insert(model.blocks);
	return {
		...host,
		...catalogsWith(model, contents),
		blocks: end.length ? [...blocks, ...end] : blocks,
	};
}
