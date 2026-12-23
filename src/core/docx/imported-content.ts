// The content of `w:altChunk` parts as documents show it: read into blocks when the document
// loads (`alt-chunks/`), kept beside the model's own blocks so that saving never sees it, and put
// in place only in the copy of the model a layout, an export or a preview draws.
import { cellSourceBlocks } from './cell-blocks';
import { implicitNormalParagraphStyles, implicitNormalRunStyles } from './default-styles';
import type { TextBoxContent } from './inline-model';
import type { Block, Comment, DocumentModel, Note, Paragraph, Table, TableCell } from './model';
import type { ParagraphStyleDefinition } from './model-paragraph';
import type { NumberingCatalog } from './numbering-model';
import type { CharacterStyleDefinition } from './run-style-model';
import type { HeaderFooterSlots } from './section-model';
import type { ShapeSpec } from './shape-model';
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
	/** How many blocks its header, footer or note was read with. */
	siblings?: number;
	/** It stands in a table cell or a text box, so it goes when its neighbours do. */
	inCell?: true;
	inBox?: true;
	/** The header or footer part (`word/header1.xml`) or the note (`footnote:3`) it stands in. */
	story?: string;
	blocks: Block[];
	/** The notes its text refers to, under ids of their own. */
	footnotes?: Note[];
	endnotes?: Note[];
	/** The comments on its text, under ids of their own. */
	comments?: Comment[];
	/** The styles the content uses that the document does not define, under ids of their own. */
	paragraphStyles: Record<string, ParagraphStyleDefinition>;
	characterStyles: Record<string, CharacterStyleDefinition>;
	tableStyles: Record<string, TableStyleDefinition>;
	/** Its lists, under ids of their own. */
	numbering?: Pick<NumberingCatalog, 'abstractNums' | 'nums' | 'pictureBullets'>;
}

/** Whether `name` (of a block, style, note or picture part) is one a chunk got for display only. */
export const isImportedName = (name: string): boolean => /^altChunk\d+-/.test(name);

/** Where a chunk is shown: before or after `block`, or at the end of the body without one. */
export interface ImportedContentPlace {
	content: ImportedContent;
	block?: string;
	after?: true;
}

/** What the ids of a note's blocks start with, before the note's own id. */
const NOTE_PREFIX = { footnote: 'fn', endnote: 'en' } as const;

/** A body block's place in the source, from the id the loader gave it. */
const sourceIndex = (id: string): number => {
	const digits = /^[pt](\d{1,9})$/.exec(id)?.[1];
	return digits === undefined ? -1 : Number(digits);
};

/**
 * Where saving leaves a chunk of a header, footer or note among `blocks` once the blocks beside it
 * are gone (`write-slots.ts`): as many blocks take the places of the old ones, else the new ones
 * go where the first removed block was, before the chunk that followed it.
 */
function looseIndex(content: ImportedContent, blocks: readonly Block[]): number {
	if (!content.index || content.siblings === blocks.length)
		return Math.min(content.index, blocks.length);
	const [kind, note] = content.story!.split(':');
	const prefix =
		note === undefined
			? `${content.story!.replace(/[^a-z0-9]+/gi, '')}-`
			: `${NOTE_PREFIX[kind as keyof typeof NOTE_PREFIX]}${note}-`;
	const next = blocks.findIndex(
		({ id }) => id.startsWith(prefix) && sourceIndex(id.slice(prefix.length)) >= content.index,
	);
	return next < 0 ? blocks.length : next;
}

/**
 * Where each chunk goes among the blocks a document has now: beside the block it stood next to,
 * else before the first body block that followed it. Outside the body it has no place here when
 * its neighbours are gone. `ids` holds every block, `body` the body's.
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
		if (content.inCell || content.inBox || content.story) return [];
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

/** Which nested stories a walk goes into: only those that can hold a chunk. */
interface Depth {
	cells: boolean;
	boxes: boolean;
}

type BoxHolder = { textBoxContent?: TextBoxContent; shape?: ShapeSpec };

function collectIds(blocks: readonly Block[], depth: Depth, ids: Set<string>): Set<string> {
	const visitBox = ({ textBoxContent, shape }: BoxHolder): void => {
		if (textBoxContent) collectIds(textBoxContent.blocks, depth, ids);
		for (const child of shape?.groupChildren ?? []) if (child.shape) visitBox(child);
	};
	for (const block of blocks) {
		ids.add(block.id);
		if (block.type === 'table') {
			if (depth.cells)
				for (const row of block.rows)
					for (const cell of row) collectIds(cellSourceBlocks(cell), depth, ids);
		} else if (depth.boxes) for (const run of block.runs) if (run.image) visitBox(run.image);
	}
	return ids;
}

/** The blocks to put before and after each block, by its id. */
interface Insertions {
	before: Map<string, Block[]>;
	after: Map<string, Block[]>;
}

/** `list` with the insertions made, in its cells and text boxes too. The same list without any. */
function insertInto(list: Block[], insertions: Insertions, depth: Depth): Block[] {
	const inner = (blocks: Block[]) => insertInto(blocks, insertions, depth);
	const inCell = (cell: TableCell): TableCell => {
		const source = cellSourceBlocks(cell);
		const next = inner(source);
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
		const rows = table.rows.map((row) => mapSame(row, inCell));
		return rows.some((row, index) => row !== table.rows[index]) ? { ...table, rows } : table;
	};
	const inBox = <T extends BoxHolder>(holder: T): T => {
		const { textBoxContent: content, shape } = holder;
		const blocks = content && inner(content.blocks);
		const children = shape?.groupChildren;
		const members = children && mapSame(children, (child) => (child.shape ? inBox(child) : child));
		if (blocks === content?.blocks && members === children) return holder;
		return {
			...holder,
			...(content && blocks && { textBoxContent: { ...content, blocks } }),
			...(shape && members && { shape: { ...shape, groupChildren: members } }),
		};
	};
	const inParagraph = (paragraph: Paragraph): Paragraph => {
		const runs = mapSame(paragraph.runs, (run) => {
			const image = run.image && inBox(run.image);
			return image === run.image || !image ? run : { ...run, image };
		});
		return runs === paragraph.runs ? paragraph : { ...paragraph, runs };
	};
	let changed = false;
	const result: Block[] = [];
	for (const block of list) {
		const first = insertions.before.get(block.id);
		const last = insertions.after.get(block.id);
		let own: Block = block;
		if (block.type === 'table') own = depth.cells ? inTable(block) : block;
		else if (depth.boxes) own = inParagraph(block);
		changed ||= Boolean(first ?? last) || own !== block;
		for (const item of first ?? []) result.push(item);
		result.push(own);
		for (const item of last ?? []) result.push(item);
	}
	return changed ? result : list;
}

/** `items` mapped, or `items` itself when nothing changed. */
function mapSame<T>(items: T[], map: (item: T) => T): T[] {
	const next = items.map(map);
	return next.some((item, index) => item !== items[index]) ? next : items;
}

/** The chunks as they stand now: those of a note that Convert Notes moved go with it. */
function withMovedNotes(
	contents: readonly ImportedContent[],
	model: DocumentModel,
	ids: ReadonlySet<string>,
): readonly ImportedContent[] {
	const moved = new Map<string, { story: string; from: string; to: string }>();
	for (const kind of ['footnote', 'endnote'] as const)
		for (const { id, movedFrom } of model[`${kind}s`] ?? [])
			if (movedFrom)
				moved.set(`${movedFrom.kind}:${movedFrom.id}`, {
					story: `${kind}:${id}`,
					from: `${NOTE_PREFIX[movedFrom.kind]}${movedFrom.id}-`,
					to: `${NOTE_PREFIX[kind]}${movedFrom.as}-`,
				});
	if (!moved.size) return contents;
	return contents.map((content) => {
		const place = content.story === undefined ? undefined : moved.get(content.story);
		if (!place) return content;
		// Paragraphs took ids of the new note; tables kept theirs.
		const now = (id: string) =>
			!ids.has(id) && id.startsWith(place.from) ? place.to + id.slice(place.from.length) : id;
		return {
			...content,
			story: place.story,
			...(content.before !== undefined && { before: now(content.before) }),
			...(content.after !== undefined && { after: now(content.after) }),
		};
	});
}

/**
 * `model` with the content of its `w:altChunk` parts in place, for drawing only: never save it.
 * The model itself when it has none.
 */
export function withImportedContent(model: DocumentModel): DocumentModel {
	const { importedContent: read, ...host } = model;
	if (!read) return model;
	if (!read.length) return host;
	const depth: Depth = {
		cells: read.some((content) => content.inCell),
		boxes: read.some((content) => content.inBox),
	};
	const stories = read.some((content) => content.story !== undefined);
	const { sections, footnotes = [], endnotes = [] } = model;
	const ids = collectIds(model.blocks, depth, new Set());
	if (stories) {
		for (const { headers, footers } of sections ?? [])
			for (const slots of [headers, footers])
				for (const slot of [slots?.default, slots?.first, slots?.even])
					if (slot) collectIds(slot.blocks, depth, ids);
		for (const note of [...footnotes, ...endnotes]) collectIds(note.blocks, depth, ids);
	}
	const contents = stories ? withMovedNotes(read, model, ids) : read;
	const insertions: Insertions = { before: new Map(), after: new Map() };
	const end: Block[] = [];
	/**
	 * The chunks of headers, footers and notes that stood beside none of the blocks there now.
	 */
	const loose = new Map<string, ImportedContent[]>();
	const body = model.blocks.map((block) => block.id);
	for (const place of importedContentPlaces(contents, ids, body)) {
		if (place.block === undefined) {
			for (const block of place.content.blocks) end.push(block);
			continue;
		}
		const side = place.after ? insertions.after : insertions.before;
		side.set(place.block, [...(side.get(place.block) ?? []), ...place.content.blocks]);
	}
	for (const content of contents) {
		const { story, before, after, inCell, inBox } = content;
		if (story === undefined || inCell || inBox) continue;
		if ([before, after].some((id) => id !== undefined && ids.has(id))) continue;
		loose.set(story, [...(loose.get(story) ?? []), content]);
	}
	/** One result for each list, since sections share their headers and footers. */
	const done = new Map<Block[], Block[]>();
	const inStory = (blocks: Block[], story: string | undefined): Block[] => {
		let next = done.get(blocks);
		if (!next) {
			const chunks = story === undefined ? undefined : loose.get(story);
			if (chunks) {
				next = [];
				let from = 0;
				for (const chunk of chunks) {
					const to = Math.max(from, looseIndex(chunk, blocks));
					next = next.concat(insertInto(blocks.slice(from, to), insertions, depth), chunk.blocks);
					from = to;
				}
				next = next.concat(insertInto(blocks.slice(from), insertions, depth));
			} else next = insertInto(blocks, insertions, depth);
			done.set(blocks, next);
		}
		return next;
	};
	const inSlots = (slots: HeaderFooterSlots): HeaderFooterSlots =>
		Object.fromEntries(
			Object.entries(slots).map(([slot, content]) => [
				slot,
				{ ...content, blocks: inStory(content.blocks, content.partName) },
			]),
		);
	const inNotes = (kind: string, own: Note[]): Note[] =>
		stories
			? own.map((note) => ({ ...note, blocks: inStory(note.blocks, `${kind}:${note.id}`) }))
			: own;
	const allFootnotes = [
		...inNotes('footnote', footnotes),
		...contents.flatMap((content) => content.footnotes ?? []),
	];
	const allEndnotes = [
		...inNotes('endnote', endnotes),
		...contents.flatMap((content) => content.endnotes ?? []),
	];
	const imported = contents.flatMap((content) => content.comments ?? []);
	const blocks = insertInto(model.blocks, insertions, depth);
	return {
		...host,
		...catalogsWith(model, read),
		...(stories &&
			sections && {
				sections: sections.map((section) => ({
					...section,
					...(section.headers && { headers: inSlots(section.headers) }),
					...(section.footers && { footers: inSlots(section.footers) }),
				})),
			}),
		...(allFootnotes.length && { footnotes: allFootnotes }),
		...(allEndnotes.length && { endnotes: allEndnotes }),
		...(imported.length && { comments: [...(model.comments ?? []), ...imported] }),
		blocks: end.length ? [...blocks, ...end] : blocks,
	};
}
