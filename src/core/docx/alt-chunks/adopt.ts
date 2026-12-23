// Gives the content of a `w:altChunk` names of its own, so it can be drawn inside another
// document: its block, field, style and list ids and its picture parts cannot meet the document's.
import type { ImportedContent } from '../imported-content';
import type { Block, DocumentModel, Note, Paragraph, ParagraphFormatting, TextRun } from '../model';
import type { NumberingCatalog, NumberingLevelDefinition } from '../numbering-model';
import type { RunFormatting } from '../run-style-model';
import { defaultStyleId } from '../style-inheritance';
import { twips } from '../units';

export type AdoptedContent = Omit<
	ImportedContent,
	'partName' | 'before' | 'after' | 'index' | 'inCell' | 'inBox' | 'story' | 'siblings'
>;

export interface AdoptOptions {
	/** Goes before every id and part name of the chunk. */
	prefix: string;
	/** A list id nothing in the document uses. */
	numId(): number;
	/** `w:altChunkPr/w:matchSrc`: the source's own styles, also where the document has the same. */
	keepSource: boolean;
	/**
	 * Its footnotes, endnotes and comments come with it. Without, neither do the marks that refer to
	 * them.
	 */
	notes: boolean;
}

/** What Word gives a paragraph or a run when a package sets no document defaults (ISO 29500-1). */
const PARAGRAPH_DEFAULTS: ParagraphFormatting = {
	spacingBeforeTwips: twips(0),
	spacingAfterTwips: twips(0),
	lineSpacingTwips: twips(240),
	lineSpacingRule: 'auto',
};
const RUN_DEFAULTS: RunFormatting = { fontSize: 10, fontFamily: 'Times New Roman' };

/** Paragraph and table members that mark places of the source file: they mean nothing here. */
const BLOCK_MARKS = new Set([
	'bookmarks',
	'bookmarkAnchors',
	'permissions',
	'contentControl',
	'outerContentControls',
]);
const RUN_MARKS = new Set(['contentControl', 'outerContentControls']);

type Plain = Record<string, unknown>;
/** Model data that is copied; maps, dates and engine objects are shared. */
export const isPlain = (value: object): value is Plain => {
	const prototype: unknown = Object.getPrototypeOf(value);
	return prototype === Object.prototype || prototype === null;
};

/** `styles` under their new ids, for those the document does not define itself. */
function adoptStyles<
	T extends {
		id: string;
		basedOn?: string;
		isDefault?: boolean;
		next?: string;
		linkedStyle?: string;
	},
>(
	styles: Readonly<Record<string, T>> | undefined,
	styleId: (id: string) => string,
	change: (style: T) => T,
): Record<string, T> {
	const adopted: Record<string, T> = {};
	for (const [id, style] of Object.entries(styles ?? {})) {
		const own = styleId(id);
		if (own === id) continue;
		const { isDefault: _default, next: _next, linkedStyle: _linked, ...rest } = style;
		adopted[own] = change({
			...(rest as unknown as T),
			id: own,
			...(style.basedOn !== undefined && { basedOn: styleId(style.basedOn) }),
		});
	}
	return adopted;
}

/** The content of `source`, a chunk read as a document of its own, for showing inside `host`. */
export function adoptContent(
	source: DocumentModel,
	media: ReadonlyMap<string, unknown>,
	host: DocumentModel,
	{ prefix, numId, keepSource, notes }: AdoptOptions,
): AdoptedContent {
	const catalogs = (model: DocumentModel) => [
		model.paragraphStyles?.styles,
		model.characterStyles?.styles,
		model.tableStyles?.styles,
	];
	const has = (model: DocumentModel, id: string) =>
		catalogs(model).some((styles) => styles && Object.hasOwn(styles, id));
	const styleId = (id: string): string =>
		has(source, id) && (keepSource || !has(host, id)) ? prefix + id : id;

	const numbering = source.numberingCatalog;
	const numIds = new Map<number, number>();
	for (const id of Object.keys(numbering?.nums ?? {})) numIds.set(Number(id), numId());
	const list = <T extends { numId: number }>(value: T | undefined): T | undefined => {
		if (!value || value.numId === 0) return value;
		const id = numIds.get(value.numId);
		return id === undefined ? undefined : { ...value, numId: id };
	};

	const defaultStyle = source.paragraphStyles && defaultStyleId(source.paragraphStyles.styles);
	/** The paragraph style that stands for the source's defaults, when they are kept. */
	const rootStyle = keepSource
		? defaultStyle === undefined
			? `${prefix}Default`
			: styleId(defaultStyle)
		: undefined;
	const paragraphStyle = (id: string | undefined): string | undefined =>
		id !== undefined && source.paragraphStyles && Object.hasOwn(source.paragraphStyles.styles, id)
			? styleId(id)
			: rootStyle;

	const idsOf = (own: readonly Note[] | undefined) =>
		new Set(notes ? own?.map((note) => note.id) : []);
	const noteIds = { footnote: idsOf(source.footnotes), endnote: idsOf(source.endnotes) };
	const comments = new Map(
		(notes ? (source.comments ?? []) : []).map((comment) => [comment.id, prefix + comment.id]),
	);
	/** Set while the text of a note is copied: only there does its own mark mean anything. */
	let inNote = false;
	/** A copy of model data with the names of the chunk replaced. Shared objects stay shared. */
	const copies = new Map<object, unknown>();
	const copy = (value: unknown, inParts = false): unknown => {
		if (typeof value === 'string') return inParts && media.has(value) ? prefix + value : value;
		if (typeof value !== 'object' || value === null) return value;
		const known = copies.get(value);
		if (known) return known;
		if (Array.isArray(value)) {
			const items: unknown[] = [];
			copies.set(value, items);
			for (const item of value) items.push(copy(item, inParts));
			return items;
		}
		// Maps, dates and engine objects are read only: they are shared with the source.
		if (!isPlain(value)) return value;
		const result: Plain = {};
		copies.set(value, result);
		const paragraph = value.type === 'paragraph' && Array.isArray(value.runs);
		const block = paragraph || (value.type === 'table' && Array.isArray(value.rows));
		for (const [key, item] of Object.entries(value)) {
			if (block && BLOCK_MARKS.has(key)) continue;
			if (paragraph && key === 'runs') result.runs = (item as TextRun[]).flatMap(run);
			else if (key !== '__proto__')
				result[key] = copy(
					item,
					inParts || key === 'partName' || key === 'svgPartName' || key === 'pictureParts',
				);
		}
		if (block) result.id = prefix + String(value.id);
		if (paragraph) {
			const own = value as unknown as Paragraph;
			const style = paragraphStyle(own.style);
			if (style !== undefined) result.style = style;
			else delete result.style;
			if (!(result.runs as unknown[]).length) result.runs = [{ text: '' }];
			const numbered = list(own.numbering);
			if (numbered) result.numbering = numbered;
			else delete result.numbering;
		} else if (block && typeof value.style === 'string') result.style = styleId(value.style);
		return result;
	};
	const run = (value: TextRun): TextRun[] => {
		const reference = value.noteReference;
		if (reference ? !noteIds[reference.kind].has(reference.id) : value.noteMark && !inNote)
			return [];
		const next = copy(value) as TextRun;
		if (reference) next.noteReference = { ...reference, id: prefix + reference.id };
		for (const key of RUN_MARKS) delete (next as unknown as Plain)[key];
		const commentIds = value.commentIds?.flatMap((id) => comments.get(id) ?? []);
		if (commentIds?.length) next.commentIds = commentIds;
		else delete next.commentIds;
		if (value.style !== undefined) {
			if (has(source, value.style)) next.style = styleId(value.style);
			else delete next.style;
		}
		if (value.fieldInstanceId !== undefined) next.fieldInstanceId = prefix + value.fieldInstanceId;
		// A link to a place in the source would lead to a place of the same name in the document.
		if (value.link && value.link.href === undefined) delete next.link;
		return [next];
	};

	const paragraphDefaults = { ...PARAGRAPH_DEFAULTS, ...source.paragraphStyles?.docDefaults };
	const runDefaults = { ...RUN_DEFAULTS, ...source.characterStyles?.docDefaults };
	const paragraphStyles = adoptStyles(source.paragraphStyles?.styles, styleId, (style) => {
		const { numbering: own, ...rest } = style;
		const numbered = list(own);
		return {
			...rest,
			formatting:
				keepSource && rest.basedOn === undefined
					? { ...paragraphDefaults, ...rest.formatting }
					: rest.formatting,
			...(numbered && { numbering: numbered }),
		};
	});
	const characterStyles = adoptStyles(source.characterStyles?.styles, styleId, (style) =>
		keepSource && style.type === 'paragraph' && style.basedOn === undefined
			? { ...style, formatting: { ...runDefaults, ...style.formatting } }
			: style,
	);
	if (rootStyle !== undefined && defaultStyle === undefined) {
		paragraphStyles[rootStyle] = { id: rootStyle, formatting: paragraphDefaults };
		characterStyles[rootStyle] = { id: rootStyle, type: 'paragraph', formatting: runDefaults };
	}
	const blocks = copy(source.blocks) as Block[];
	// A note cannot refer to another.
	noteIds.footnote.clear();
	noteIds.endnote.clear();
	inNote = true;
	const adoptNotes = (own: readonly Note[] | undefined): Note[] =>
		(notes ? (own ?? []) : []).map((note) => ({
			id: prefix + note.id,
			blocks: copy(note.blocks) as Block[],
		}));
	const footnotes = adoptNotes(source.footnotes);
	const endnotes = adoptNotes(source.endnotes);
	return {
		blocks,
		...(footnotes.length && { footnotes }),
		...(endnotes.length && { endnotes }),
		...(comments.size && {
			comments: source.comments!.map(({ parentId, ...comment }) => {
				const parent = parentId === undefined ? undefined : comments.get(parentId);
				return {
					...comment,
					id: prefix + comment.id,
					...(parent !== undefined && { parentId: parent }),
				};
			}),
		}),
		paragraphStyles,
		characterStyles,
		tableStyles: adoptStyles(source.tableStyles?.styles, styleId, (style) => style),
		...(numbering && numIds.size
			? { numbering: adoptNumbering(numbering, prefix, numIds, paragraphStyle) }
			: {}),
	};
}

function adoptNumbering(
	{ abstractNums, nums, pictureBullets }: NumberingCatalog,
	prefix: string,
	numIds: ReadonlyMap<number, number>,
	styleId: (id: string | undefined) => string | undefined,
): NonNullable<ImportedContent['numbering']> {
	const level = (own: NumberingLevelDefinition): NumberingLevelDefinition => {
		const { paragraphStyleId, pictureBulletId, ...rest } = own;
		const style = paragraphStyleId === undefined ? undefined : styleId(paragraphStyleId);
		return {
			...rest,
			...(style !== undefined && { paragraphStyleId: style }),
			...(pictureBulletId !== undefined && { pictureBulletId: prefix + pictureBulletId }),
		};
	};
	const adopted: NonNullable<ImportedContent['numbering']> = { abstractNums: {}, nums: {} };
	for (const [id, abstract] of Object.entries(abstractNums)) {
		const { numStyleLink: _link, styleLink: _style, linkedNumId, ...rest } = abstract;
		const linked = linkedNumId === undefined ? undefined : numIds.get(Number(linkedNumId));
		adopted.abstractNums[prefix + id] = {
			...rest,
			id: prefix + id,
			levels: Object.fromEntries(
				Object.entries(abstract.levels).map(([index, own]) => [index, level(own)]),
			),
			...(linked !== undefined && { linkedNumId: String(linked) }),
		};
	}
	for (const [id, num] of Object.entries(nums)) {
		const next = String(numIds.get(Number(id)));
		adopted.nums[next] = {
			...num,
			id: next,
			abstractNumId: prefix + num.abstractNumId,
			...(num.levelOverrides && {
				levelOverrides: Object.fromEntries(
					Object.entries(num.levelOverrides).map(([index, own]) => [
						index,
						{ ...own, ...(own.lvl && { lvl: level(own.lvl) }) },
					]),
				),
			}),
		};
	}
	if (pictureBullets)
		adopted.pictureBullets = Object.fromEntries(
			Object.entries(pictureBullets).map(([id, picture]) => [
				prefix + id,
				{ ...picture, id: prefix + id, partName: prefix + picture.partName },
			]),
		);
	return adopted;
}
