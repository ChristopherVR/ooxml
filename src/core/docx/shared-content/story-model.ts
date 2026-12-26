// The blocks of a note, header or footer as what people share of them one by one: each paragraph with
// its properties, and its text as pieces that say how they are formatted. The same blocks always
// give the same parts in the same order, whoever takes them apart.
import { isBlock } from '../ui/block-structure';
import { parseJson } from '../ui/parse-json';
import type { Block, Paragraph } from '../model';

type Fields = Record<string, unknown>;
/** Values as JSON by name, in the order of the names. */
export type Values = Readonly<Record<string, string>>;

/** Text formatted in one way, or something that is one piece: a picture, a field, a break. */
export type Piece = { text: string; format: Values } | { object: string };
export interface StoryParagraph {
	kind: 'paragraph';
	id: string;
	values: Values;
	pieces: readonly Piece[];
}
/** A table with the paragraphs of its cells beside it: `values.table` says where each belongs. */
export interface StoryTable {
	kind: 'table';
	id: string;
	values: Values;
	paragraphs: readonly StoryParagraph[];
}
export type StoryPart = StoryParagraph | StoryTable;

/** What a run is one piece with: it says something of all of its text, or is no text. */
const WHOLE =
	/^(image|equation|ruby|break(Clear)?|note(Reference|Mark|Separator)|field(InstanceId|Flags|Char|Code)?|formField|symbols?|positionalTab|literalSoftHyphens|bidiControls)$/;

const isObject = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !Array.isArray(value);
export const byName = ([a]: [string, unknown], [b]: [string, unknown]) =>
	a < b ? -1 : a > b ? 1 : 0;

/** The JSON of `value` with the names in every object in order. */
export function stableJson(value: unknown): string {
	return JSON.stringify(value, (_key, item: unknown) =>
		isObject(item) ? Object.fromEntries(Object.entries(item).sort(byName)) : item,
	);
}

/** `fields` as JSON texts, without those that have no value. */
function valuesOf(fields: object, without: readonly string[]): Values {
	const values: Record<string, string> = {};
	for (const [name, value] of Object.entries(fields).sort(byName))
		if (value !== undefined && !without.includes(name)) values[name] = stableJson(value);
	return values;
}

const sameValues = (a: Values, b: Values): boolean => JSON.stringify(a) === JSON.stringify(b);

/** `pieces` with neighbours of one format as one, and without text that is none. */
export function joined(pieces: readonly Piece[]): Piece[] {
	const result: Piece[] = [];
	for (const piece of pieces) {
		const last = result.at(-1);
		if ('object' in piece) result.push(piece);
		else if (last && 'text' in last && sameValues(last.format, piece.format))
			result[result.length - 1] = { ...last, text: last.text + piece.text };
		else if (piece.text) result.push(piece);
	}
	return result;
}

function takeParagraph(paragraph: Paragraph): StoryParagraph {
	const pieces = paragraph.runs.map((run): Piece => {
		const format = valuesOf(run, ['text']);
		const names = Object.keys(format);
		// An empty run with a format is what is typed next in it.
		return names.some((name) => WHOLE.test(name)) || (!run.text && names.length)
			? { object: stableJson(run) }
			: { text: run.text, format };
	});
	return {
		kind: 'paragraph',
		id: paragraph.id ?? '',
		values: valuesOf(paragraph, ['type', 'id', 'runs']),
		pieces: joined(pieces),
	};
}

/** Where a cell of a shared table has one of the paragraphs beside it. */
const PLACE = '$paragraph';

/** `list` with `read` applied to each object in it. */
const mapped = (list: unknown, read: (item: Fields) => unknown): unknown =>
	Array.isArray(list) ? list.map((item: unknown) => (isObject(item) ? read(item) : item)) : list;

/** `value` with `read` applied to each paragraph in the cells of its tables. */
function mapCells(value: Fields, read: (paragraph: Fields) => unknown): Fields {
	const blocks = (list: unknown) =>
		mapped(list, (block) => (block.type === 'table' ? mapCells(block, read) : read(block)));
	const rows = Array.isArray(value.rows) ? (value.rows as unknown[]) : [];
	return {
		...value,
		rows: rows.map((row) =>
			mapped(row, (cell) => ({
				...cell,
				paragraphs: blocks(cell.paragraphs),
				...(cell.sourceBlocks !== undefined && { sourceBlocks: blocks(cell.sourceBlocks) }),
			})),
		),
	};
}

function takeTable(table: Block): StoryTable {
	const found = new Map<string, { json: string; paragraph: StoryParagraph }>();
	let apart = true;
	const places = mapCells(table as unknown as Fields, (fields) => {
		const paragraph = fields as unknown as Paragraph;
		const json = stableJson(paragraph);
		const known = found.get(paragraph.id);
		// A cell can hold its paragraphs twice, alone and among its tables: that is one paragraph.
		if (!paragraph.id || (known && known.json !== json)) apart = false;
		else if (!known) found.set(paragraph.id, { json, paragraph: takeParagraph(paragraph) });
		return { [PLACE]: paragraph.id };
	});
	return {
		kind: 'table',
		id: table.id ?? '',
		values: { table: stableJson(apart ? places : table) },
		paragraphs: apart ? [...found.values()].map(({ paragraph }) => paragraph) : [],
	};
}

export const takeStory = (blocks: readonly Block[]): StoryPart[] =>
	blocks.map((block) => (block.type === 'table' ? takeTable(block) : takeParagraph(block)));

const fieldsOf = (values: Values): Fields =>
	Object.fromEntries(
		Object.entries(values)
			.map(([name, text]) => [name, parseJson(text)] as const)
			.filter(([, value]) => value !== undefined),
	);

function paragraphOf({ id, values, pieces }: StoryParagraph): Paragraph {
	const runs = pieces.flatMap((piece): unknown[] => {
		if ('text' in piece) return [{ ...fieldsOf(piece.format), text: piece.text }];
		const object = parseJson(piece.object);
		return isObject(object) ? [{ text: '', ...object }] : [];
	});
	return { ...fieldsOf(values), type: 'paragraph', id, runs } as Paragraph;
}

function tableOf({ id, values, paragraphs }: StoryTable): Block | undefined {
	const table = parseJson(values.table);
	if (!isObject(table)) return undefined;
	const known = new Map(paragraphs.map((paragraph) => [paragraph.id, paragraphOf(paragraph)]));
	const placed = new Set<string>();
	const result = mapCells(table, (value) => {
		const place = value[PLACE];
		if (typeof place !== 'string') return value;
		placed.add(place);
		return known.get(place) ?? { type: 'paragraph', id: place, runs: [] };
	});
	// The rows of two people at once are not both in `table`: the text of the other's stays, in the
	// last cell.
	const rest = [...known.values()].filter(({ id, runs }) => !placed.has(id) && runs.length);
	const row = (result.rows as unknown[]).at(-1);
	const last: unknown = Array.isArray(row) ? row.at(-1) : undefined;
	if (rest.length && isObject(last))
		for (const name of ['paragraphs', 'sourceBlocks'])
			if (Array.isArray(last[name])) last[name] = [...(last[name] as unknown[]), ...rest];
	return { ...result, type: 'table', id } as unknown as Block;
}

export const isStory = (blocks: unknown): blocks is Block[] =>
	Array.isArray(blocks) && blocks.every((block) => isBlock(block));

export const storyBlocks = (story: readonly StoryPart[]): Block[] =>
	story.flatMap((part) => (part.kind === 'table' ? (tableOf(part) ?? []) : [paragraphOf(part)]));

export const sameStory = (a: readonly StoryPart[], b: readonly StoryPart[]): boolean =>
	stableJson(a) === stableJson(b);
