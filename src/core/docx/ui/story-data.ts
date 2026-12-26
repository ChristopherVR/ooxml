// The blocks of notes, headers and footers as they come from an attribute that a co-author's editor
// can write anything into. A field that does not hold what it may is left out: it would make
// drawing the text, or every later save, fail. What a save refuses is found with its own rules, so
// that nothing it would write is left out.
import type { Block, Paragraph, Table, TableCell, TextRun } from '../model';
import { each, isObject, object, oneOf, text, when, xml, type Reader } from '../data-readers';
import type { ContentControl } from '../content-control-model';
import type { TableRowProperties } from '../table-model';
import { parseRuby } from '../ruby';
import { isPercentageShading } from '../percentage-shading';
import { checkedTextEffects, lengthOf } from '../text-effect-data';
import {
	Checker,
	isUnsignedInteger,
	isXsdDateTime,
	type ValidationIssue,
} from '../validate-issues';
import { validateParagraph, validateRun } from '../validate-paragraph';
import { validateCell, validateRow, validateTable } from '../validate-structure';
import { parseXml } from '../xml';
import { isBlock } from './block-structure';
import { controlFromValue } from './content-control-spans';
import { RUN_FIELDS } from './run-properties-data';
import { drawingFields, markup, part } from './shape-data';
import { CELL_VALUES, ROW_VALUES, TABLE_VALUES, writtenProperties } from './table-data-readers';

/** How often a value was left out, for an editor to say so after a co-author's change. */
export const leftOut = { count: 0 };

const MAX_KNOWN = 500;

/** `read`, remembering the texts it took: the same ones are read again after every edit. */
function remembered(read: Reader): Reader {
	const known = new Set<unknown>();
	return (value) => {
		if (known.has(value)) return value;
		if (read(value) === undefined) return undefined;
		if (known.size >= MAX_KNOWN) known.clear();
		known.add(value);
		return value;
	};
}

const propertiesXml = remembered(xml('rPr'));
const [math, displayMath] = [remembered(xml('oMath')), remembered(xml('oMathPara'))];

const isPicture = (value: unknown) => {
	const { relId, partName, contentType, widthPx, heightPx } = (value ?? {}) as Record<
		string,
		unknown
	>;
	return (
		[relId, partName, contentType].every((item) => typeof item === 'string') &&
		// A picture without its size would be written with one that is no number.
		[widthPx, heightPx].every((size) => Number.isFinite(size) && Number(size) >= 0)
	);
};

const FIELDS: Readonly<Record<string, Reader>> = {
	...RUN_FIELDS,
	sourceRunPropertiesXml: propertiesXml,
	restoredRunPropertiesXml: propertiesXml,
	equation: when((value) => {
		const omml = (value as { omml?: unknown } | null)?.omml;
		return (math(omml) ?? displayMath(omml)) !== undefined;
	}),
	break: oneOf('page', 'column'),
	fieldChar: oneOf('begin', 'separate', 'end'),
	fieldCode: text(1024 * 1024),
	noteReference: object(
		{ kind: oneOf('footnote', 'endnote'), id: text(255), customMark: text(255) },
		['kind', 'id'],
	),
};

/** The guide its source XML describes: the writer refuses one that says something else. */
function guideOf(value: TextRun['ruby']): TextRun['ruby'] {
	try {
		return parseRuby(parseXml(value!.sourceXml).documentElement);
	} catch {
		return undefined;
	}
}

const every = (test: (item: unknown) => unknown) =>
	when((value) => Array.isArray(value) && value.every((item) => test(item)));
/** A list without the items that are not what it holds. */
const only =
	(test: (item: unknown) => boolean): Reader =>
	(value) =>
		Array.isArray(value) ? value.filter(test) : undefined;
const structure = when(isObject);

const paragraphXml = remembered(xml('pPr'));
const parses = remembered(markup);
/** The date of a tracked change, and its snapshots, which rejecting it puts back. */
const SNAPSHOTS: Readonly<Record<string, Reader>> = {
	date: when(isXsdDateTime),
	previousRunPropertiesXml: propertiesXml,
	previousParagraphPropertiesXml: paragraphXml,
	previousPropertiesXml: parses,
	previousProperties: (value) => (isObject(value) ? checkedPrevious(value) : undefined),
};
/** The snapshot that the writer refuses a formatting change without. */
const NEEDED: Readonly<Record<string, keyof typeof SNAPSHOTS>> = {
	formatChange: 'previousRunPropertiesXml',
	paragraphChange: 'previousParagraphPropertiesXml',
};
export const revision: Reader = (value) => {
	if (!isObject(value) || typeof value.kind !== 'string' || typeof value.author !== 'string')
		return undefined;
	const read = readable(value, SNAPSHOTS);
	const needed = Object.hasOwn(NEEDED, value.kind) ? NEEDED[value.kind] : undefined;
	return needed && !read[needed] ? undefined : read;
};
const controls = (level: ContentControl['level']): Readonly<Record<string, Reader>> => {
	const control: Reader = (value) => controlFromValue(value, level);
	return { contentControl: control, outerContentControls: every(control) };
};

const SHARED: Readonly<Record<string, Reader>> = {
	...controls('block'),
	style: text(1024),
	formatRevision: revision,
	...each(['borders', 'shadingThemeFill'], structure),
	percentageShading: when(isPercentageShading),
	writtenProperties,
};
/** Bookmark edges in a paragraph and the length of a name: far past what Word lets a user make. */
const MAX_ANCHORS = 2000;
const MAX_ANCHOR_NAME = 1024;
const PARAGRAPH: Readonly<Record<string, Reader>> = {
	...SHARED,
	...each(['sourceParagraphPropertiesXml', 'restoredParagraphPropertiesXml'], paragraphXml),
	...each(['markRevision', 'markInsertion', 'numberingRevision'], revision),
	...each(['frame', 'dropCap', 'numbering'], structure),
	...each(['tabStops', 'permissions'], only(isObject)),
	bookmarks: only((name) => typeof name === 'string'),
	bookmarkAnchors: when(
		(value) =>
			isObject(value) &&
			typeof value.basis === 'string' &&
			Array.isArray(value.anchors) &&
			value.anchors.length <= MAX_ANCHORS &&
			every(
				(anchor) =>
					isObject(anchor) &&
					typeof anchor.name === 'string' &&
					anchor.name.length <= MAX_ANCHOR_NAME &&
					(anchor.edge === 'start' || anchor.edge === 'end') &&
					isUnsignedInteger(anchor.offset) &&
					(anchor.colFirst === undefined || isUnsignedInteger(anchor.colFirst)) &&
					(anchor.colLast === undefined || isUnsignedInteger(anchor.colLast)),
			)(value.anchors) !== undefined,
	),
};
const ROW: Readonly<Record<string, Reader>> = {
	...SHARED,
	...controls('row'),
	...ROW_VALUES,
	...each(['revision', 'insertion', 'exceptionsRevision'], revision),
};
const TABLE: Readonly<Record<string, Reader>> = {
	...SHARED,
	...TABLE_VALUES,
	gridRevision: revision,
	grid: every(isUnsignedInteger),
	rowProperties: when(Array.isArray),
};
const previewRows = every(every((cell) => isObject(cell) && typeof cell.text === 'string'));
const CELL: Readonly<Record<string, Reader>> = {
	...SHARED,
	...controls('cell'),
	...CELL_VALUES,
	cellRevision: revision,
	// Only this much of them is drawn, however deep the tables in them go.
	nestedTables: every((table) => isObject(table) && previewRows(table.rows)),
};

/** `value` without the `fields` that do not hold what they may. */
function readable<T extends object>(value: T, fields: Readonly<Record<string, Reader>>): T {
	const kept = { ...value } as Record<string, unknown>;
	for (const key of Object.keys(kept)) {
		const read = Object.hasOwn(fields, key) ? fields[key] : undefined;
		if (!read) continue;
		const field = read(kept[key]);
		if (field === undefined) {
			if ((kept[key] ?? null) !== null) leftOut.count++;
			delete kept[key];
		} else kept[key] = field;
	}
	return kept as T;
}

/** What a tab stop, dropped capital, list number or theme colour is nothing without. */
const ESSENTIAL = /(\]\.(posTwips|align)|Cap\.(style|lines)|numbering\.\w+|\.token)$/;

/** `value` without the fields a save refuses: whatever holds such a field keeps the others. */
function savable<T extends object>(value: T, validate: (at: Checker, value: T) => void): T {
	const issues: ValidationIssue[] = [];
	validate(new Checker(issues, ''), value);
	if (!issues.length) return value;
	leftOut.count++;
	const kept = structuredClone(value) as T & Pick<Paragraph, 'tabStops'>;
	for (const { path, field } of issues) {
		const place = `${path}.${field}`;
		const names = place.match(/\w+/g)!;
		if (ESSENTIAL.test(place)) names.pop();
		const last = names.pop()!;
		let holder: unknown = kept;
		for (const name of names) holder = (holder as Record<string, unknown> | undefined)?.[name];
		if (holder) delete (holder as Record<string, unknown>)[last];
	}
	// Those left out are gaps in the list, which this passes over.
	if (kept.tabStops) kept.tabStops = kept.tabStops.filter(isObject);
	return kept;
}

/** The readers of a drawing's shape and text box, whose text is made of blocks again. */
export const DRAWING = drawingFields((value) =>
	isBlock(value) ? checkedBlocks([value])[0] : undefined,
);
const drawing = part(DRAWING);

/** A picture or drawing with only what can be drawn; none is left of one whose shape is no shape. */
function checkedImage(image: TextRun['image']): TextRun['image'] {
	if (!isPicture(image)) return undefined;
	const read = drawing(image) as NonNullable<TextRun['image']>;
	return (image!.shape && !read.shape) || (image!.ink && !read.ink) ? undefined : read;
}

function checkedRun(given: TextRun): TextRun {
	let run = given;
	const image = given.image && checkedImage(given.image);
	if (image !== given.image) {
		leftOut.count++;
		run = { ...given };
		if (image) run.image = image;
		else delete run.image;
	}
	const read = checkedTextEffects(run, FIELDS);
	const shorter = (key: string) => {
		const [now, was] = [read, run].map((of) => (of as unknown as Record<string, unknown>)[key]);
		return now !== was && was !== null && lengthOf(now) < lengthOf(was);
	};
	if (Object.keys(run).some(shorter)) leftOut.count++;
	const checked = savable(read, validateRun);
	if ('ruby' in checked) {
		const ruby = guideOf(checked.ruby);
		if (ruby) checked.ruby = ruby;
		else {
			if (checked.ruby) leftOut.count++;
			delete checked.ruby;
		}
	}
	if (checked.formatRevision && !revision(checked.formatRevision)) {
		leftOut.count++;
		delete checked.formatRevision;
	}
	if (checked.ruby || checked.equation) checked.text = '';
	return checked;
}

/** What a tracked change of a table, row or cell says it had before; null is a field it had not. */
function checkedPrevious(value: Record<string, unknown>): Record<string, unknown> {
	const set = Object.fromEntries(Object.entries(value).filter(([, field]) => field !== null));
	const read = savable(readable(set, { ...TABLE, ...ROW, ...CELL }), (at, fields) => {
		validateTable(at, { ...(fields as unknown as Table), rows: [] });
		validateRow(at, fields as unknown as TableRowProperties);
		validateCell(at, fields as unknown as TableCell);
	});
	return Object.fromEntries(
		Object.keys(value).flatMap((key) =>
			value[key] === null ? [[key, null]] : key in read ? [[key, read[key]]] : [],
		),
	);
}

/**
 * `to` with every part that says the same as in `from` taken from there, its fields in the order
 * they had: saving compares a paragraph with the file's own to leave an unchanged one alone.
 */
function settled(from: unknown, to: unknown): unknown {
	if (from === to) return from;
	if (Array.isArray(from) && Array.isArray(to)) {
		const next = to.map((item, index) => settled(from[index], item));
		return next.length === from.length && next.every((item, index) => item === from[index])
			? from
			: next;
	}
	if (!isObject(from) || !isObject(to)) return to;
	const keys = Object.keys(from).filter((key) => Object.hasOwn(to, key));
	const added = Object.keys(to).filter((key) => !Object.hasOwn(from, key));
	const next = Object.fromEntries(
		[...keys, ...added].map((key) => [key, settled(from[key], to[key])]),
	);
	const unchanged =
		!added.length &&
		Object.keys(from).every((key) =>
			Object.hasOwn(next, key) ? next[key] === from[key] : from[key] === undefined,
		);
	return unchanged ? from : next;
}

const known = new WeakMap<object, object>();

/** What `read` leaves of `value`, itself when that is all: read once, as one edit changes few. */
function once<T extends object>(value: T, read: (value: T) => T): T {
	const before = known.get(value) as T | undefined;
	if (before) return before;
	const result = settled(value, read(value)) as T;
	known.set(value, result);
	known.set(result, result);
	return result;
}

// The parts inside are checked on their own; each stays where it is among the fields.
const checkedParagraph = (paragraph: Paragraph): Paragraph =>
	once(paragraph, () => ({
		...savable({ ...readable(paragraph, PARAGRAPH), runs: [] }, validateParagraph),
		runs: paragraph.runs.map(checkedRun),
	}));

const checkedCell = (cell: TableCell): TableCell => ({
	...savable({ ...readable(cell, CELL), paragraphs: [] }, validateCell),
	paragraphs: cell.paragraphs.map(checkedParagraph),
	...(cell.sourceBlocks && { sourceBlocks: checkedBlocks(cell.sourceBlocks) }),
});

function checkedTable(table: Table): Table {
	const read: Table = { ...readable(table, TABLE), rows: [] };
	if (read.rowProperties)
		read.rowProperties = read.rowProperties.map((row) => (isObject(row) ? readable(row, ROW) : {}));
	return { ...savable(read, validateTable), rows: table.rows.map((row) => row.map(checkedCell)) };
}

/**
 * `blocks`, which hold paragraphs and tables, with only what each part of them may hold. A part
 * that holds nothing else stays the same object.
 */
export function checkedBlocks(blocks: readonly Block[]): Block[] {
	return blocks.map((block) =>
		block.type === 'paragraph' ? checkedParagraph(block) : once(block, checkedTable),
	);
}
