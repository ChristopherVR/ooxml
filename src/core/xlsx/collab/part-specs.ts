// How each sheet part that is a list of objects maps onto keyed entries (see keyed.ts):
//   comments  `A1` -> { author, text }                   one note per cell, keyed by address
//   replies   minted key -> { c: 'A1', author, text, date }  threaded replies, so two peers
//             replying to one thread both keep their reply
//   cf        minted key -> ConditionalFormat (ranges and all its rules)
//   dv        minted key -> DataValidation
//   links     range -> Hyperlink                         one link per range
//   tables    minted key -> Table (columns, style flags, filters), the whole table as one entry
//   charts    minted key -> ChartObject, last writer wins per chart (anchor, name, `chartSpace`)
//   ink       minted key -> InkObject, last writer wins per drawing (anchor, name, strokes)
// Everything the model carries for an item (preserved extension XML inside a rule or chart, the
// chart's neutral `chartSpace`) travels in the entry verbatim; entries are validated on decode.
import { isStorableHyperlinkHref } from '../../opc/safe-href';
import { formatAddress, formatRange, parseAddress, parseRange, validNoteAnchor } from '../address';
import type {
	ChartObject,
	Comment,
	CommentMention,
	ConditionalFormat,
	DataValidation,
	Hyperlink,
	InkObject,
	Table,
} from '../model';
import { MAX_COMMENT_MENTIONS, sanitizeMentions } from '../edit/mention-check';
import { decodePhonetic, decodeRuns } from './codec';
import { isSort } from './filter-checks';
import { isDrawing, keepLocal, nameOf, type PartSpec } from './keyed';
import { isRecord } from './schema';
import { isConditionalRule } from './rule-checks';
import { isSheetIconRule } from '../conditional-icons';
import { asShared } from './shown-as';
import {
	type Checks,
	clone,
	every,
	isArea,
	isBool,
	isInt,
	isMarkup,
	isNum,
	isRange,
	isText,
	optional,
	pass,
	shape,
} from './setting-checks';

type Reply = NonNullable<Comment['replies']>[number];

const rangeList = (raw: unknown): boolean => every(raw, 4096, isRange);

const isOptionalFlag = (v: unknown): v is boolean | undefined => optional(v, isBool);

function isPersonRecords(raw: unknown): raw is Record<string, string> {
	if (!isRecord(raw)) return false;
	const entries = Object.entries(raw);
	let size = 0;
	return (
		entries.length <= 1024 &&
		entries.every(
			([id, xml]) => isText(id, 64) && isText(xml, 1_048_576) && (size += xml.length) <= 1_048_576,
		)
	);
}

/** Decoded comments whose peer said `threaded: false`: they hold no replies to carry over. */
const explicitNotes = new WeakSet<Comment>();

/** The mentions a peer sent, or undefined when the field is malformed (the whole entry is refused). */
function decodeMentions(raw: unknown, text: string): CommentMention[] | undefined {
	if (!Array.isArray(raw) || raw.length > MAX_COMMENT_MENTIONS) return undefined;
	const list: CommentMention[] = [];
	for (const item of raw) {
		if (
			!isRecord(item) ||
			!isInt(item.start, 32_767) ||
			!isInt(item.length, 32_767) ||
			!isText(item.name, 256) ||
			(item.userId !== undefined && !isText(item.userId, 256)) ||
			(item.providerId !== undefined && !isText(item.providerId, 256))
		)
			return undefined;
		list.push({
			start: item.start,
			length: item.length,
			name: item.name,
			...(item.userId !== undefined ? { userId: item.userId } : {}),
			...(item.providerId !== undefined ? { providerId: item.providerId } : {}),
		});
	}
	return sanitizeMentions(text, list);
}

export const commentSpec: PartSpec<Comment> = {
	encode: (c) => ({
		a: formatAddress(c.address),
		author: c.author,
		text: c.text,
		threaded: c.replies !== undefined,
		...(c.richText ? { richText: clone(c.richText) } : {}),
		...(c.phonetic ? { phonetic: clone(c.phonetic) } : {}),
		...(c.noteBox ? { noteBox: clone(c.noteBox) } : {}),
		...(c.date !== undefined ? { date: c.date } : {}),
		...(c.threadedXml !== undefined ? { threadedXml: c.threadedXml } : {}),
		...(c.mentions?.length ? { mentions: clone(c.mentions) } : {}),
		...(c.resolved !== undefined ? { resolved: c.resolved } : {}),
		...(c.regenerateThreadIds !== undefined ? { regenerateThreadIds: c.regenerateThreadIds } : {}),
		...(c.threadedPersons !== undefined ? { threadedPersons: clone(c.threadedPersons) } : {}),
	}),
	decode: (raw) => {
		if (!isRecord(raw) || !isText(raw.a, 12) || !isText(raw.author, 1024) || !isText(raw.text))
			return undefined;
		if (raw.date !== undefined && !isText(raw.date, 64)) return undefined;
		if (!isOptionalFlag(raw.threaded)) return undefined;
		if (raw.threadedXml !== undefined && !isText(raw.threadedXml, 1_048_576)) return undefined;
		if (!isOptionalFlag(raw.resolved)) return undefined;
		if (!isOptionalFlag(raw.regenerateThreadIds)) return undefined;
		if (raw.threadedPersons !== undefined && !isPersonRecords(raw.threadedPersons))
			return undefined;
		const mentions =
			raw.mentions === undefined ? undefined : decodeMentions(raw.mentions, raw.text);
		if (raw.mentions !== undefined && !mentions) return undefined;
		const address = parseAddress(raw.a);
		const comment: Comment | undefined = address
			? {
					address,
					author: raw.author,
					text: raw.text,
					// A thread with no replies yet is still a thread, not a note.
					...(raw.threaded === true ? { replies: [] } : {}),
					...(raw.date !== undefined ? { date: raw.date } : {}),
					...(raw.threadedXml !== undefined ? { threadedXml: raw.threadedXml } : {}),
					...(mentions?.length ? { mentions } : {}),
					...(raw.resolved !== undefined ? { resolved: raw.resolved } : {}),
					...(raw.regenerateThreadIds !== undefined
						? { regenerateThreadIds: raw.regenerateThreadIds }
						: {}),
					...(raw.threadedPersons !== undefined
						? { threadedPersons: clone(raw.threadedPersons) }
						: {}),
				}
			: undefined;
		if (comment && raw.threaded === false) {
			explicitNotes.add(comment);
			const runs = decodeRuns(raw.richText, comment.text);
			const guide = decodePhonetic(raw.phonetic, comment.text);
			if (runs) comment.richText = runs;
			if (guide) comment.phonetic = guide;
			const box = raw.noteBox;
			if (
				isRecord(box) &&
				(validNoteAnchor(box.anchor) || (Array.isArray(box.anchor) && box.anchor.length === 0)) &&
				isBool(box.visible) &&
				isBool(box.move) &&
				isBool(box.size)
			) {
				comment.noteBox = {
					anchor: [...box.anchor],
					visible: box.visible,
					move: box.move,
					size: box.size,
				};
			}
		}
		return comment;
	},
	fixedKey: (e) => String((e as { a?: unknown }).a),
	adopt: (decoded, local) => {
		// Replies are separate entries; an explicit note (`threaded: false`) has none to keep.
		if (local?.replies && !explicitNotes.has(decoded)) decoded.replies = local.replies;
	},
};

/** Replies need to know their comment: `owner` maps a reply to its comment's address. */
export function replySpec(
	owner: Map<object, string>,
	decodedOwner: Map<object, string>,
): PartSpec<Reply> {
	return {
		encode: (r) => {
			const c = owner.get(r) ?? decodedOwner.get(r);
			if (c === undefined) return undefined;
			const out: Record<string, unknown> = { c, author: r.author, text: r.text };
			if (r.date !== undefined) out.date = r.date;
			if (r.threadedXml !== undefined) out.threadedXml = r.threadedXml;
			if (r.mentions?.length) out.mentions = clone(r.mentions);
			return out;
		},
		decode: (raw) => {
			if (!isRecord(raw) || !isText(raw.c, 12) || !isText(raw.author, 1024) || !isText(raw.text))
				return undefined;
			if (raw.date !== undefined && !isText(raw.date, 64)) return undefined;
			if (raw.threadedXml !== undefined && !isText(raw.threadedXml, 1_048_576)) return undefined;
			const reply: Reply = { author: raw.author, text: raw.text };
			if (raw.date !== undefined) reply.date = raw.date;
			if (raw.threadedXml !== undefined) reply.threadedXml = raw.threadedXml;
			if (raw.mentions !== undefined) {
				const mentions = decodeMentions(raw.mentions, raw.text);
				if (!mentions) return undefined;
				if (mentions.length) reply.mentions = mentions;
			}
			decodedOwner.set(reply, raw.c);
			return reply;
		},
	};
}

/**
 * Whether a format of `sheet` goes in `xlsx:rules`, and not with the others in `xlsx:cf`: one with an icon rule
 * that is in the `x14` extension for a threshold on another sheet. Earlier releases keep such a rule
 * as read, so in `xlsx:cf` they would have it twice, and save it there as a plain rule, which Excel
 * does not allow.
 */
export const isLateFormat = (raw: unknown, sheet: string): boolean =>
	isConditionalFormat(raw) && raw.rules.some((rule) => isSheetIconRule(rule, sheet));

const isConditionalFormat = (raw: unknown): raw is ConditionalFormat =>
	isRecord(raw) && rangeList(raw.ranges) && every(raw.rules, 1024, isConditionalRule);

export const conditionalSpec: PartSpec<ConditionalFormat> = {
	// One that peers would refuse stays with the peer whose file it is from.
	encode: (cf) => {
		const shared = clone(cf);
		return isConditionalFormat(shared) ? shared : undefined;
	},
	decode: (raw) =>
		isConditionalFormat(raw) ? (clone(raw) as unknown as ConditionalFormat) : undefined,
};

/** What a save reads of a validation. A field of a later build passes. */
const VALIDATION: Checks = {
	ranges: rangeList,
	type: (v) => isText(v, 32),
	operator: (v) => isText(v, 32),
	errorStyle: (v) => isText(v, 32),
	formula1: isText,
	formula2: isText,
	allowBlank: isBool,
	showDropDown: isBool,
	showErrorMessage: isBool,
	showInputMessage: isBool,
	errorTitle: isText,
	error: isText,
	promptTitle: isText,
	prompt: isText,
	extensionXml: isMarkup,
};
function validation(raw: unknown): DataValidation | undefined {
	const item = isRecord(raw) ? clone(raw) : undefined;
	return item?.ranges && item.type && pass(item, VALIDATION, 'any')
		? (item as unknown as DataValidation)
		: undefined;
}

// One that peers would refuse stays with the peer it is from.
export const validationSpec: PartSpec<DataValidation> = { encode: validation, decode: validation };

export const linkSpec: PartSpec<Hyperlink> = {
	encode: (link) => {
		const { range, ...rest } = clone(link);
		return { r: formatRange(range), ...rest };
	},
	// A peer wrote these fields: keep only text, and only a target the hyperlink policy lets a
	// document hold (every target the loader keeps, but no script or disguised schemes); the sinks
	// check again before opening. A target left out is reported.
	decode: (raw, refuse) => {
		if (!isRecord(raw) || !isText(raw.r, 24)) return undefined;
		const range = parseRange(raw.r);
		if (!range) return undefined;
		const link: Hyperlink = { range };
		if (isText(raw.target) && isStorableHyperlinkHref(raw.target)) link.target = raw.target;
		else if (raw.target !== undefined) refuse?.('target');
		for (const field of ['location', 'tooltip', 'display'] as const) {
			const value = raw[field];
			if (isText(value)) link[field] = value;
			else if (value !== undefined) refuse?.(field);
		}
		return link;
	},
	fixedKey: (e) => String((e as { r?: unknown }).r),
};

/** A copy without what belongs to the workbook of one peer. */
const without = <T extends object>(item: T, fields: readonly (keyof T)[]): T => {
	const out = clone(item);
	for (const field of fields) delete out[field];
	return out;
};

const isAny = (v: unknown): boolean => isNum(v, -1e308, 1e308);
const isColumn = shape({
	uid: isText,
	sourceId: isAny,
	totalsRowFunction: isText,
	totalsRowLabel: isText,
	totalsRowFormula: isText,
	calculatedColumnFormula: isText,
	hasOpaqueFilterCriteria: isBool,
	queryField: isAny,
	filter: (v) => isRecord(v) && every(v.values, 1_048_576, isText) && optional(v.blank, isBool),
});
const TABLE = shape({
	filterUid: isText,
	styleName: isText,
	headerRow: isBool,
	totalsRow: isBool,
	showRowStripes: isBool,
	showColumnStripes: isBool,
	showFirstColumn: isBool,
	showLastColumn: isBool,
	filterNotModeled: isBool,
});
/** Every field that naming, drawing, calculating or saving a table reads is there and has its type. */
const isTable = (raw: unknown): raw is Record<string, unknown> =>
	isRecord(raw) &&
	isAny(raw.id) &&
	isText(raw.name, 255) &&
	isText(raw.displayName, 255) &&
	isArea(raw.range) &&
	every(
		raw.columns,
		16_384,
		(column) => isRecord(column) && isText(column.name) && isColumn(column),
	) &&
	TABLE(raw);

/**
 * Belongs to the workbook of one peer: its own part and the one it was copied from, and the
 * connection of a table added by Get Data, whose number may name another one in a collaborator's copy.
 */
const LOCAL_TABLE = ['partName', 'hostQuery', 'copiedFrom'] as const;

export const tableSpec: PartSpec<Table> = {
	encode: (item) => {
		const table = without(asShared(item, item), LOCAL_TABLE);
		return isTable(table) ? table : undefined;
	},
	// Criteria of a shown view belong to the view of one user.
	decode: (raw, refuse) => {
		if (!isTable(raw)) return undefined;
		const table = without(raw as unknown as Table, LOCAL_TABLE);
		for (const column of table.columns) delete column.viewCriteria;
		if (!optional(table.sortState, isSort)) {
			delete table.sortState;
			refuse?.('sort');
		}
		return table;
	},
	natural: (e) => String((e as { displayName?: unknown }).displayName),
	adopt: keepLocal(LOCAL_TABLE),
};

/** Frame ids, links, macro assignments and the source of a duplicate are local
 * to the receiving workbook. Only exchange the editable chart model. */
const LOCAL_CHART = ['partName', 'copiedFrom', 'localMacro', 'sourceXml'] as const;
const sharedChart = (chart: ChartObject): ChartObject => without(chart, LOCAL_CHART);

export const chartSpec: PartSpec<ChartObject> = {
	encode: sharedChart,
	decode: (raw) =>
		isDrawing(raw, 'chart') ? sharedChart(raw as unknown as ChartObject) : undefined,
	natural: nameOf,
	adopt: keepLocal(LOCAL_CHART),
};

/** A shared ink entry holds at most this many strokes and path characters per stroke. */
const MAX_SHARED_STROKES = 4096;
const MAX_SHARED_PATH = 262_144;
const HEX = /^#[\da-f]{6}$/iu;
const isSize = (v: unknown, max: number): v is number =>
	typeof v === 'number' && Number.isFinite(v) && v > 0 && v <= max;

function isStroke(raw: unknown): boolean {
	return (
		isRecord(raw) &&
		isText(raw.path, MAX_SHARED_PATH) &&
		isText(raw.color, 7) &&
		HEX.test(raw.color) &&
		isSize(raw.width, 1024) &&
		typeof raw.opacity === 'number' &&
		raw.opacity >= 0 &&
		raw.opacity <= 1
	);
}

/**
 * Ink drawn on the Draw tab, last writer wins per drawing. The anchor as read (`sourceXml`, with
 * its fallback picture) and the part name belong to the package of the peer that holds them, so
 * they stay local; ink read only in part (`truncated`) is not shared, since its strokes are not
 * the whole drawing.
 */
const LOCAL_INK = ['partName', 'sourceXml'] as const;
export const inkSpec: PartSpec<InkObject> = {
	encode: (ink) => (ink.truncated ? undefined : without(ink, LOCAL_INK)),
	decode: (raw) =>
		isDrawing(raw, 'ink') &&
		isSize(raw.width, 1_000_000) &&
		isSize(raw.height, 1_000_000) &&
		every(raw.strokes, MAX_SHARED_STROKES, isStroke) &&
		raw.truncated === undefined &&
		raw.sourceXml === undefined &&
		raw.partName === undefined &&
		(raw.name === undefined || isText(raw.name, 255)) &&
		(raw.description === undefined || isText(raw.description))
			? (clone(raw) as unknown as InkObject)
			: undefined,
	natural: nameOf,
	adopt: keepLocal(LOCAL_INK),
};
