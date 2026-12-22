// What a co-author's editor puts in the body of a shared document can be anything the transport
// carries. The model is what every save, print and layout reads, so the body is checked on its way
// there, with the rules that hold for notes, headers and footers (`checkedBlocks`). Loaded with the
// collaboration code only.
import { isStNumberFormat, type Block } from 'ooxml-core/docx';
import { anchorsCurrentIn, checkedBlocks, leftOut, markAnchorsCurrent } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { BOOKMARK_ANCHORS } from './bookmark-anchors';

type Fields = Record<string, unknown>;
/** Whether an attribute has the form that reading it needs; its content is checked in the model. */
type Form = (value: unknown) => boolean;

const isObject = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !Array.isArray(value);
const listOf =
	(item: Form): Form =>
	(value) =>
		Array.isArray(value) && value.every(item);
const json =
	(form: Form): Form =>
	(value) => {
		try {
			return typeof value === 'string' && form(JSON.parse(value));
		} catch {
			return false;
		}
	};
const isText: Form = (value) => typeof value === 'string';
const plain: Form = (value) => typeof value !== 'object';
const anything: Form = () => true;
const objectJson = json(isObject);
/** The properties of an inline object's run, whose comments are read from there. */
const formatJson = json(
	(value) => isObject(value) && (value.commentIds == null || Array.isArray(value.commentIds)),
);
const listJson = json(Array.isArray);

const forms = (names: readonly string[], form: Form): Record<string, Form> =>
	Object.fromEntries(names.map((name) => [name, form]));

const CONTROLS = { contentControl: isObject, outerContentControls: listOf(isObject) };

/** The attributes of each node and mark that are more than a plain value. */
const FORMS: Readonly<Record<string, Readonly<Record<string, Form>>>> = {
	// The other attributes of the document are lists and packages of their own.
	doc: {
		pageColor: (value) => /^(?:auto|#?[0-9a-f]{6})$/i.test(String(value)),
		pageColorTheme: isObject,
		footnoteNumFmt: isStNumberFormat,
		endnoteNumFmt: isStNumberFormat,
		'*': anything,
	},
	paragraph: {
		...CONTROLS,
		...forms(['markRevision', 'markInsertion', 'numberingRevision', 'formatRevision'], isObject),
		...forms(['dropCap', 'frame', 'borders'], isObject),
		...forms(['shadingThemeFill', 'percentageShading'], isObject),
		...forms(['tabStops', 'permissions'], Array.isArray),
		bookmarks: listOf(isText),
		bookmarkAnchors: listOf(
			(anchor) =>
				isObject(anchor) &&
				typeof anchor.name === 'string' &&
				Number.isInteger(anchor.offset) &&
				(anchor.edge === 'start' || anchor.edge === 'end'),
		),
	},
	table: {
		...CONTROLS,
		tableLook: isObject,
		propertyRevision: isObject,
		...forms(['grid', 'layoutGrid'], listJson),
		...forms(['borders', 'cellMargins', 'inheritedCellMargins'], objectJson),
	},
	tableRow: { properties: isObject },
	tableCell: {
		contentControl: isObject,
		cellRevision: isObject,
		directShadingThemeFill: isObject,
		continueKeys: listJson,
		...forms(['borders', 'directBorders', 'margins', 'styleMargins'], objectJson),
	},
	image: {
		...forms(['placement', 'inlineEffectExtentPx', 'transform', 'pictureFill'], objectJson),
		...forms(['effects', 'frameFill', 'outline', 'geometry', 'picture3d'], objectJson),
		...forms(['textBoxContent', 'diagram', 'chart', 'payload', 'shape', 'ink'], objectJson),
		...forms(['legacyInk', 'watermark', 'pictureWatermark'], objectJson),
		...forms(['signatureLine', 'webVideo'], objectJson),
		textBoxText: listJson,
	},
	ruby: { guide: isObject },
	insertion: { move: objectJson },
	deletion: { move: objectJson },
	comment: { ids: listOf(isText) },
	inlineCommentAnchors: { ids: listOf(isText) },
	runProperties: { props: isObject },
	contentControl: { data: objectJson, outer: json(listOf(isObject)) },
};

const known = new WeakMap<object, object>();

/** `value` with what `read` makes of it, once for each value: an unchanged part stays itself. */
function once<T extends object>(value: T, read: (value: T) => T): T {
	const before = known.get(value) as T | undefined;
	if (before) return before;
	const result = read(value);
	known.set(value, result);
	known.set(result, result);
	return result;
}

/** What the attribute `name` of a `type` has to be. */
function formOf(type: string, name: string): Form {
	const own = Object.hasOwn(FORMS, type) ? FORMS[type]! : {};
	if (Object.hasOwn(own, name)) return own[name]!;
	if (own['*']) return own['*'];
	if (name === 'format') return formatJson;
	return name.startsWith('runFormat_') ? json(anything) : plain;
}

/** `attrs` without those that do not have their form: these take their default again. */
const soundAttributes = (type: string, attrs: Fields): Fields =>
	once(attrs, () => {
		const wrong = Object.keys(attrs).filter((name) => {
			const value = attrs[name] ?? '';
			return value !== '' && !formOf(type, name)(value);
		});
		leftOut.count += wrong.length;
		if (type === 'table' && isObject(attrs.propertyRevision)) {
			const propertyRevision = soundRevision(attrs.propertyRevision);
			if (propertyRevision !== attrs.propertyRevision) attrs = { ...attrs, propertyRevision };
		}
		if (!wrong.length) return attrs;
		const kept = { ...attrs };
		for (const name of wrong) delete kept[name];
		// A phonetic guide has no default: without a guide the model leaves it out.
		if (type === 'ruby') kept.guide ??= {};
		return kept;
	});

/** A "Formatted Table" change with the attributes from before it, which are read like the table's. */
function soundRevision(change: Fields): Fields | null {
	const { source, prior } = change;
	if (isObject(source)) {
		if ((source.cells ?? undefined) === undefined || isObject(source.cells)) return change;
	} else if (source == null && prior == null) return change;
	else if (
		source == null &&
		isObject(prior) &&
		isObject(prior.table) &&
		listOf(isObject)(prior.rows) &&
		listOf(listOf(isObject))(prior.cells)
	) {
		const table = soundAttributes('table', prior.table);
		const rows = same(prior.rows as Fields[], (row) => soundAttributes('tableRow', row));
		const cells = same(prior.cells as Fields[][], (row) =>
			same(row, (cell) => soundAttributes('tableCell', cell)),
		);
		// The model remembers the table from before the change by this very object.
		return table === prior.table && rows === prior.rows && cells === prior.cells
			? change
			: { ...change, prior: { table, rows, cells } };
	}
	leftOut.count++;
	return null;
}

/** `list` with `read` applied to each item; the same list when that changes none. */
function same<T>(list: T[], read: (item: T) => T): T[] {
	const next = list.map(read);
	return next.every((item, index) => item === list[index]) ? list : next;
}

/**
 * `node` with only attributes that can be read, all the way down. A document of this editor comes
 * back as it is, part by part, so that comparing it with the one before still finds what changed.
 */
export const soundNode = (node: ProseMirrorNode): ProseMirrorNode =>
	once(node, () => {
		const marks = same([...node.marks], (mark) => {
			const attrs = soundAttributes(mark.type.name, mark.attrs);
			return attrs === mark.attrs ? mark : mark.type.create(attrs);
		});
		const sameMarks = marks.every((mark, index) => mark === node.marks[index]);
		if (node.isText) return sameMarks ? node : node.mark(marks);
		const children = same([...node.children], soundNode);
		const attrs = soundAttributes(node.type.name, node.attrs);
		if (sameMarks && attrs === node.attrs && children.every((child, i) => child === node.child(i)))
			return node;
		const sound = node.type.create(attrs, children, marks);
		// A paragraph remembers whether its bookmarks were kept up to date with its text.
		if (anchorsCurrentIn(node, BOOKMARK_ANCHORS)) markAnchorsCurrent(sound, BOOKMARK_ANCHORS);
		return sound;
	});

/**
 * `to` with every part that says the same as in `from` taken from there, its fields in the order
 * they had: saving compares a paragraph with the file's own to leave an unchanged one alone.
 */
function settled(from: unknown, to: unknown): unknown {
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

/** The body's `blocks` without the values a save would refuse; each block is checked once. */
export const savableBody = (blocks: Block[]): Block[] =>
	same(blocks, (block) => once(block, () => settled(block, checkedBlocks([block])[0]) as Block));
