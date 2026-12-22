// Where content controls sit in the editor document: inline controls are runs of text sharing a
// `contentControl` mark, or part of the run properties of a picture or other object (`format`), block controls are consecutive paragraphs sharing a node attribute, and
// cell controls are a table cell's node attribute. A block control around a table is the table's
// node attribute; no command operates it, so it is listed apart (`tableControlSpans`).
import type { Mark, Node as ProseMirrorNode, Schema } from 'prosemirror-model';
import type { EditorState, Transaction } from 'prosemirror-state';
import type {
	ContentControl,
	ContentControlGlyph,
	ContentControlListItem,
} from '../content-control-model';
import { rowControlSpans, type RowControlSpan } from './content-control-rows';

/** A control and the document range it covers. */
export interface ControlSpan {
	control: ContentControl;
	level: 'inline' | 'block' | 'cell';
	/** Inline: the first text position. Block or cell: the position before its first node. */
	from: number;
	/** Inline: after the last character. Block or cell: after its last node. */
	to: number;
	/** The inline controls around an inline one, outermost first. */
	outer?: readonly ContentControl[];
}

/**
 * The control `data` (a `data-sdt` attribute, or an inline control's mark) holds, at `level`. HTML
 * pasted from another page and remote peers can put anything there: only an object with an id and
 * a kind, nested no deeper than a control's fields, is a control.
 */
export function controlFromData(
	data: unknown,
	level: ContentControl['level'],
): ContentControl | undefined {
	if (!data) return undefined;
	let value: unknown;
	try {
		value = JSON.parse(String(data));
	} catch {
		return undefined;
	}
	return controlFromValue(value, level);
}

/** The fields of a control that hold text, and those that hold a flag. */
const TEXT_FIELDS = [
	'alias',
	'tag',
	'lock',
	'dateFormat',
	'dateLocale',
	'fullDate',
	'placeholder',
	'placeholderText',
	'sourceXml',
	'endSourceXml',
] as const;
const FLAG_FIELDS = [
	'showingPlaceholder',
	'multiLine',
	'checked',
	'dataBound',
	'temporary',
] as const;

const isGlyph = (value: unknown): value is ContentControlGlyph => {
	const { code, font } = (value ?? {}) as { code?: unknown; font?: unknown };
	return typeof code === 'string' && (font === undefined || typeof font === 'string');
};
const isItem = (value: unknown): value is ContentControlListItem => {
	const { display, value: entry } = (value ?? {}) as { display?: unknown; value?: unknown };
	return typeof display === 'string' && typeof entry === 'string';
};
/** A list entry's text: text, or a number written as text. */
const entryText = (value: unknown): string | undefined =>
	typeof value === 'string'
		? value
		: typeof value === 'number' && Number.isFinite(value)
			? String(value)
			: undefined;

/**
 * `control` with only values of the kinds its fields hold: text, flags, glyphs with a text code,
 * list entries with a text display and value. A page can put any JSON in `data-sdt`, and an object
 * where the editor draws or the writer saves text can make the paste fail to draw or the document
 * fail to save. Itself when every value is of its kind.
 */
function wellFormed(control: ContentControl): ContentControl {
	const fields = control as unknown as Record<string, unknown>;
	const dropped = [
		...TEXT_FIELDS.filter(
			(field) => fields[field] !== undefined && typeof fields[field] !== 'string',
		),
		...FLAG_FIELDS.filter(
			(field) => fields[field] !== undefined && typeof fields[field] !== 'boolean',
		),
		...(['checkedGlyph', 'uncheckedGlyph'] as const).filter(
			(field) => fields[field] !== undefined && !isGlyph(fields[field]),
		),
	];
	const items = fields.items;
	const listed = items === undefined || (Array.isArray(items) && items.every(isItem));
	if (!dropped.length && listed) return control;
	const kept: Record<string, unknown> = { ...fields };
	for (const field of dropped) delete kept[field];
	if (!listed) {
		if (!Array.isArray(items)) delete kept.items;
		else
			kept.items = items.flatMap((item: unknown) => {
				const { display, value } = (item ?? {}) as { display?: unknown; value?: unknown };
				const [shown, entry] = [entryText(display), entryText(value)];
				const text = shown ?? entry;
				return text === undefined ? [] : [{ display: text, value: entry ?? text }];
			});
	}
	return kept as unknown as ContentControl;
}

/**
 * Whether `value` nests objects and arrays no deeper than a control does, the fields of its list
 * entries included, checked level by level: deeper nesting can make turning it back into JSON
 * overflow the stack, in a paste or in every later save.
 */
function nestsLikeControl(value: unknown): boolean {
	const isNode = (item: unknown): item is object => Boolean(item) && typeof item === 'object';
	let level = [value];
	for (let depth = 0; level.length; depth++) {
		if (depth > 3) return false;
		level = level.flatMap((item) => (isNode(item) ? Object.values(item).filter(isNode) : []));
	}
	return true;
}

/**
 * The control `value` is at `level`: itself when it is an object with an id and a kind at that
 * level, holding values of the kinds its fields hold; a copy at that level, or without the values
 * of other kinds, otherwise; nothing when it is not a control or nests deeper than one does.
 */
export function controlFromValue(
	value: unknown,
	level: ContentControl['level'],
): ContentControl | undefined {
	if (!value || typeof value !== 'object' || Array.isArray(value)) return undefined;
	if (!nestsLikeControl(value)) return undefined;
	const { id, kind } = value as { id?: unknown; kind?: unknown };
	if (typeof id !== 'string' || typeof kind !== 'string') return undefined;
	const control = wellFormed(value as ContentControl);
	return control.level === level ? control : { ...control, level };
}

/** The innermost control `mark` puts text in. */
export const controlOfMark = (mark: Mark | undefined): ContentControl | undefined =>
	controlFromData(mark?.attrs.data, 'inline');

/** The most controls read around one: a file or a peer can nest any number. */
const MAX_OUTER = 32;

/** The controls `data` (`data-sdt-outer`, or an inline control's mark) lists around one. */
export function outerControls(data: unknown): ContentControl[] {
	if (!data) return [];
	let list: unknown;
	try {
		list = JSON.parse(String(data));
	} catch {
		return [];
	}
	return controlList(list);
}
const controlList = (list: unknown): ContentControl[] =>
	Array.isArray(list)
		? list.slice(0, MAX_OUTER).flatMap((value: unknown) => controlFromValue(value, 'inline') ?? [])
		: [];

const chains = new WeakMap<Mark, readonly ContentControl[]>();

/** Every inline control `mark` puts text in, outermost first. */
export function controlsOfMark(mark: Mark | undefined): readonly ContentControl[] {
	if (!mark) return [];
	let chain = chains.get(mark);
	if (!chain) {
		const own = controlOfMark(mark);
		chain = own ? [...outerControls(mark.attrs.outer), own] : [];
		chains.set(mark, chain);
	}
	return chain;
}

/** The mark of text in the inline controls `chain`, outermost first; none for no control. */
export function markOfControls(schema: Schema, chain: readonly ContentControl[]): Mark | undefined {
	const own = chain.at(-1);
	return (
		own &&
		schema.marks.contentControl!.create({
			data: JSON.stringify(own),
			outer: chain.length > 1 ? JSON.stringify(chain.slice(0, -1)) : '',
		})
	);
}

/** The controls that both `left` and `right` are in, outermost first. */
export function sharedControls(
	left: readonly ContentControl[],
	right: readonly ContentControl[],
): readonly ContentControl[] {
	let depth = 0;
	while (left[depth] && left[depth]!.id === right[depth]?.id) depth++;
	return left.slice(0, depth);
}

const objectChains = new WeakMap<ProseMirrorNode, readonly ContentControl[]>();

/** The run properties an inline object keeps as JSON; none for text. */
function objectProperties(node: ProseMirrorNode): Record<string, unknown> {
	try {
		return (JSON.parse(String(node.attrs.format)) as Record<string, unknown> | null) ?? {};
	} catch {
		return {};
	}
}

/** The inline controls around `node`, outermost first: a text's by its mark, else an object's own. */
export function controlsOf(node: ProseMirrorNode | null | undefined): readonly ContentControl[] {
	const mark = node ? markOf(node) : undefined;
	if (!node || mark || !String(node.attrs.format).includes('"contentControl"'))
		return controlsOfMark(mark);
	let chain = objectChains.get(node);
	if (!chain) {
		const { contentControl, outerContentControls } = objectProperties(node);
		const own = controlFromValue(contentControl, 'inline');
		chain = own ? [...controlList(outerContentControls), own] : [];
		objectChains.set(node, chain);
	}
	return chain;
}

/** The inline `node` in the controls `chain` instead of those it is in. */
export function withControls(
	node: ProseMirrorNode,
	chain: readonly ContentControl[],
): ProseMirrorNode {
	const marks = node.marks.filter((mark) => mark.type.name !== 'contentControl');
	if (node.isText || !node.type.spec.attrs?.format) {
		const mark = markOfControls(node.type.schema, chain);
		return node.mark(mark ? mark.addToSet(marks) : marks);
	}
	const { contentControl: _own, outerContentControls: _outer, ...rest } = objectProperties(node);
	const own = chain.at(-1);
	const format = {
		...rest,
		...(own && { contentControl: own }),
		...(chain.length > 1 && { outerContentControls: chain.slice(0, -1) }),
	};
	return node.type.create(
		{ ...node.attrs, format: Object.keys(format).length ? JSON.stringify(format) : null },
		node.content,
		marks,
	);
}

/** Puts the part of the inline `node` at `pos` that is between `from` and `to` in `chain`. */
export function setControls(
	tr: Transaction,
	node: ProseMirrorNode,
	pos: number,
	chain: readonly ContentControl[],
	from = pos,
	to = pos + node.nodeSize,
): void {
	const [start, end] = [Math.max(pos, from), Math.min(pos + node.nodeSize, to)];
	const next = withControls(node, chain);
	const mark = markOf(next);
	// An object's attribute: its controls stay in it when the document is shared.
	if (next.attrs.format !== node.attrs.format)
		tr.setNodeAttribute(pos, 'format', next.attrs.format);
	if (mark) tr.addMark(start, end, mark);
	else if (markOf(node)) tr.removeMark(start, end, markOf(node)!.type);
}

const markOf = (node: ProseMirrorNode): Mark | undefined =>
	node.marks.find((mark) => mark.type.name === 'contentControl');

/**
 * Every inline, block and cell control in document order. An inline control's span takes in the
 * controls nested in it, and comes before theirs.
 */
export function controlSpans(doc: ProseMirrorNode): ControlSpan[] {
	const spans: ControlSpan[] = [];
	// The last block span: the paragraphs of one block control stay one span when an inline
	// control in one of them comes between them in this list.
	let block: ControlSpan | undefined;
	/** The inline spans that end at the last inline node, outermost first. */
	let open: ControlSpan[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name === 'tableCell' && node.attrs.contentControl)
			spans.push({
				control: node.attrs.contentControl as ContentControl,
				level: 'cell',
				from: pos,
				to: pos + node.nodeSize,
			});
		if (node.type.name === 'paragraph' && node.attrs.contentControl) {
			const control = node.attrs.contentControl as ContentControl;
			if (block?.control.id === control.id && block.to === pos) block.to = pos + node.nodeSize;
			else {
				block = { control, level: 'block', from: pos, to: pos + node.nodeSize };
				spans.push(block);
			}
		}
		if (!node.isInline) return true;
		const chain = controlsOf(node);
		let depth = 0;
		while (
			chain[depth] &&
			open[depth]?.to === pos &&
			open[depth]!.control.id === chain[depth]!.id
		) {
			open[depth]!.to = pos + node.nodeSize;
			open[depth]!.control = chain[depth]!;
			depth++;
		}
		open = open.slice(0, depth);
		for (const [at, control] of chain.entries()) {
			if (at < depth) continue;
			const span: ControlSpan = {
				control,
				level: 'inline',
				from: pos,
				to: pos + node.nodeSize,
				...(at && { outer: chain.slice(0, at) }),
			};
			open.push(span);
			spans.push(span);
		}
		return false;
	});
	return spans;
}

/** The tables held by a block control, in document order. */
export function tableControlSpans(doc: ProseMirrorNode): ControlSpan[] {
	const spans: ControlSpan[] = [];
	doc.descendants((node, pos) => {
		const control = node.type.name === 'table' ? node.attrs.contentControl : undefined;
		if (control)
			spans.push({
				control: control as ContentControl,
				level: 'block',
				from: pos,
				to: pos + node.nodeSize,
			});
		return !node.isTextblock;
	});
	return spans;
}

/**
 * Every control in `doc`: those `controlSpans` lists, and those around tables and rows, which no
 * command operates but whose ids and locks count.
 */
export const everyControlSpan = (doc: ProseMirrorNode): (ControlSpan | RowControlSpan)[] => [
	...controlSpans(doc),
	...tableControlSpans(doc),
	...rowControlSpans(doc),
];

/**
 * The innermost control around `pos`. An inline control wins over the block or cell around it,
 * and with `edges` also when `pos` is at its start or end.
 */
export function controlAt(
	spans: readonly ControlSpan[],
	pos: number,
	edges = false,
): ControlSpan | undefined {
	const inside = spans.filter((span) => pos > span.from && pos < span.to);
	// The nested spans of a control come after it.
	const around = inside.filter((span) => span.level === 'inline').at(-1);
	let inline = around;
	if (edges)
		for (const span of spans) {
			if (span.level !== 'inline' || (pos !== span.from && pos !== span.to)) continue;
			// The first control that ends or starts there, or the innermost of those nested in it.
			const outer: ControlSpan | undefined = inline;
			if (!outer || (span.from >= outer.from && span.to <= outer.to)) inline = span;
		}
	return (
		inline ??
		inside.reduce<ControlSpan | undefined>(
			(inner, span) => (!inner || span.to - span.from < inner.to - inner.from ? span : inner),
			undefined,
		)
	);
}

export const controlAtSelection = (state: EditorState, edges = true): ControlSpan | undefined =>
	controlAt(controlSpans(state.doc), state.selection.from, edges);
