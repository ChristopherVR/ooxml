// A pasted content control gets a new id when the document already has a control with its id.
// Ids are unique in a document (ECMA-376 17.5.2.18: Word gives a repeated one a new id when it
// opens the file), and a copy pasted beside its source must be operated and saved as itself.
// Text pasted inside a control joins it, as typed text does, so that control keeps its id: the
// writer joins a new block to the control of the block before it by id, as it does for a paragraph
// typed at the end of one.
// A pasted control keeps its verbatim properties only when this editor is where they come from, the
// rule content-control-sources.ts applies to an inline control's `w:sdtPr`. HTML from another page
// brings more: a cell's control in `data-sdt`, and in its slice context (`data-pm-slice`) any
// attributes for the nodes around what it holds, which no parse rule reads. So the control of a
// pasted paragraph, table, row or cell is taken only when it is one, at its level, and its verbatim
// properties, as every control's end properties (`w:sdtEndPr`), follow the same rule.
import { Fragment, Slice, type Attrs, type Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { freshControlId, type ContentControl } from '../content-control-model';
import { rowControlOf } from './content-control-rows';
import {
	controlFromValue,
	controlsOf,
	controlsOfMark,
	everyControlSpan,
	withControls,
} from './content-control-spans';

type Verbatim = 'sourceXml' | 'endSourceXml';
const VERBATIM: readonly Verbatim[] = ['sourceXml', 'endSourceXml'];
/** What is checked here of an inline control: `pastedControlSources` checks its `sourceXml`. */
const INLINE: readonly Verbatim[] = ['endSourceXml'];

/** Block controls around one another: more than any document has. */
const MAX_AROUND = 16;

const sourcesOf = (
	control: ContentControl | undefined,
	fields: readonly Verbatim[] = VERBATIM,
): string[] =>
	fields.flatMap((field) => {
		const source: unknown = control?.[field];
		return typeof source === 'string' ? [source] : [];
	});

/** What `node` holds as its control: a paragraph's or table's block control, a row's or a cell's. */
export function nodeControlOf(
	node: ProseMirrorNode,
): { value: unknown; level: ContentControl['level'] } | undefined {
	switch (node.type.name) {
		case 'paragraph':
		case 'table':
			return { value: node.attrs.contentControl, level: 'block' };
		case 'tableCell':
			return { value: node.attrs.contentControl, level: 'cell' };
		case 'tableRow':
			return {
				value: (node.attrs.properties as { contentControl?: unknown } | null)?.contentControl,
				level: 'row',
			};
		default:
			return undefined;
	}
}

/** The controls around a paragraph or a table, outermost first; those that are none are left out. */
export function blockControlsOf({ attrs }: ProseMirrorNode): ContentControl[] {
	const { contentControl: own, outerContentControls: outer } = attrs;
	if (!own) return [];
	const around: unknown[] = Array.isArray(outer) ? outer.slice(0, MAX_AROUND) : [];
	return [...around, own].flatMap((each) => controlFromValue(each, 'block') ?? []);
}

/**
 * The block controls that `from`..`to` of `doc` holds whole, by id: Word copies a control with what
 * is in it, and the text alone of a part of it.
 */
export function wholeBlockControls(
	doc: ProseMirrorNode,
	from: number,
	to: number,
): ReadonlySet<string> {
	const whole = new Map<string, boolean>();
	doc.descendants((node, pos) => {
		if (node.isInline) return false;
		if (!/^(?:paragraph|table)$/.test(node.type.name)) return true;
		const inside = pos + 1 >= from && pos + node.nodeSize - 1 <= to;
		for (const { id } of blockControlsOf(node)) whole.set(id, inside && whole.get(id) !== false);
		return node.type.name === 'table';
	});
	return new Set([...whole].flatMap(([id, inside]) => (inside ? [id] : [])));
}

/** The attributes of `node` with `control` as the control it holds, or with none. */
function attrsWithControl(node: ProseMirrorNode, control: ContentControl | undefined): Attrs {
	if (node.type.name !== 'tableRow') return { ...node.attrs, contentControl: control ?? null };
	const { contentControl: _held, ...properties } = (node.attrs.properties ?? {}) as Record<
		string,
		unknown
	>;
	return {
		...node.attrs,
		properties: control
			? { ...properties, contentControl: control }
			: Object.keys(properties).length
				? properties
				: null,
	};
}

/**
 * The verbatim properties in `slice` other than those `controlSourcesOf` takes, for a copy, cut or
 * drag in the editor to record: every block, row and cell control's, and every control's end
 * properties.
 */
export function otherControlSourcesOf(slice: Slice): string[] {
	const sources: string[] = [];
	slice.content.descendants((node) => {
		const holds = nodeControlOf(node);
		if (holds) sources.push(...sourcesOf(controlFromValue(holds.value, holds.level)));
		if (holds?.level === 'block')
			for (const each of blockControlsOf(node).slice(0, -1)) sources.push(...sourcesOf(each));
		for (const control of controlsOf(node)) sources.push(...sourcesOf(control, INLINE));
	});
	return sources;
}

/** The blocks of `slice` in the block controls around the caret, as text typed there is. */
function insideControls(slice: Slice, { $from }: EditorView['state']['selection']): Slice {
	const around = blockControlsOf($from.parent);
	if (!around.length) return slice;
	const ids = new Set(around.map(({ id }) => id));
	const nodes = slice.content.content.map((node) => {
		if (!/^(?:paragraph|table)$/.test(node.type.name)) return node;
		const own = blockControlsOf(node).filter(({ id }) => !ids.has(id));
		const chain = [...around, ...own].slice(-MAX_AROUND);
		const outer = chain.slice(0, -1);
		return node.type.create(
			{
				...node.attrs,
				contentControl: chain.at(-1),
				outerContentControls: outer.length ? outer : null,
			},
			node.content,
			node.marks,
		);
	});
	return new Slice(Fragment.fromArray(nodes), slice.openStart, slice.openEnd);
}

/**
 * `slice` as it is pasted in `view`: its inline, cell and row controls under ids the document
 * lacks, its nodes holding only what is a control, and without the verbatim properties checked
 * here that neither the document holds nor a copy, cut or drag in the editor took (`copied`). Plain
 * text (`plain`) takes the marks of where it lands, and a drag that moves content takes its
 * controls along: neither holds a copy of a control.
 */
export function pastedControlSlice(
	slice: Slice,
	view: EditorView | undefined,
	plain = false,
	copied: ReadonlySet<string> = new Set(),
): Slice {
	if (!view || view.dragging?.move) return slice;
	if (plain) return insideControls(slice, view.state.selection);
	const { doc, selection, storedMarks } = view.state;
	const spans = everyControlSpan(doc);
	const inDocument = new Set(spans.map((span) => span.control.id));
	const held = new Set(spans.flatMap((span) => sourcesOf(span.control)));
	/** `control` without those of its `fields` that come from elsewhere: the model is written. */
	const withOwnSources = (control: ContentControl, fields: readonly Verbatim[]): ContentControl => {
		const foreign = fields.filter((field) => {
			const source: unknown = control[field];
			return (
				source !== undefined &&
				!(typeof source === 'string' && (held.has(source) || copied.has(source)))
			);
		});
		if (!foreign.length) return control;
		const kept = { ...control };
		for (const field of foreign) delete kept[field];
		return kept;
	};
	// The inline controls pasted text joins: those whose mark text typed there would take. A
	// drag's selection is where it came from, not where it lands, so a dropped copy joins none.
	const landing = view.dragging
		? []
		: selection.empty
			? (storedMarks ?? selection.$from.marks())
			: (selection.$from.marksAcross(selection.$to) ?? []);
	const joined = new Set(
		landing.flatMap((mark) =>
			mark.type.name === 'contentControl' ? controlsOfMark(mark).map(({ id }) => id) : [],
		),
	);
	// A new id is new to the document and to the pasted content both.
	const taken = new Set(inDocument);
	slice.content.descendants((node) => {
		for (const { id } of controlsOf(node)) taken.add(id);
		for (const { id } of node.isInline ? [] : blockControlsOf(node)) taken.add(id);
		const id = (node.attrs.contentControl as ContentControl | null | undefined)?.id;
		const row = rowControlOf(node)?.id;
		for (const found of [id, row]) if (found) taken.add(found);
	});
	const renamed = new Map<string, string>();
	const withNewId = (control: ContentControl): ContentControl => {
		if (!inDocument.has(control.id)) return control;
		let id = renamed.get(control.id);
		if (!id) {
			id = freshControlId(taken);
			taken.add(id);
			renamed.set(control.id, id);
		}
		return { ...control, id };
	};
	if (!view.dragging) for (const { id } of blockControlsOf(selection.$from.parent)) joined.add(id);
	/** The control a pasted node holds, as it is taken. */
	const pastedControl = (
		value: unknown,
		level: ContentControl['level'],
	): ContentControl | undefined => {
		const control = controlFromValue(value, level);
		if (!control) return undefined;
		const kept = withOwnSources(control, VERBATIM);
		return level === 'block' && joined.has(kept.id) ? kept : withNewId(kept);
	};
	const inlineOf = (node: ProseMirrorNode): ProseMirrorNode => {
		const pasted = controlsOf(node);
		const chain = pasted.map((control) => {
			const kept = withOwnSources(control, INLINE);
			return joined.has(control.id) ? kept : withNewId(kept);
		});
		return chain.every((control, at) => control === pasted[at]) ? node : withControls(node, chain);
	};
	const nodeOf = (node: ProseMirrorNode): ProseMirrorNode => {
		if (node.isInline) return inlineOf(node);
		const content = fragmentOf(node.content);
		const holds = nodeControlOf(node);
		const pasted = holds?.value == null ? undefined : pastedControl(holds.value, holds.level);
		const changed = holds?.value != null && pasted !== holds.value;
		const around: unknown = node.attrs.outerContentControls;
		if (!changed && !around && content === node.content) return node;
		const attrs = changed ? attrsWithControl(node, pasted) : node.attrs;
		const outer =
			pasted && around
				? blockControlsOf(node)
						.slice(0, -1)
						.map((each) => pastedControl(each, 'block')!)
				: [];
		return node.type.create(
			around ? { ...attrs, outerContentControls: outer.length ? outer : null } : attrs,
			content,
			node.marks,
		);
	};
	const fragmentOf = (fragment: Fragment): Fragment => {
		const nodes: ProseMirrorNode[] = [];
		let changed = false;
		fragment.forEach((node) => {
			const next = nodeOf(node);
			changed ||= next !== node;
			nodes.push(next);
		});
		return changed ? Fragment.fromArray(nodes) : fragment;
	};
	const content = fragmentOf(slice.content);
	const pasted =
		content === slice.content ? slice : new Slice(content, slice.openStart, slice.openEnd);
	return view.dragging ? pasted : insideControls(pasted, selection);
}
