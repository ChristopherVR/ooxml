// Inserting content controls: around the selected text, or with a placeholder (or a check box) at
// the caret, nested in the inline controls that hold it.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { TextSelection, type EditorState, type Transaction } from 'prosemirror-state';
import {
	canDeleteControl,
	canEditControlContent,
	checkboxState,
	withValue,
} from '../content-control-edit';
import {
	freshControlId,
	type ContentControl,
	type ContentControlKind,
} from '../content-control-model';
import {
	CONTROL_EDIT_META,
	type ControlEditScope,
	PLACEHOLDER_STYLE,
	placeholderChange,
	swapInline,
} from './content-control-commands';
import {
	markOfControls,
	controlsOf,
	controlsOfMark,
	controlSpans,
	everyControlSpan,
	setControls,
	type ControlSpan,
} from './content-control-spans';
import { markGenerated } from './generated-formatting';

/**
 * A new control id that no control in `doc` has, rows and tables included: Word uses signed 32-bit
 * integers.
 */
export const newControlId = (doc: ProseMirrorNode): string =>
	freshControlId(new Set(everyControlSpan(doc).map((span) => span.control.id)));

/** The kinds that hold text or one value, and no other control (ECMA-376 17.5.2). */
const PLAIN_KINDS: ReadonlySet<ContentControlKind> = new Set([
	'text',
	'checkbox',
	'dropDownList',
	'comboBox',
	'date',
	'picture',
	'equation',
]);

/**
 * The inline controls a new control goes in, outermost first: those of the text typed at the caret,
 * or those that hold the whole selection. One that holds only text, or shows its placeholder, is
 * left where it only ends or starts there, or is the whole selection.
 */
function controlsAround(state: EditorState, spans: readonly ControlSpan[]): readonly ControlSpan[] {
	const { from, to, empty, $from } = state.selection;
	const typed = new Set(
		empty
			? (state.storedMarks ?? $from.marks()).flatMap((mark) =>
					mark.type.name === 'contentControl' ? controlsOfMark(mark).map(({ id }) => id) : [],
				)
			: [],
	);
	const around = spans.filter(
		(span) =>
			span.level === 'inline' &&
			span.from <= from &&
			span.to >= to &&
			(!empty || (span.from < from && span.to > to) || typed.has(span.control.id)),
	);
	for (let own = around.at(-1); own; own = around.at(-1)) {
		const within = empty ? from > own.from && to < own.to : from > own.from || to < own.to;
		const closed = PLAIN_KINDS.has(own.control.kind);
		if (within || (!closed && !(empty && own.control.showingPlaceholder))) break;
		around.pop();
	}
	return around;
}

/** A new control goes past the locks, which its place was checked for, not past forms protection. */
export const NEW_CONTROL: ControlEditScope = { steps: 'all', forms: false };

export interface Place {
	from: number;
	to: number;
	chain: readonly ContentControl[];
	/** The placeholder of the control around it goes. */
	overPlaceholder?: true;
}

/**
 * Where a new control goes for the selection: in the controls around it, over a placeholder that
 * one of them shows. Undefined where no control can be put: in one that holds only text or a value,
 * or whose content is locked, and for several selected ranges.
 */
export function placeForControl(state: EditorState): Place | undefined {
	const { from, to, ranges } = state.selection;
	// Several ranges would all be replaced, and only the first is looked at here.
	if (ranges.length > 1) return undefined;
	const around = controlsAround(state, controlSpans(state.doc));
	const chain = around.map((span) => span.control);
	const locked = [
		...around,
		...everyControlSpan(state.doc).filter(
			(span) => span.level !== 'inline' && span.from <= from && span.to >= to,
		),
	].some((span) => !canEditControlContent(span.control));
	if (locked || chain.some(({ kind }) => PLAIN_KINDS.has(kind))) return undefined;
	const shown = around.at(-1);
	if (!shown?.control.showingPlaceholder) return { from, to, chain };
	return {
		from: shown.from,
		to: shown.to,
		chain: [...chain.slice(0, -1), withValue(shown.control)],
		overPlaceholder: true,
	};
}

/** Whether replacing `from` to `to` would delete a control that may not be deleted. */
export const deletesLocked = (state: EditorState, from: number, to: number): boolean =>
	from < to &&
	everyControlSpan(state.doc).some(
		(span) => span.from >= from && span.to <= to && !canDeleteControl(span.control),
	);

/** Puts `control` around the text `from` to `to`, inside `chain` and around the controls in it. */
function wrapText(
	state: EditorState,
	from: number,
	to: number,
	chain: readonly ContentControl[],
	control: ContentControl,
): Transaction | undefined {
	const tr = state.tr;
	const inside = controlSpans(state.doc).filter(
		(span) =>
			span.level === 'inline' &&
			span.from < to &&
			span.to > from &&
			!chain.some(({ id }) => id === span.control.id),
	);
	// A control only partly selected would be cut in two, and a text control holds no other.
	if (inside.some((span) => span.from < from || span.to > to)) return undefined;
	if (inside.length && PLAIN_KINDS.has(control.kind)) return undefined;
	state.doc.nodesBetween(from, to, (node, pos) => {
		if (!node.isInline) return true;
		const nested = controlsOf(node).slice(chain.length);
		setControls(tr, node, pos, [...chain, control, ...nested], from, to);
		return false;
	});
	return tr;
}

export interface NewControlOptions {
	alias?: string;
	tag?: string;
	items?: { display: string; value: string }[];
	dateFormat?: string;
}

/** Insert > Content Control: wraps the selected text, or inserts a placeholder (or a checkbox). */
export function insertContentControl(
	state: EditorState,
	kind: ContentControlKind,
	options: NewControlOptions = {},
): Transaction | undefined {
	if (!state.schema.marks.contentControl) return undefined;
	const { selection } = state;
	const base: ContentControl = {
		id: newControlId(state.doc),
		level: 'inline',
		kind,
		...(options.alias ? { alias: options.alias } : {}),
		...(options.tag ? { tag: options.tag } : {}),
		...(options.items ? { items: options.items } : {}),
		...(kind === 'date'
			? { dateFormat: options.dateFormat ?? 'M/d/yyyy', dateLocale: 'en-US' }
			: {}),
	};
	const place = placeForControl(state);
	if (!place) return undefined;
	const { from, to, chain } = place;
	const wrapsText =
		!selection.empty && !place.overPlaceholder && (kind === 'richText' || kind === 'text');
	if (wrapsText)
		return wrapText(state, from, to, chain, base)?.setMeta(CONTROL_EDIT_META, NEW_CONTROL);
	if (!place.overPlaceholder && deletesLocked(state, from, to)) return undefined;
	const change =
		kind === 'checkbox'
			? checkboxState({ ...base, checked: false }, false)
			: placeholderChange(base);
	const marks = [markOfControls(state.schema, [...chain, change.control])!];
	if (kind !== 'checkbox' && state.schema.marks.characterStyle)
		marks.push(state.schema.marks.characterStyle.create({ id: PLACEHOLDER_STYLE }));
	if (change.font && state.schema.marks.font)
		marks.push(state.schema.marks.font.create({ family: change.font, size: null, color: null }));
	const text = state.schema.text(change.text, marks);
	const tr = markGenerated(state.tr, text);
	if (place.overPlaceholder) swapInline(tr, from, to, text);
	else tr.replaceSelectionWith(text, false);
	// Word selects a new control's placeholder, so the first typed character replaces it.
	if (kind !== 'checkbox')
		tr.setSelection(TextSelection.create(tr.doc, from, from + change.text.length));
	return tr.setMeta(CONTROL_EDIT_META, NEW_CONTROL);
}

/**
 * Inserts a ready-made inline control (a Quick Parts document property): its value as text, or its
 * placeholder while `value` is empty. The selection is replaced, as for any inserted control.
 */
export function insertBoundControl(
	state: EditorState,
	control: ContentControl,
	value: string,
	placeholder: string,
): Transaction | undefined {
	if (!state.schema.marks.contentControl) return undefined;
	const filled = value
		? { control: { ...control, showingPlaceholder: false }, text: value }
		: placeholderChange({ ...control, placeholderText: placeholder });
	const place = placeForControl(state);
	if (!place) return undefined;
	const { from, to, overPlaceholder } = place;
	if (!overPlaceholder && deletesLocked(state, from, to)) return undefined;
	const marks = [markOfControls(state.schema, [...place.chain, filled.control])!];
	if (!value && state.schema.marks.characterStyle)
		marks.push(state.schema.marks.characterStyle.create({ id: PLACEHOLDER_STYLE }));
	const text = state.schema.text(filled.text, marks);
	const tr = markGenerated(state.tr, text);
	if (overPlaceholder) {
		swapInline(tr, from, to, text);
		tr.setSelection(TextSelection.create(tr.doc, from + text.nodeSize));
	} else tr.replaceSelectionWith(text, false);
	return tr.setMeta(CONTROL_EDIT_META, NEW_CONTROL);
}
