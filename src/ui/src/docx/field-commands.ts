/**
 * Word's field commands on the body: Update Field (F9), Toggle Field Codes (Shift+F9 for the
 * selected fields, Alt+F9 for all), Lock Fields (Ctrl+F11), Unlock Fields (Ctrl+Shift+F11) and
 * Unlink Fields (Ctrl+Shift+F9). A field showing its code draws `{ PAGE \* MERGEFORMAT }` in place
 * of its result, here and on the Print Layout pages; that is a view setting, never saved.
 */
import {
	editorFields,
	fieldsInRange,
	setFieldsLocked,
	unlinkFields,
	type EditorField,
} from 'ooxml-core/docx/ui';
import { fieldCodeKey, type FieldCodeDisplay } from 'ooxml-core/docx/layout';
import { closeHistory } from 'prosemirror-history';
import { keymap } from 'prosemirror-keymap';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import { Decoration, DecorationSet, type EditorView } from 'prosemirror-view';

/** Which fields show their codes: all of them (Alt+F9), with those toggled one by one inverted. */
interface FieldCodeState {
	all: boolean;
	/** The starts of the fields Shift+F9 toggled, mapped through every edit. */
	toggled: readonly number[];
	decorations: DecorationSet;
	/** Counts the toggles, so a view can tell when what shows changed. */
	version: number;
}

type FieldCodeMeta = { all: boolean; toggled: readonly number[] };

export const fieldCodesKey = new PluginKey<FieldCodeState>('dve-field-codes');

/** The fields of the selection, as Word's field commands take them. */
export function selectedFields(state: EditorState): EditorField[] {
	const { from, to } = state.selection;
	return fieldsInRange(editorFields(state.doc), from, to);
}

const showsCode = (display: FieldCodeMeta, field: EditorField) =>
	display.all !== display.toggled.includes(field.from);

function codeText(text: string): HTMLElement {
	const span = document.createElement('span');
	span.className = 'dve-field-code-text';
	span.textContent = text;
	return span;
}

/** The decorations that draw each field showing its code as `{ code }`, its result hidden. */
function codeDecorations(doc: ProseMirrorNode, display: FieldCodeMeta): DecorationSet {
	if (!display.all && !display.toggled.length) return DecorationSet.empty;
	const fields = editorFields(doc);
	const hidden = (field: EditorField): boolean => {
		for (let at = field.parent; at !== undefined; at = fields[at]?.parent) {
			const outer = fields[at]!;
			if (showsCode(display, outer) && outer.result && field.from >= outer.result.from)
				if (field.to <= outer.result.to) return true;
		}
		return false;
	};
	const found: Decoration[] = [];
	for (const field of fields) {
		if (!showsCode(display, field) || hidden(field)) continue;
		if (field.simple) {
			found.push(
				Decoration.widget(field.from, () => codeText(`{ ${field.instr} }`), {
					side: -1,
					key: `field-code:${field.from}:${field.instr}`,
				}),
				Decoration.inline(field.from, field.to, { class: 'dve-field-code-hidden' }),
			);
			continue;
		}
		found.push(Decoration.node(field.from, field.from + 1, { class: 'dve-field-code-open' }));
		for (const at of field.codes)
			found.push(Decoration.node(at, at + 1, { class: 'dve-field-code' }));
		if (field.result && field.result.from < field.result.to)
			found.push(
				Decoration.inline(field.result.from, field.result.to, { class: 'dve-field-code-hidden' }),
			);
		if (doc.nodeAt(field.to - 1)?.attrs.kind === 'end')
			found.push(Decoration.node(field.to - 1, field.to, { class: 'dve-field-code-close' }));
	}
	return DecorationSet.create(doc, found);
}

function fieldCodesPlugin(onDisplayChange: () => void): Plugin<FieldCodeState> {
	return new Plugin<FieldCodeState>({
		key: fieldCodesKey,
		state: {
			init: () => ({ all: false, toggled: [], decorations: DecorationSet.empty, version: 0 }),
			apply(tr, value, _old, state) {
				const meta = tr.getMeta(fieldCodesKey) as FieldCodeMeta | undefined;
				if (!meta && !tr.docChanged) return value;
				const display = meta ?? {
					all: value.all,
					toggled: value.toggled.flatMap((pos) => {
						const mapped = tr.mapping.mapResult(pos, 1);
						return mapped.deleted ? [] : [mapped.pos];
					}),
				};
				return {
					...display,
					decorations: codeDecorations(state.doc, display),
					version: value.version + (meta ? 1 : 0),
				};
			},
		},
		props: { decorations: (state) => fieldCodesKey.getState(state)?.decorations },
		view: () => ({
			update(view, previous) {
				const before = fieldCodesKey.getState(previous);
				const after = fieldCodesKey.getState(view.state);
				if (before && after && before.version !== after.version) onDisplayChange();
			},
		}),
	});
}

/**
 * Toggle Field Codes: with `all` (Alt+F9), every field shows its code or every field its result;
 * else (Shift+F9) the fields of the selection switch between their code and their result.
 */
export function toggleFieldCodes(view: EditorView, all: boolean): boolean {
	const current = fieldCodesKey.getState(view.state);
	if (!current) return false;
	let meta: FieldCodeMeta;
	if (all) meta = { all: !current.all, toggled: [] };
	else {
		const starts = selectedFields(view.state).map((field) => field.from);
		if (!starts.length) return false;
		// The selection's fields take the opposite of what the first of them shows.
		const show = !(current.all !== current.toggled.includes(starts[0]!));
		const toggled = new Set(current.toggled);
		for (const start of starts)
			if (show === current.all) toggled.delete(start);
			else toggled.add(start);
		meta = { all: current.all, toggled: [...toggled] };
	}
	view.dispatch(view.state.tr.setMeta(fieldCodesKey, meta).setMeta('addToHistory', false));
	return true;
}

/** The fields showing their codes, keyed for the layout by paragraph and source offset. */
export function fieldCodeDisplay(state: EditorState | undefined): FieldCodeDisplay | undefined {
	const current = state && fieldCodesKey.getState(state);
	if (!current || (!current.all && !current.toggled.length)) return undefined;
	const toggled = new Set<string>();
	for (const pos of current.toggled) {
		const $pos = state.doc.resolve(pos);
		const id = $pos.parent.attrs.id;
		if ($pos.parent.isTextblock && id) toggled.add(fieldCodeKey(String(id), pos - $pos.start()));
	}
	return { all: current.all, toggled };
}

/** Lock Fields (Ctrl+F11) or Unlock Fields (Ctrl+Shift+F11) for the selection's fields. */
export function lockSelectedFields(view: EditorView, locked: boolean): boolean {
	if (!view.editable) return false;
	const tr = view.state.tr;
	if (!setFieldsLocked(tr, selectedFields(view.state), locked)) return false;
	view.dispatch(closeHistory(tr));
	return true;
}

/** Unlink Fields (Ctrl+Shift+F9): the selection's fields become their results, as plain text. */
export function unlinkSelectedFields(view: EditorView): boolean {
	if (!view.editable) return false;
	const tr = view.state.tr;
	if (!unlinkFields(tr, selectedFields(view.state))) return false;
	view.dispatch(closeHistory(tr).scrollIntoView());
	return true;
}

/** What the field keys need from the editor. */
export interface FieldCommandHost {
	/** Update Field for `fields`, or for the whole body when undefined. */
	update(view: EditorView, fields?: readonly EditorField[]): void;
	/** The Print Layout pages draw again, as when a field's code shows or hides. */
	relayout(): void;
}

/** F9 with the whole document selected updates every field, as Word's Ctrl+A, F9 does. */
function updateSelected(host: FieldCommandHost, view: EditorView): boolean {
	if (!view.editable) return false;
	const { from, to } = view.state.selection;
	const whole = from <= 1 && to >= view.state.doc.content.size - 1;
	const fields = whole ? undefined : selectedFields(view.state);
	if (fields && !fields.length) return false;
	host.update(view, fields);
	return true;
}

/** The field keys and the drawing of field codes, for the body editor. */
export function fieldPlugins(host: FieldCommandHost): Plugin[] {
	return [
		fieldCodesPlugin(() => host.relayout()),
		keymap({
			F9: (_state, _dispatch, view) => (view ? updateSelected(host, view) : false),
			'Shift-F9': (_state, _dispatch, view) => (view ? toggleFieldCodes(view, false) : false),
			'Alt-F9': (_state, _dispatch, view) => (view ? toggleFieldCodes(view, true) : false),
			'Mod-F11': (_state, _dispatch, view) => (view ? lockSelectedFields(view, true) : false),
			'Shift-Mod-F11': (_state, _dispatch, view) =>
				view ? lockSelectedFields(view, false) : false,
			'Shift-Mod-F9': (_state, _dispatch, view) => (view ? unlinkSelectedFields(view) : false),
		}),
	];
}
