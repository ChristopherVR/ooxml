// The macros a legacy form field names (`w:entryMacro`, `w:exitMacro`): as the user moves from one
// field of a form protected for filling in to another, the exit macro of the first runs, then the
// entry macro of the second. This only says which: the document's macro session decides whether
// anything may run.
import type { DocumentProtection, FormField } from 'ooxml-core/docx';
import {
	formFieldBeside,
	formFieldOfNode,
	formTextResults,
	isFormsProtected,
} from 'ooxml-core/docx/ui';
import { isHistoryTransaction } from 'prosemirror-history';
import type { Node } from 'prosemirror-model';
import { Plugin, PluginKey, type Selection } from 'prosemirror-state';

/** Marks a transaction a macro made: what a macro selects or writes raises no event itself. */
export const MACRO_EDIT_META = 'dve-macro-edit';

interface Visit {
	/** The begin marker of the field the selection is in. */
	at?: number;
	field?: FormField;
	/** The macros of the last move, and a new number for each move that has some. */
	move: number;
	macros: readonly string[];
}

/** The field the selection is in, by its begin marker. */
function fieldAt(doc: Node, { from, to }: Selection): number | undefined {
	const beside = formFieldBeside(doc, from);
	if (beside !== undefined) return beside;
	return formTextResults(doc)
		.filter((result) => from >= result.from && to <= result.to)
		.at(-1)?.begin;
}

export function formFieldMacrosPlugin(
	protection: () => DocumentProtection | undefined,
	run: (names: readonly string[]) => void,
): Plugin {
	const key = new PluginKey<Visit>('dve-form-field-macros');
	return new Plugin<Visit>({
		key,
		state: {
			init: () => ({ move: 0, macros: [] }),
			apply(tr, visit, _old, state) {
				if (!tr.docChanged && !tr.selectionSet) return visit;
				const { move, macros } = visit;
				if (!isFormsProtected(protection())) return visit.field ? { move, macros } : visit;
				const at = fieldAt(state.doc, state.selection);
				const field = at === undefined ? undefined : formFieldOfNode(state.doc.nodeAt(at));
				const now = { ...(at !== undefined && field && { at, field }), move, macros };
				const left = visit.at === undefined ? undefined : tr.mapping.mapResult(visit.at);
				if (left?.pos === at && !left?.deleted) return now;
				// A macro's own move, a remote edit, or an undo or redo: the user did not move.
				if (tr.getMeta(MACRO_EDIT_META) || tr.getMeta('y-sync$') || isHistoryTransaction(tr))
					return now;
				const names = [
					// A field that is gone was not left.
					left && !left.deleted ? visit.field?.exitMacro : undefined,
					field?.entryMacro,
				].filter((name): name is string => Boolean(name));
				return names.length ? { ...now, move: move + 1, macros: names } : now;
			},
		},
		view: () => ({
			update(view, before) {
				const visit = key.getState(view.state);
				if (visit && view.editable && visit.move !== key.getState(before)?.move) run(visit.macros);
			},
		}),
	});
}
