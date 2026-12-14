import type { Command, EditorState } from 'prosemirror-state';
import type { Node, Mark } from 'prosemirror-model';
import type { TextRun } from '../model';
import { DIRECT_RUN_PROPERTY_KEYS } from '../run-formatting';
import { inlineNodeRun } from './run-adapter';
import { marksForRun } from './run-marks';
import {
	RUN_FORMAT_MARKS,
	hasInlineRunAttributes,
	setInlineRunFormatting,
} from './inline-formatting';

export type RunFormattingPatch = {
	[K in (typeof DIRECT_RUN_PROPERTY_KEYS)[number]]?: TextRun[K] | undefined;
};

function patchedRun(node: Node, patch: RunFormattingPatch): TextRun | undefined {
	const run = inlineNodeRun(node);
	if (!run) return undefined;
	const properties = run as unknown as Record<string, unknown>;
	for (const [key, value] of Object.entries(patch)) {
		if (value === undefined) delete properties[key];
		else properties[key] = value;
	}
	return run;
}

const formattingMarks = (node: Node, run: TextRun): Mark[] =>
	marksForRun(run, node.type.schema).filter((mark) => RUN_FORMAT_MARKS.has(mark.type.name));

type RunFormattingPatchAt = (
	state: EditorState,
	node: Node,
	parent: Node,
	position: number,
) => RunFormattingPatch | undefined;

/** Applies direct formatting in one transaction; a callback can vary the patch per run. */
export function applyRunFormattingPatch(patch: RunFormattingPatch | RunFormattingPatchAt): Command {
	const patchAt = typeof patch === 'function' ? patch : () => patch;
	return (state, dispatch, view) => {
		if (view && !view.editable) return false;
		if (!dispatch) return true;
		const tr = state.tr;
		const { selection } = state;
		if (selection.empty) {
			const marks = state.storedMarks ?? selection.$from.marks();
			const node = state.schema.text('x', marks);
			const piece = patchAt(state, node, selection.$from.parent, selection.from);
			const run = piece && patchedRun(node, piece);
			if (!run) return true;
			dispatch(
				tr.setStoredMarks([
					...marks.filter((mark) => !RUN_FORMAT_MARKS.has(mark.type.name)),
					...formattingMarks(node, run),
				]),
			);
			return true;
		}
		for (const { $from, $to } of selection.ranges) {
			if ($from.pos === $to.pos) continue;
			state.doc.nodesBetween($from.pos, $to.pos, (node, pos, parent) => {
				if (!node.isInline || node.type.name === 'equation' || !parent) return;
				const piece = patchAt(state, node, parent, pos);
				const run = piece && patchedRun(node, piece);
				if (!run) return;
				if (hasInlineRunAttributes(node)) {
					setInlineRunFormatting(tr, pos, run);
					return;
				}
				const from = Math.max(pos, $from.pos);
				const to = Math.min(pos + node.nodeSize, $to.pos);
				for (const mark of node.marks)
					if (RUN_FORMAT_MARKS.has(mark.type.name)) tr.removeMark(from, to, mark);
				for (const mark of formattingMarks(node, run)) tr.addMark(from, to, mark);
			});
		}
		if (tr.docChanged) dispatch(tr);
		return true;
	};
}

/** Clears modeled direct run properties while preserving links, fields, comments and revisions. */
export const clearDirectRunFormatting = applyRunFormattingPatch(
	Object.fromEntries(DIRECT_RUN_PROPERTY_KEYS.map((key) => [key, undefined])) as RunFormattingPatch,
);
