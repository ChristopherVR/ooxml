// Typing over and deleting several selected ranges (every match of a search, the cells of a column)
// where some are in content controls: each control follows the rules it has for one range.
import { Slice } from 'prosemirror-model';
import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import {
	CONTROL_EDIT_META,
	deleteToPlaceholder,
	inputControlAt,
	pasteInCell,
	type ControlEditScope,
	typeOverPlaceholder,
} from './content-control-commands';
import { controlSpans, type ControlSpan } from './content-control-spans';
import { carryGenerated } from './generated-formatting';

interface Range {
	from: number;
	to: number;
}

/** Each range with the controls it touches, in one pass over both. */
function withControls(ranges: readonly Range[], spans: readonly ControlSpan[]) {
	const ordered = [...spans].sort((a, b) => a.from - b.from);
	let next = 0;
	let near: ControlSpan[] = [];
	return ranges.map((range) => {
		while (next < ordered.length && ordered[next]!.from <= range.to) near.push(ordered[next++]!);
		near = near.filter(({ to }) => to >= range.from);
		// In document order again, a control before those nested in it.
		return { range, near: spans.length > 1 ? spansInOrder(near) : near };
	});
}

const spansInOrder = (spans: readonly ControlSpan[]): ControlSpan[] =>
	[...spans].sort((a, b) => a.from - b.from || b.to - a.to);

/** Whether typing over `range` would leave a check box or list with other text. */
const altersChoice = ({ from, to }: Range, near: readonly ControlSpan[]): boolean =>
	near.some(
		(span) =>
			(span.control.kind === 'checkbox' || span.control.kind === 'dropDownList') &&
			from < span.to &&
			to > span.from &&
			(from >= span.from || to < span.to),
	);

/** `doc` with only `range` selected, and no plugins: the edits made of it are put in one. */
const selecting = (doc: Transaction['doc'], { from, to }: Range): EditorState =>
	EditorState.create({
		doc,
		selection: TextSelection.between(doc.resolve(from), doc.resolve(to)),
	});

/** Adds the steps of `edit` to `tr`; `own` takes those of a control's own edit. */
function append(tr: Transaction, edit: Transaction, own?: Set<number>): void {
	for (let step = 0; own && step < edit.steps.length; step++) own.add(tr.steps.length + step);
	for (const step of edit.steps) tr.step(step);
	carryGenerated(edit, tr);
}

/**
 * Types or pastes `content` over the selected ranges, or deletes them when it is empty text: it goes
 * in the first and the others are emptied, as in an ordinary edit, but a control that loses all its
 * text shows its placeholder again and one that shows it already keeps it. `'blocked'` where new
 * content would change a check box or list; undefined when ordinary editing does. Only the steps that
 * are a control's own edit go past the locks and forms protection: the guards judge the others, and
 * refuse the whole edit for one of them.
 */
export function editControlRanges(
	state: EditorState,
	content: string | Slice,
): Transaction | 'blocked' | undefined {
	const spans = controlSpans(state.doc);
	if (!spans.length) return undefined;
	const ranges = state.selection.ranges
		.map(({ $from, $to }) => ({ from: $from.pos, to: $to.pos }))
		.sort((a, b) => a.from - b.from);
	const placed = withControls(ranges, spans);
	const adds = typeof content !== 'string' || content !== '';
	if (adds && placed.some(({ range, near }) => altersChoice(range, near))) return 'blocked';
	const own = new Set<Range>();
	const kept = new Set<Range>();
	for (const { range, near } of placed) {
		const span = range.from < range.to ? inputControlAt(near, range.from) : undefined;
		if (!span || range.from < span.from || range.to > span.to) continue;
		if (span.control.showingPlaceholder) (adds && range === ranges[0] ? own : kept).add(range);
		else if (
			!(adds && range === ranges[0]) &&
			deleteToPlaceholder(selecting(state.doc, range), 'forward')
		)
			own.add(range);
	}
	if (!own.size && !kept.size) return undefined;
	const tr = state.tr;
	const [first] = ranges;
	for (const range of [...ranges].reverse())
		if (range.from < range.to && !own.has(range) && !kept.has(range) && !(adds && range === first))
			tr.replaceRange(range.from, range.to, Slice.empty);
	const exempt = new Set<number>();
	const ordinary = tr.mapping.slice(0);
	const now = ({ from, to }: Range): Range => {
		const start = ordinary.map(from, 1);
		return { from: start, to: Math.max(start, ordinary.map(to, -1)) };
	};
	for (const range of [...own].reverse()) {
		if (adds && range === first) continue;
		const edit = deleteToPlaceholder(selecting(tr.doc, now(range)), 'forward');
		if (edit) append(tr, edit, exempt);
	}
	const start = now(first!);
	const target = selecting(tr.doc, start);
	if (adds) {
		const text = typeof content === 'string';
		const placed = text
			? typeOverPlaceholder(target, start.from, content, start.to)
			: pasteInCell(target, content);
		if (placed === 'blocked') return 'blocked';
		const ordinaryEdit = () =>
			text ? target.tr.insertText(content) : target.tr.replaceSelection(content);
		const edit = placed ?? ordinaryEdit();
		append(tr, edit, placed?.getMeta(CONTROL_EDIT_META) ? exempt : undefined);
		tr.setSelection(TextSelection.near(tr.doc.resolve(edit.selection.to), -1));
	} else tr.setSelection(TextSelection.near(tr.doc.resolve(start.from)));
	const scope: ControlEditScope = { steps: exempt };
	return tr.setMeta(CONTROL_EDIT_META, scope).scrollIntoView();
}
