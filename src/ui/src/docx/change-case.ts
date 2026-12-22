import { SelectionRange, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { WORD, transformCase, type CaseMode } from 'ooxml-core/docx';
import { MatchSelection, matchSelection } from './match-selection';
import { schema } from './schema';
import { fromRanges } from './table-cell-selection';

export type { CaseMode } from 'ooxml-core/docx';

interface Range {
	from: number;
	to: number;
}

/** The selected ranges, or with a caret the word around it (as Word does); empty without one. */
function targetRanges(view: EditorView): Range[] {
	const { empty, $from, ranges } = view.state.selection;
	if (!empty) return ranges.map(({ $from: from, $to }) => ({ from: from.pos, to: $to.pos }));
	const parent = $from.parent;
	if (!parent.isTextblock) return [];
	const text = parent.textBetween(0, parent.content.size, undefined, '￼');
	let start = $from.parentOffset;
	let end = start;
	while (start > 0 && WORD.test(text[start - 1] ?? '')) start--;
	while (end < text.length && WORD.test(text[end] ?? '')) end++;
	if (start === end) return [];
	const base = $from.start();
	return [{ from: base + start, to: base + end }];
}

/** Rewrites the case of the selected text, keeping each run's marks. Returns false when nothing changed. */
export function changeCase(view: EditorView, mode: CaseMode): boolean {
	if (!view.editable) return false;
	const edits: Array<{
		from: number;
		to: number;
		text: string;
		marks: readonly import('prosemirror-model').Mark[];
	}> = [];
	// Where each range is once the edits are made, counted along: a map per edit for every range would
	// take the square of the matches.
	const kept: Range[] = [];
	let grown = 0;
	for (const range of targetRanges(view).sort((a, b) => a.from - b.from)) {
		let sentenceStart = true;
		const start = range.from + grown;
		view.state.doc.nodesBetween(range.from, range.to, (node, pos) => {
			if (node.isTextblock) sentenceStart = true;
			// Text deleted with Track Changes is no longer the document's.
			if (!node.isText || node.marks.some((mark) => mark.type.name === 'deletion')) return;
			const from = Math.max(pos, range.from);
			const to = Math.min(pos + node.nodeSize, range.to);
			const slice = node.text!.slice(from - pos, to - pos);
			const text = transformCase(slice, mode, sentenceStart);
			sentenceStart = /[.!?]\s*$/.test(slice);
			if (text === slice) return;
			edits.push({ from, to, text, marks: node.marks });
			grown += text.length - slice.length;
		});
		kept.push({ from: start, to: range.to + grown });
	}
	if (!edits.length) return false;
	let tr = view.state.tr;
	for (const edit of edits.sort((a, b) => b.from - a.from))
		tr = tr.replaceWith(edit.from, edit.to, schema.text(edit.text, edit.marks));
	const { from, to, empty, ranges } = view.state.selection;
	// Several ranges (matches, or the cells of a column) stay selected, their edges around the edits.
	if (ranges.length > 1) {
		view.dispatch(
			tr.setSelection(
				view.state.selection instanceof MatchSelection
					? matchSelection(tr.doc, kept)
					: fromRanges(
							kept.map(
								(range) => new SelectionRange(tr.doc.resolve(range.from), tr.doc.resolve(range.to)),
							),
							tr.doc,
						),
			),
		);
		return true;
	}
	const caret = Math.min(from, tr.doc.content.size);
	view.dispatch(
		tr.setSelection(
			TextSelection.create(
				tr.doc,
				empty ? caret : tr.mapping.map(from, -1),
				empty ? caret : tr.mapping.map(to, 1),
			),
		),
	);
	return true;
}
