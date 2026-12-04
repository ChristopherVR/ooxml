import { Plugin } from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { formattingRevision, paragraphFormattingRevision, inlineNodeRun } from 'ooxml-core/docx/ui';
import { isRunHiddenForReview } from 'ooxml-core/docx';
import { decorationsWithin } from './decoration-ranges';
import { blockRangeEdit, incrementalBlockLimit, textblockEdit } from './textblock-edit';
import { createDecorationSet, removeDecorations } from './decoration-tree';

/**
 * All Markup shows insertions/deletions as authored (default CSS from schema.ts's marks).
 * No Markup (final) hides deleted text and shows insertions unmarked, matching the resulting document.
 * Original hides inserted text and shows deletions unmarked. Style plugins project prior run and
 * paragraph formatting; structural revision display still needs implementation.
 * Simple Markup is approximated as No Markup with a change indicator; per-line change bars are not
 * implemented, so it is visually identical to No Markup today (see docs/parity-roadmap.md).
 */
export type { ReviewDisplayMode } from 'ooxml-core/docx';
import type { ReviewDisplayMode } from 'ooxml-core/docx';

type Node = import('prosemirror-model').Node;

/** A review decoration as plain data, so a block's can be kept and placed again. */
interface ReviewMark {
	from: number;
	to: number;
	node: boolean;
	className: string;
}

/** The review marks of one node at `pos`: format markup and runs the mode hides. */
function markNode(node: Node, pos: number, mode: ReviewDisplayMode, marks: ReviewMark[]): void {
	const end = pos + node.nodeSize;
	if (mode === 'all' && paragraphFormattingRevision(node))
		marks.push({ from: pos, to: end, node: true, className: 'dve-revision-format-markup' });
	if (!node.isInline) return;
	const run = inlineNodeRun(node);
	if (
		mode === 'all' &&
		(formattingRevision(node) ||
			run?.formatRevision?.kind === 'formatChange' ||
			run?.revision?.kind === 'formatChange')
	)
		marks.push({ from: pos, to: end, node: false, className: 'dve-revision-format-markup' });
	if (run && isRunHiddenForReview(run, mode))
		marks.push({ from: pos, to: end, node: false, className: 'dve-revision-hidden' });
}

/** The marks inside `parent`, whose content starts at `start`. */
function markContent(parent: Node, start: number, mode: ReviewDisplayMode): ReviewMark[] {
	const marks: ReviewMark[] = [];
	parent.descendants((node, offset) => markNode(node, start + offset, mode, marks));
	return marks;
}

// Each top-level block's marks per mode, from the block's start: a paragraph split or join
// rebuilds the set but reads only the blocks it created.
const blockMarks = new Map<ReviewDisplayMode, WeakMap<Node, ReviewMark[]>>();

function marksOfBlock(block: Node, mode: ReviewDisplayMode): ReviewMark[] {
	let blocks = blockMarks.get(mode);
	if (!blocks) blockMarks.set(mode, (blocks = new WeakMap()));
	let marks = blocks.get(block);
	if (!marks) {
		marks = [];
		markNode(block, 0, mode, marks);
		marks.push(...markContent(block, 1, mode));
		blocks.set(block, marks);
	}
	return marks;
}

function place(marks: readonly ReviewMark[], offset: number, decorations: Decoration[]): void {
	for (const { from, to, node, className } of marks)
		decorations.push(
			(node ? Decoration.node : Decoration.inline)(from + offset, to + offset, {
				class: className,
			}),
		);
}

/** Hides insertion or deletion runs via decorations rather than mutating the document. */
export function reviewDisplayPlugin(getMode: () => ReviewDisplayMode): Plugin {
	let cachedDoc: Node | undefined;
	let cachedMode: ReviewDisplayMode | undefined;
	let cachedDecorations: DecorationSet | null | undefined;
	return new Plugin({
		props: {
			attributes: () => ({ 'data-review-display': getMode() }),
			decorations(state) {
				const mode = getMode();
				if (state.doc === cachedDoc && mode === cachedMode) return cachedDecorations;
				const decorations: Decoration[] = [];
				// An edit inside one paragraph redecorates only that paragraph's content; the paragraph's
				// own markup depends on its attributes, which such an edit keeps.
				const edit = cachedDoc && mode === cachedMode ? textblockEdit(cachedDoc, state.doc) : null;
				const range =
					!edit && cachedDoc && mode === cachedMode
						? blockRangeEdit(cachedDoc, state.doc, incrementalBlockLimit(state.doc))
						: null;
				if (edit) {
					const start = edit.pos + 1;
					place(markContent(edit.after, start, mode), 0, decorations);
					const previous = cachedDecorations ?? DecorationSet.empty;
					const stale = decorationsWithin(previous, start, edit.pos + edit.before.nodeSize - 1);
					cachedDecorations = previous
						.remove(stale)
						.map(edit.map, state.doc)
						.add(state.doc, decorations);
				} else if (range) {
					// A split, join or paste reads only the blocks it replaced.
					let offset = range.from;
					for (let index = range.fromIndex; index < range.toIndexAfter; index++) {
						const block = state.doc.child(index);
						place(marksOfBlock(block, mode), offset, decorations);
						offset += block.nodeSize;
					}
					const previous = cachedDecorations ?? DecorationSet.empty;
					const stale = decorationsWithin(previous, range.from, range.toBefore);
					const next = removeDecorations(previous, stale)
						.map(range.map, state.doc)
						.add(state.doc, decorations);
					cachedDecorations = next === DecorationSet.empty ? null : next;
				} else {
					state.doc.forEach((block, offset) =>
						place(marksOfBlock(block, mode), offset, decorations),
					);
					cachedDecorations = decorations.length
						? createDecorationSet(state.doc, decorations)
						: null;
				}
				cachedDoc = state.doc;
				cachedMode = mode;
				return cachedDecorations;
			},
		},
	});
}
