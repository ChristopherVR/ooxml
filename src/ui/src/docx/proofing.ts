/**
 * Review > Spelling, Thesaurus and Translate over the text being edited, through the services the
 * host supplied (`customization.proofing`). Loaded when one of them is first used.
 */
import { TextSelection } from 'prosemirror-state';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { EditorCore } from './editor-core';
import {
	openCustomDictionary,
	openSpelling,
	openThesaurus,
	openTranslate,
	type ProofingDialogContext,
	type ProofingSource,
	type SpellingDocument,
	type SpellingSpot,
} from '../proofing';
import { closeHistory } from 'prosemirror-history';

export type WordProofingCommand = 'spelling' | 'thesaurus' | 'translate' | 'dictionary';

/** Stands for whatever is not text to check: a picture, a field, deleted or excluded text. */
const GAP = '\uFFFC';

/** Text Word leaves out of the check: `w:noProof` runs and tracked deletions. */
const excluded = (node: ProseMirrorNode): boolean =>
	node.marks.some(
		({ type, attrs }) =>
			type.name === 'deletion' ||
			(type.name === 'runProperties' && (attrs.props as { noProof?: boolean } | null)?.noProof),
	);

/** A paragraph's text, one character for each position inside it. */
function checkedText(block: ProseMirrorNode): string {
	let text = '';
	block.descendants((node, pos) => {
		if (!node.isText || excluded(node)) return;
		text = text.padEnd(pos, GAP) + node.text!;
	});
	return text;
}

/** The view's paragraphs, starting with the one the caret is in. */
class ViewSpelling implements SpellingDocument {
	/** The paragraph each number stands for; it follows the paragraph through this dialog's edits. */
	readonly #blocks: ProseMirrorNode[] = [];
	#positions = new Map<ProseMirrorNode, number>();
	#doc: ProseMirrorNode | undefined;

	constructor(private readonly view: EditorView) {
		const positions = [...this.#places()];
		const from = view.state.selection.from;
		const first = Math.max(
			0,
			positions.findIndex(([block, pos]) => pos + block.nodeSize > from),
		);
		for (const [block] of [...positions.slice(first), ...positions.slice(0, first)])
			this.#blocks.push(block);
	}

	/** Where each paragraph is now. A document's unchanged paragraphs stay the same objects. */
	#places(): Map<ProseMirrorNode, number> {
		const { doc } = this.view.state;
		if (doc !== this.#doc) {
			this.#doc = doc;
			this.#positions = new Map();
			doc.descendants((node, pos) => {
				if (!node.isTextblock) return true;
				this.#positions.set(node, pos);
				return false;
			});
		}
		return this.#positions;
	}

	get size(): number {
		return this.#blocks.length;
	}
	get canEdit(): boolean {
		return this.view.editable;
	}

	text(piece: number): string | undefined {
		const block = this.#blocks[piece];
		return block && this.#places().has(block) ? checkedText(block) : undefined;
	}

	/** The document range of a spot. */
	#range({ piece, start, end }: SpellingSpot): [number, number] | undefined {
		const block = this.#blocks[piece];
		const pos = block && this.#places().get(block);
		return pos === undefined ? undefined : [pos + 1 + start, pos + 1 + end];
	}

	reveal(spot: SpellingSpot): void {
		const range = this.#range(spot);
		if (!range) return;
		const { tr, doc } = this.view.state;
		this.view.dispatch(tr.setSelection(TextSelection.create(doc, ...range)).scrollIntoView());
	}

	replace(spots: readonly SpellingSpot[], value: string): void {
		const { state } = this.view;
		const ranges = spots
			.flatMap((spot) => {
				const range = this.#range(spot);
				return range ? [range] : [];
			})
			.sort((a, b) => b[0] - a[0]);
		const before = [...this.#places().keys()];
		const tr = closeHistory(state.tr);
		for (const [from, to] of ranges) tr.insertText(value, from, to);
		if (!tr.docChanged) return;
		this.view.dispatch(tr);
		// Track Changes may have rewritten the edit, but no replacement adds or removes a paragraph.
		const after = [...this.#places().keys()];
		if (after.length !== before.length) return;
		const now = new Map(before.map((block, index) => [block, after[index]!]));
		this.#blocks.forEach((block, piece) => {
			this.#blocks[piece] = now.get(block) ?? block;
		});
	}
}

/** The selected text, or the word at the caret, and how to replace it. */
function sourceOf(view: EditorView, word: boolean): ProofingSource {
	const { doc, selection } = view.state;
	let { from, to } = selection;
	if (selection.empty && word && selection.$from.parent.isTextblock) {
		const { parent, parentOffset } = selection.$from;
		const text = checkedText(parent);
		const inWord = (index: number) => /[\p{L}\p{M}'’-]/u.test(text[index] ?? '');
		let start = parentOffset;
		let end = parentOffset;
		while (start > 0 && inWord(start - 1)) start--;
		while (inWord(end)) end++;
		from += start - parentOffset;
		to += end - parentOffset;
	}
	const text = doc.textBetween(from, to, '\n', ' ');
	// Only plain text inside one paragraph can take a replacement without losing something else.
	const plain =
		text.length > 0 &&
		text.length === to - from &&
		doc.resolve(from).sameParent(doc.resolve(to)) &&
		!checkedText(doc.resolve(from).parent)
			.slice(doc.resolve(from).parentOffset, doc.resolve(to).parentOffset)
			.includes(GAP);
	if (!plain || !view.editable) return { text };
	return {
		text,
		replace: (value) => {
			if (view.isDestroyed || !view.editable || view.state.doc !== doc) return false;
			view.dispatch(closeHistory(view.state.tr).insertText(value, from, to));
			// A protected range refuses the edit.
			return view.state.doc !== doc;
		},
	};
}

/** Runs a proofing command; nothing happens without the service it needs. */
export function runProofing(core: EditorCore, command: WordProofingCommand): void {
	const context: ProofingDialogContext = {
		providers: core.viewOptions.customization.proofing,
		locale: core.locale,
		host: core.element,
	};
	if (command === 'dictionary') return openCustomDictionary(context);
	const view = core.targetView();
	if (!view) return;
	if (command === 'spelling') openSpelling(context, new ViewSpelling(view));
	else if (command === 'thesaurus') openThesaurus(context, sourceOf(view, true));
	else openTranslate(context, sourceOf(view, false));
}
