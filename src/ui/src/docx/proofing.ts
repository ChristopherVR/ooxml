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
import { replaceLetters } from './replace-letters';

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
	return text.padEnd(block.content.size, GAP);
}

/** The view's paragraphs, starting with the one the caret is in. */
class ViewSpelling implements SpellingDocument {
	/** The paragraph each number stands for; it follows the paragraph through every edit. */
	#blocks: ProseMirrorNode[] = [];
	#positions = new Map<ProseMirrorNode, number>();
	#doc: ProseMirrorNode | undefined;

	constructor(private readonly view: EditorView) {
		const positions = [...this.#places()];
		const from = view.state.selection.from;
		const first = Math.max(
			0,
			positions.findIndex(([block, pos]) => pos + block.nodeSize > from),
		);
		this.#blocks = [...positions.slice(first), ...positions.slice(0, first)].map(([b]) => b);
	}

	/** Where each paragraph is now. A document's unchanged paragraphs stay the same objects. */
	#places(): Map<ProseMirrorNode, number> {
		const { doc } = this.view.state;
		if (doc !== this.#doc) {
			this.#doc = doc;
			const before = this.#positions;
			this.#positions = new Map();
			doc.descendants((node, pos) => {
				if (!node.isTextblock) return true;
				this.#positions.set(node, pos);
				return false;
			});
			if (this.#blocks.length) this.#follow(before);
		}
		return this.#positions;
	}

	/**
	 * Takes over an edit of this dialog or of a co-author: between two paragraphs that stayed, the
	 * ones that are gone became the new ones there, in order. Paragraphs beyond those are added.
	 */
	#follow(before: ReadonlyMap<ProseMirrorNode, number>): void {
		const now = [...this.#positions.keys()];
		const index = new Map(now.map((block, at) => [block, at]));
		const became = new Map<ProseMirrorNode, ProseMirrorNode>();
		const added: ProseMirrorNode[] = [];
		let gone: ProseMirrorNode[] = [];
		let at = 0;
		const pair = (end: number) => {
			const fresh = now.slice(at, end).filter((block) => !before.has(block));
			gone.forEach((block, nth) => fresh[nth] && became.set(block, fresh[nth]));
			added.push(...fresh.slice(gone.length));
			gone = [];
			at = end;
		};
		for (const block of before.keys()) {
			const place = index.get(block);
			if (place === undefined) gone.push(block);
			else if (place >= at) pair(place);
		}
		pair(now.length);
		this.#blocks = this.#blocks.map((block) => became.get(block) ?? block).concat(added);
	}

	get size(): number {
		this.#places();
		return this.#blocks.length;
	}
	get canEdit(): boolean {
		return !this.view.isDestroyed && this.view.editable;
	}

	text(piece: number): string | undefined {
		const places = this.#places();
		const block = this.#blocks[piece];
		return block && places.has(block) ? checkedText(block) : undefined;
	}

	/** The document range of a spot. */
	#range({ piece, start, end }: SpellingSpot): [number, number] | undefined {
		const places = this.#places();
		const block = this.#blocks[piece];
		const pos = block && places.get(block);
		return pos === undefined ? undefined : [pos + 1 + start, pos + 1 + end];
	}

	reveal(spot: SpellingSpot): void {
		const range = this.#range(spot);
		if (!range) return;
		const { tr, doc } = this.view.state;
		this.view.dispatch(tr.setSelection(TextSelection.create(doc, ...range)).scrollIntoView());
	}

	replace(spots: readonly SpellingSpot[], value: string): boolean {
		if (!this.canEdit) return false;
		const { state } = this.view;
		const ranges = spots
			.flatMap((spot) => {
				const range = this.#range(spot);
				return range ? [range] : [];
			})
			.sort((a, b) => b[0] - a[0]);
		const tr = closeHistory(state.tr);
		for (const [from, to] of ranges) replaceLetters(tr, from, to, value);
		if (!tr.docChanged) return false;
		this.view.dispatch(tr);
		// A protected range refuses the edit.
		return this.view.state.doc !== state.doc;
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
			view.dispatch(replaceLetters(closeHistory(view.state.tr), from, to, value));
			// A protected range refuses the edit.
			return view.state.doc !== doc;
		},
	};
}

/** Runs a proofing command; nothing happens without the service it needs. */
export function runProofing(core: EditorCore, command: WordProofingCommand): void {
	const marks = core.inlineProofing.session;
	const context: ProofingDialogContext = {
		providers: core.viewOptions.customization.proofing,
		locale: core.locale,
		host: core.element,
		...(marks && {
			ignoredWords: marks.checker.ignoredWords,
			closed: () => marks.sync(),
			dictionaryClosed: () => marks.checker.refresh(),
		}),
	};
	if (command === 'dictionary') return openCustomDictionary(context);
	const view = core.targetView();
	if (!view) return;
	if (command === 'spelling') openSpelling(context, new ViewSpelling(view));
	else if (command === 'thesaurus') openThesaurus(context, sourceOf(view, true));
	else openTranslate(context, sourceOf(view, false));
}
