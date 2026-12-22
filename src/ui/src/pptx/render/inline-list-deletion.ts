/**
 * Which paragraph is left when a deletion joins two.
 *
 * Browsers join paragraphs by moving the text of the later one into the block of the first and
 * removing the later block. When the deletion ran from the start of one paragraph to the start of
 * a later one, nothing of the first is left: the block then holds the later paragraph, and must
 * stand for it (its level, bullet, indent, spacing and alignment). A deletion that starts or ends
 * inside a paragraph keeps the first paragraph, which is what the browser leaves.
 *
 * Only an attribute of the block changes, so the browser's own Undo and Redo keep working. Undo
 * puts the removed block back, and the first block then stands for its own paragraph again.
 *
 * @module render/inline-list-deletion
 */
import { inlineListSession } from './inline-list-seed';
import type { InlineListSeed, InlineListSession } from './inline-list-types';
import { readEditableText } from './inline-text-extract';

interface Join {
	survivor: HTMLElement;
	absorbed: HTMLElement;
	/** The deletion, or its Redo, is running: the blocks may join now. */
	open: boolean;
	/** What the survivor was, while it stands for the absorbed paragraph. */
	before?: { token: string | undefined; standsFor: Node | undefined };
}

const joins = new WeakMap<InlineListSession, Join[]>();

type Point = { block: HTMLElement; atStart: boolean };

function pointIn(root: HTMLElement, node: Node, offset: number): Point | undefined {
	if (node === root) {
		const block = root.childNodes[offset];
		return block instanceof HTMLElement ? { block, atStart: true } : undefined;
	}
	let block: Node | null = node;
	while (block && block.parentNode !== root) {
		block = block.parentNode;
	}
	if (!(block instanceof HTMLElement)) {
		return undefined;
	}
	const prefix = root.ownerDocument.createRange();
	prefix.selectNodeContents(block);
	prefix.setEnd(node, offset);
	return { block, atStart: readEditableText(prefix.cloneContents()) === '' };
}

/** The block a deletion empties from its start, and the later block whose text stays whole. */
function joinedBy(
	root: HTMLElement,
	event: InputEvent,
): Pick<Join, 'survivor' | 'absorbed'> | undefined {
	const selection = root.ownerDocument.defaultView?.getSelection();
	// A plaintext-only editor and Cut in some browsers report no target range.
	const target =
		event.getTargetRanges?.()[0] ?? (selection?.rangeCount ? selection.getRangeAt(0) : undefined);
	const start = target && pointIn(root, target.startContainer, target.startOffset);
	const end = target && pointIn(root, target.endContainer, target.endOffset);
	if (!start?.atStart || !end?.atStart) {
		return undefined;
	}
	if (start.block !== end.block) {
		return { survivor: start.block, absorbed: end.block };
	}
	// Only a caret: it joins an empty paragraph with the one next to it.
	if (
		target!.startContainer !== target!.endContainer ||
		target!.startOffset !== target!.endOffset
	) {
		return undefined;
	}
	const backward = event.inputType.endsWith('Backward');
	const survivor = backward ? start.block.previousElementSibling : start.block;
	const absorbed = backward ? start.block : start.block.nextElementSibling;
	return survivor instanceof HTMLElement &&
		absorbed instanceof HTMLElement &&
		['', '\n'].includes(readEditableText(survivor))
		? { survivor, absorbed }
		: undefined;
}

function setToken(block: HTMLElement, token: string | undefined): void {
	if (token === undefined) {
		delete block.dataset.pptxListParagraph;
	} else {
		block.dataset.pptxListParagraph = token;
	}
}

/**
 * Bring what each block stands for in line with the blocks that are there now. Every read of the
 * editor does this first, so it does not depend on the order of the `input` listeners.
 */
export function settleInlineListDeletions(session: InlineListSession, root: HTMLElement): void {
	const known = joins.get(session) ?? [];
	for (const join of [...known].reverse()) {
		if (join.before && join.absorbed.parentNode === root) {
			setToken(join.survivor, join.before.token);
			if (join.before.standsFor) {
				session.standIns.set(join.survivor, join.before.standsFor);
			} else {
				session.standIns.delete(join.survivor);
			}
			delete join.before;
		}
	}
	for (const join of known) {
		const { survivor, absorbed } = join;
		if (join.open && !join.before && absorbed.parentNode !== root && survivor.parentNode === root) {
			join.before = {
				token: survivor.dataset.pptxListParagraph,
				standsFor: session.standIns.get(survivor),
			};
			setToken(survivor, absorbed.dataset.pptxListParagraph);
			session.standIns.set(survivor, session.standIns.get(absorbed) ?? absorbed);
		}
	}
}

/** Follow the deletions in `root`, whose editable element is `host`. Returns the detach function. */
export function followInlineListDeletions(
	seed: InlineListSeed,
	root: HTMLElement,
	host: HTMLElement,
): () => void {
	const session = inlineListSession(seed);
	if (!session) {
		return () => {};
	}
	const before = (event: Event): void => {
		const { inputType = '' } = event as InputEvent;
		const known = joins.get(session) ?? [];
		if (inputType.startsWith('history')) {
			for (const join of known) {
				join.open = inputType === 'historyRedo';
			}
			return;
		}
		// Any other edit ends what could be redone.
		const kept = known.filter((join) => join.before);
		const joined = inputType.startsWith('delete') ? joinedBy(root, event as InputEvent) : undefined;
		joins.set(session, joined ? [...kept, { ...joined, open: true }] : kept);
	};
	const input = (): void => {
		settleInlineListDeletions(session, root);
		for (const join of joins.get(session) ?? []) {
			join.open = false;
		}
	};
	host.addEventListener('beforeinput', before, true);
	host.addEventListener('input', input, true);
	return () => {
		host.removeEventListener('beforeinput', before, true);
		host.removeEventListener('input', input, true);
	};
}
