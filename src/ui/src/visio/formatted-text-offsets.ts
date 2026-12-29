/**
 * Offsets into the text of an element that has a block for each paragraph (`paintText`), and the
 * places in its nodes. A line break stands between two blocks.
 */
export interface TextRange {
	start: number;
	end: number;
	/** The insertion point is at the start of the selection. */
	backward?: boolean;
}
interface Place {
	node: Node;
	offset: number;
}

const lengthOf = (node: Node) => node.textContent?.length ?? 0;

/** The text of the paragraphs, as the browser left them. */
export function readText(box: HTMLElement): string {
	const parts: string[] = [];
	let loose = '';
	for (const node of box.childNodes) {
		// Text that the browser put beside the paragraphs belongs to a paragraph of its own.
		if (node.nodeType === Node.TEXT_NODE) loose += node.nodeValue ?? '';
		else {
			if (loose) parts.push(loose);
			loose = '';
			parts.push(node.textContent ?? '');
		}
	}
	if (loose) parts.push(loose);
	return parts.join('\n');
}

/** The offset of a place in `box`; `undefined` outside it. */
export function offsetIn(box: HTMLElement, { node, offset }: Place): number | undefined {
	if (!box.contains(node)) return undefined;
	let at = 0;
	const blocks = Array.from(box.childNodes);
	if (node === box) {
		for (const block of blocks.slice(0, offset)) at += lengthOf(block) + 1;
		return offset && offset >= blocks.length ? at - 1 : at;
	}
	let block = node;
	while (block.parentNode !== box) block = block.parentNode!;
	for (const before of blocks.slice(0, blocks.indexOf(block as ChildNode)))
		at += lengthOf(before) + 1;
	// Everything in front of the place, up to the block.
	at +=
		node.nodeType === Node.TEXT_NODE
			? offset
			: Array.from(node.childNodes)
					.slice(0, offset)
					.reduce((sum, child) => sum + lengthOf(child), 0);
	for (let inner = node; inner !== block; inner = inner.parentNode!)
		for (let before = inner.previousSibling; before; before = before.previousSibling)
			at += lengthOf(before);
	return at;
}

/** The place of an offset: at the end of a run rather than at the start of the next one. */
export function placeIn(box: HTMLElement, offset: number): Place {
	let rest = Math.max(0, offset);
	let block: ChildNode | undefined;
	for (const item of box.childNodes) {
		block = item;
		const length = lengthOf(item);
		if (rest <= length) break;
		rest -= length + 1;
	}
	if (!block) return { node: box, offset: 0 };
	rest = Math.min(Math.max(0, rest), lengthOf(block));
	let last: Place | undefined;
	const walker = box.ownerDocument.createTreeWalker(block, NodeFilter.SHOW_TEXT);
	for (let node = walker.nextNode(); node; node = walker.nextNode()) {
		const length = lengthOf(node);
		last = { node, offset: Math.min(rest, length) };
		if (rest <= length) return last;
		rest -= length;
	}
	// An empty line: in front of its break, in the span that has its format.
	return (
		last ?? { node: (block as Element).querySelector?.('span:not(.bullet)') ?? block, offset: 0 }
	);
}

type ComposedSelection = Selection & {
	getComposedRanges?: (options: { shadowRoots: ShadowRoot[] }) => StaticRange[];
	direction?: string;
};

/** The selection of the document as seen from inside the tree that holds `box`. */
export function selectionAt(box: HTMLElement): Selection | null {
	const root = box.getRootNode() as { getSelection?: () => Selection | null };
	return root.getSelection?.() ?? box.ownerDocument.getSelection();
}

/** The selected part of the text in `box`; `undefined` when the selection is elsewhere. */
export function selectedIn(box: HTMLElement): TextRange | undefined {
	const selection = selectionAt(box) as ComposedSelection | null;
	if (!selection?.anchorNode || !selection.focusNode) return undefined;
	const anchor = offsetIn(box, { node: selection.anchorNode, offset: selection.anchorOffset });
	const focus = offsetIn(box, { node: selection.focusNode, offset: selection.focusOffset });
	if (anchor !== undefined && focus !== undefined)
		return {
			start: Math.min(anchor, focus),
			end: Math.max(anchor, focus),
			...(focus < anchor ? { backward: true } : {}),
		};
	// Safari shows the ends of a selection in a shadow tree only when it is asked for that tree.
	const root = box.getRootNode();
	const range =
		root instanceof ShadowRoot && selection.getComposedRanges
			? selection.getComposedRanges({ shadowRoots: [root] })[0]
			: undefined;
	if (!range) return undefined;
	return rangeIn(box, range, selection.direction === 'backward');
}

/** The part of the text a range covers; `undefined` for a range that is not all inside `box`. */
export function rangeIn(
	box: HTMLElement,
	range: AbstractRange,
	backward = false,
): TextRange | undefined {
	const start = offsetIn(box, { node: range.startContainer, offset: range.startOffset });
	const end = offsetIn(box, { node: range.endContainer, offset: range.endOffset });
	return start === undefined || end === undefined
		? undefined
		: { start, end: Math.max(start, end), ...(backward ? { backward } : {}) };
}

/** Select a part of the text. */
export function selectIn(box: HTMLElement, { start, end, backward }: TextRange): void {
	const from = placeIn(box, backward ? end : start);
	const to = start === end ? from : placeIn(box, backward ? start : end);
	selectionAt(box)?.setBaseAndExtent(from.node, from.offset, to.node, to.offset);
}

/**
 * How many code units the Delete key takes after `at`, or Backspace in front of it: a letter with
 * its marks and an emoji go whole, but Backspace takes the last mark of a letter first.
 */
export function characterBeside(text: string, at: number, forward: boolean): number {
	const from = forward ? at : at - 1;
	if (from < 0 || from >= text.length) return 0;
	const whole = new Intl.Segmenter(undefined).segment(text).containing(from)!.segment;
	return forward || /\p{Extended_Pictographic}|\p{Regional_Indicator}/u.test(whole)
		? whole.length
		: [...whole].at(-1)!.length;
}
