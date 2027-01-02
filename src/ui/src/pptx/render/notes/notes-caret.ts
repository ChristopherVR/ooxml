/** Keeps the caret or the selection where the reader has it when a notes field is filled again. */
import { commonPrefixLength, commonSuffixLength } from '../collaboration-text-merge';

type Point = readonly [node: Node | null, offset: number];

/** Where `point` is in the text of a field, one line for each paragraph; -1 outside the field. */
function offsetIn(field: HTMLElement, [node, offset]: Point): number {
	const last = field.children.length - 1;
	const line =
		node === field
			? Math.min(offset, last)
			: Array.from(field.children).findIndex((child) => child.contains(node));
	if (!node || line < 0) {
		return -1;
	}
	const range = field.ownerDocument.createRange();
	range.setStart(field, 0);
	range.setEnd(node, offset);
	// The text up to the point, and one for the end of each paragraph before its own.
	return range.toString().length + line;
}

/** The place in the field of a character of that text. */
function pointAt(field: HTMLElement, offset: number): Point {
	let rest = offset;
	for (const line of field.children) {
		const { length } = line.textContent ?? '';
		if (rest <= length) {
			const walker = field.ownerDocument.createTreeWalker(line, NodeFilter.SHOW_TEXT);
			for (let text = walker.nextNode() as Text | null; text; text = walker.nextNode() as Text) {
				if (rest <= text.length) {
					// Nobody can type inside a locked piece, such as an equation: stand after it.
					const locked = text.parentElement?.closest('[contenteditable="false"]');
					return locked && locked !== field && locked.parentNode
						? [
								locked.parentNode,
								Array.prototype.indexOf.call(locked.parentNode.childNodes, locked) + 1,
							]
						: [text, rest];
				}
				rest -= text.length;
			}
			// A paragraph without text has no character to stand at.
			return [line, 0];
		}
		rest -= length + 1;
	}
	return [field, 0];
}

/** The place that `offset` in the text `before` has in `now`: beside the same characters. */
export function shiftedOffset(offset: number, before: string, now: string): number {
	const start = commonPrefixLength(before, now);
	if (offset <= start) return offset;
	const tail = commonSuffixLength(before, now, start);
	return offset >= before.length - tail
		? offset + now.length - before.length
		: Math.min(offset, now.length - tail);
}

/** Run `fill`, which replaces what the field shows, and select the same words again. */
export function keepNotesCaret(field: HTMLElement, fill: () => void): void {
	const root = field.getRootNode() as Document;
	const plain = 'value' in field ? (field as HTMLTextAreaElement) : undefined;
	const textOf = (): string =>
		plain?.value ?? Array.from(field.children, (line) => line.textContent ?? '').join('\n');
	// A browser that tells the selection inside a shadow root does so there.
	const selection = root.getSelection?.() ?? field.ownerDocument.getSelection();
	const before = textOf();
	let ends: number[] = [];
	if (root.activeElement === field) {
		ends = plain
			? [plain.selectionStart, plain.selectionEnd]
			: selection
				? [
						offsetIn(field, [selection.anchorNode, selection.anchorOffset]),
						offsetIn(field, [selection.focusNode, selection.focusOffset]),
					]
				: [];
	}
	const direction = plain?.selectionDirection;
	fill();
	if (ends.length === 0 || ends.some((end) => end < 0)) {
		return;
	}
	const now = textOf();
	const [from, to] = ends.map((end) => shiftedOffset(end, before, now)) as [number, number];
	if (plain) {
		plain.setSelectionRange(from, to, direction);
		return;
	}
	const [anchor, anchorOffset] = pointAt(field, from);
	const [focus, focusOffset] = pointAt(field, to);
	selection?.setBaseAndExtent(anchor!, anchorOffset, focus!, focusOffset);
}
