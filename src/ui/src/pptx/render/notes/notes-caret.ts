/** Keeps the caret where the reader is typing when a notes field is filled again. */
import { commonPrefixLength, commonSuffixLength } from '../collaboration-text-merge';

/** The paragraphs of the field as text, one line each. */
const linesOf = (field: HTMLElement): string[] =>
	Array.from(field.children, (child) => child.textContent ?? '');

/** The selection, also inside a shadow root where the browser tells it there. */
function selectionOf(field: HTMLElement): Selection | null {
	const root = field.getRootNode() as Node & { getSelection?: () => Selection | null };
	return root.getSelection?.() ?? field.ownerDocument.getSelection();
}

function richCaret(field: HTMLElement): number | undefined {
	const selection = selectionOf(field);
	const node = selection?.focusNode;
	const index = Array.from(field.children).findIndex((child) => node && child.contains(node));
	if (!selection || !node || index < 0) {
		return undefined;
	}
	const range = field.ownerDocument.createRange();
	range.setStart(field.children[index]!, 0);
	range.setEnd(node, selection.focusOffset);
	const before = linesOf(field).slice(0, index);
	return before.reduce((sum, line) => sum + line.length + 1, 0) + range.toString().length;
}

function placeRichCaret(field: HTMLElement, caret: number): void {
	let rest = caret;
	let index = 0;
	const lines = linesOf(field);
	while (index < lines.length - 1 && rest > lines[index]!.length) {
		rest -= lines[index]!.length + 1;
		index++;
	}
	let target: Node | undefined = field.children[index];
	if (!target) {
		return;
	}
	const walker = field.ownerDocument.createTreeWalker(target, NodeFilter.SHOW_TEXT);
	let offset = 0;
	for (let node = walker.nextNode(); node; node = walker.nextNode()) {
		const { length } = node as Text;
		target = node;
		offset = Math.min(rest, length);
		if (rest <= length) {
			break;
		}
		rest -= length;
	}
	selectionOf(field)?.collapse(target, offset);
}

/** Run `fill`, which replaces what the field shows, and put the caret back in the same words. */
export function keepNotesCaret(field: HTMLElement, fill: () => void): void {
	const plain = field.tagName === 'TEXTAREA' ? (field as HTMLTextAreaElement) : undefined;
	const root = field.getRootNode() as Document | ShadowRoot;
	const textOf = (): string => plain?.value ?? linesOf(field).join('\n');
	const caret =
		root.activeElement === field ? (plain ? plain.selectionEnd : richCaret(field)) : undefined;
	const before = textOf();
	fill();
	if (caret === undefined) {
		return;
	}
	const now = textOf();
	const start = commonPrefixLength(before, now);
	const end = commonSuffixLength(before, now, start);
	const place =
		caret <= start
			? caret
			: caret >= before.length - end
				? now.length - (before.length - caret)
				: Math.min(caret, now.length - end);
	if (plain) {
		plain.setSelectionRange(place, place);
	} else {
		placeRichCaret(field, place);
	}
}
