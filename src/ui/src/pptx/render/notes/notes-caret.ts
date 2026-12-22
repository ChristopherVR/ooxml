/** Keeps the caret where the reader is typing when a notes field is filled again. */
import { commonPrefixLength, commonSuffixLength } from '../collaboration-text-merge';

/** Run `fill`, which replaces what the field shows, and put the caret back in the same words. */
export function keepNotesCaret(field: HTMLElement, fill: () => void): void {
	const root = field.getRootNode() as Document;
	const plain = 'value' in field ? (field as HTMLTextAreaElement) : undefined;
	/** The paragraphs of the field, one line each. */
	const lines = (): string[] =>
		plain ? [plain.value] : Array.from(field.children, (line) => line.textContent ?? '');
	// A browser that tells the selection inside a shadow root does so there.
	const selection = root.getSelection?.() ?? field.ownerDocument.getSelection();
	const before = lines().join('\n');
	let caret = -1;
	const node = selection?.focusNode;
	if (root.activeElement !== field) {
		// Nobody is typing here.
	} else if (plain) {
		caret = plain.selectionEnd;
	} else if (node) {
		const line = Array.from(field.children).findIndex((child) => child.contains(node));
		if (line >= 0) {
			const range = field.ownerDocument.createRange();
			range.setStart(field, 0);
			range.setEnd(node, selection.focusOffset);
			// The text up to the caret, and one for the end of each paragraph before its own.
			caret = range.toString().length + line;
		}
	}
	fill();
	if (caret < 0) {
		return;
	}
	const now = lines().join('\n');
	const start = commonPrefixLength(before, now);
	const end = commonSuffixLength(before, now, start);
	if (caret >= before.length - end && caret > start) {
		caret += now.length - before.length;
	} else if (caret > start) {
		caret = Math.min(caret, now.length - end);
	}
	if (plain) {
		plain.setSelectionRange(caret, caret);
		return;
	}
	for (const line of field.children) {
		const { length } = line.textContent ?? '';
		if (caret <= length) {
			// A paragraph without text has no character to stand at.
			selection?.collapse(line, 0);
			const walker = field.ownerDocument.createTreeWalker(line, NodeFilter.SHOW_TEXT);
			for (let text = walker.nextNode() as Text | null; text; text = walker.nextNode() as Text) {
				if (caret <= text.length) {
					selection?.collapse(text, caret);
					return;
				}
				caret -= text.length;
			}
			return;
		}
		caret -= length + 1;
	}
}
