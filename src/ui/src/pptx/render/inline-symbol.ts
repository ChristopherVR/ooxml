const choosingSymbol = new WeakSet<HTMLElement>();

export function isChoosingInlineSymbol(editor: HTMLElement | null | undefined): boolean {
	return editor != null && choosingSymbol.has(editor);
}

function activeInlineEditor(doc: Document): HTMLElement | undefined {
	let el = doc.activeElement;
	while (el?.shadowRoot?.activeElement) el = el.shadowRoot.activeElement;
	return el instanceof HTMLElement && el.matches('[data-inline-editor][contenteditable="true"]')
		? el
		: undefined;
}

/** Ribbon pointer interactions should leave the caret intact until the dialog takes focus. */
export function preserveInlineSymbolCaret(event: Event, doc: Document): void {
	if (activeInlineEditor(doc)) event.preventDefault();
}

export function captureInlineSymbolCaret(doc: Document) {
	const editor = activeInlineEditor(doc);
	const selection = doc.getSelection();
	if (!editor || !selection?.rangeCount) return undefined;
	const range = selection.getRangeAt(0).cloneRange();
	if (!editor.contains(range.startContainer) || !editor.contains(range.endContainer)) {
		return undefined;
	}
	choosingSymbol.add(editor);
	return (symbol?: string) => {
		choosingSymbol.delete(editor);
		if (!editor.isConnected) return false;
		editor.focus({ preventScroll: true });
		selection.removeAllRanges();
		selection.addRange(range);
		return symbol !== undefined && doc.execCommand('insertText', false, symbol);
	};
}

/** The text selected in the shape being edited, kept while a dialog has the focus. */
export interface InlineSelection {
	readonly text: string;
	/** Replaces the text and gives the editor its caret back; false when the editor has closed. */
	replace(value: string): boolean;
	/** Gives the editor its caret back unchanged. */
	release(): void;
}

/** Widens a caret inside a word to the whole word. */
function selectWord(range: Range): void {
	const { startContainer: node, startOffset } = range;
	if (!range.collapsed || node.nodeType !== Node.TEXT_NODE) return;
	const text = node.nodeValue ?? '';
	const inWord = (index: number) => /[\p{L}\p{M}'’-]/u.test(text[index] ?? '');
	let start = startOffset;
	let end = startOffset;
	while (start > 0 && inWord(start - 1)) start--;
	while (inWord(end)) end++;
	range.setStart(node, start);
	range.setEnd(node, end);
}

export function captureInlineSelection(doc: Document, word = false): InlineSelection | undefined {
	const selection = doc.getSelection();
	if (word && activeInlineEditor(doc) && selection?.rangeCount) selectWord(selection.getRangeAt(0));
	let restore = captureInlineSymbolCaret(doc);
	if (!restore) return undefined;
	const finish = (value?: string): boolean => {
		const done = restore?.(value) ?? false;
		restore = undefined;
		return done;
	};
	return {
		text: selection?.toString() ?? '',
		replace: finish,
		release: () => void finish(),
	};
}
