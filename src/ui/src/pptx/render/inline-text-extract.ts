/**
 * `inline-text-extract` - read the plain text of a contenteditable inline-edit
 * surface back out, translating `<br>` and block-element boundaries into `\n`
 * (contenteditable normalises Enter into nested blocks or `<br>` depending on
 * the browser). Extracted from the byte-for-byte-equivalent Svelte
 * (`editor/inline-text.ts`) and Vanilla (`editor/inline-text-editor.ts`)
 * copies of `readEditableText` / `walk`.
 */

/**
 * Read the plain text of a contenteditable back out, translating `<br>` and
 * block-element boundaries into `\n` (contenteditable normalises Enter into
 * nested blocks or `<br>` depending on the browser).
 */
function hasOnlyCaretPlaceholder(element: HTMLElement): boolean {
	const content = Array.from(element.childNodes).filter((child) => {
		if (child.nodeType === 3) {
			return (child.nodeValue ?? '').length > 0;
		}
		return child instanceof HTMLElement && !child.hasAttribute('data-pptx-bullet-marker');
	});
	if (content.length !== 1 || !(content[0] instanceof HTMLElement)) {
		return false;
	}
	return content[0].tagName === 'BR' || hasOnlyCaretPlaceholder(content[0]);
}

/** On an empty run that gets a BR solely so the caret can enter its line. */
export const EMPTY_RUN_ATTRIBUTE = 'data-pptx-empty-run';

/** Whether `node` is such a run. Its BR is not authored text and disappears on type. */
export function isHeldEmptyRun(node: Element): boolean {
	return (
		node.hasAttribute(EMPTY_RUN_ATTRIBUTE) &&
		node.childNodes.length === 1 &&
		node.firstChild?.nodeName === 'BR'
	);
}

export function readEditableText(
	root: Node,
	/** Hears where each text node starts in the text. */
	onText?: (node: Text, start: number) => void,
): string {
	let out = '';
	const walk = (node: Node): void => {
		for (const child of Array.from(node.childNodes)) {
			if (child.nodeType === 3) {
				onText?.(child as Text, out.length);
				out += child.nodeValue ?? '';
				continue;
			}
			if (!(child instanceof HTMLElement)) {
				continue;
			}
			// A list marker is presentation chrome, not authored paragraph text.
			// React renders it inside the contenteditable so edit mode matches view
			// mode; excluding the annotated node prevents a semantic bullet from
			// being committed as literal text (for example, "1.Item").
			if (child.hasAttribute('data-pptx-bullet-marker')) {
				continue;
			}
			const isAnnotatedParagraph = child.hasAttribute('data-pptx-paragraph-start');
			if (isAnnotatedParagraph) {
				out += '\n';
			}
			// Chromium leaves a BR placeholder, sometimes below a cloned run span,
			// until the user types. The annotation already contributed exactly one
			// paragraph break, so presentation-only markers and that BR add nothing.
			if (isAnnotatedParagraph && hasOnlyCaretPlaceholder(child)) {
				continue;
			}
			if (isHeldEmptyRun(child)) {
				continue;
			}
			if (child.tagName === 'BR') {
				out += '\n';
				continue;
			}
			const isBlock = child.tagName === 'DIV' || child.tagName === 'P';
			if (isBlock && out.length > 0 && !out.endsWith('\n')) {
				out += '\n';
				// A new empty block already supplied its break. Its sole nested BR
				// is the native caret placeholder, not an additional empty paragraph.
				if (hasOnlyCaretPlaceholder(child)) {
					continue;
				}
			}
			walk(child);
		}
	};
	walk(root);
	return out;
}
