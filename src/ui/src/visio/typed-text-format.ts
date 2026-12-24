import type { VisioFormattedSpan } from 'ooxml-core/visio/ui';

export type TypedPatch = VisioFormattedSpan['patch'];
type Range = Pick<HTMLTextAreaElement, 'value' | 'selectionStart' | 'selectionEnd'>;

const isHighSurrogate = (text: string, at: number) => {
	const code = text.charCodeAt(at);
	return code >= 0xd800 && code <= 0xdbff;
};

/** One format over another; a plain colour also takes the place of a theme colour. */
function over(base: TypedPatch | undefined, patch: TypedPatch): TypedPatch {
	const { fontColorTheme, ...rest } = base ?? {};
	const theme = patch.fontColor === undefined && fontColorTheme ? { fontColorTheme } : {};
	return { ...rest, ...theme, ...patch };
}

/**
 * The character formats chosen at the insertion point of the plain text editor, and the characters
 * typed with them. The editor cannot show them, so they wait here until the text is stored. Every
 * read first follows what happened to the editor's text since the last one.
 */
export class TypedTextFormat {
	#text = '';
	/** The format each character was typed with, if it was typed with one. */
	#characters: (TypedPatch | undefined)[] = [];
	#caret: { at: number; patch: TypedPatch } | undefined;
	constructor(private readonly input: Range) {}

	/** Start again from the editor's text as it is now. */
	reset(): void {
		this.#text = this.input.value;
		this.#characters = Array.from({ length: this.#text.length });
		this.#caret = undefined;
	}
	/** The format waiting for the next typed character; moving the insertion point drops it. */
	get caret(): TypedPatch | undefined {
		this.follow();
		return this.#caret?.patch;
	}
	/** Add to the format of the character typed next. */
	choose(patch: TypedPatch): void {
		this.follow();
		this.#caret = { at: this.input.selectionStart, patch: over(this.#caret?.patch, patch) };
	}
	/** Whether any character waits to be formatted. */
	get waiting(): boolean {
		this.follow();
		return this.#characters.some((patch) => !!patch);
	}
	/** The text typed with a format, as the fewest spans. */
	get spans(): VisioFormattedSpan[] {
		this.follow();
		const spans: VisioFormattedSpan[] = [];
		let key: string | undefined;
		this.#characters.forEach((patch, at) => {
			const next = patch && JSON.stringify(patch);
			const last = spans.at(-1);
			if (patch && last && last.end === at && next === key) last.end = at + 1;
			else if (patch) spans.push({ start: at, end: at + 1, patch });
			key = next;
		});
		return spans;
	}
	/** Take the editor's text, changed by AutoCorrect, with the spans where they are in it now. */
	replace(spans: readonly VisioFormattedSpan[]): void {
		const caret = this.#caret;
		this.reset();
		for (const { start, end, patch } of spans) this.#characters.fill(patch, start, end);
		if (caret) this.#caret = { ...caret, at: this.input.selectionStart };
	}
	/** Follow the editor: typed text takes the waiting format over that of the character before it. */
	follow(): void {
		const { value, selectionStart, selectionEnd } = this.input;
		const old = this.#text;
		if (value !== old) {
			// The browser leaves the insertion point after what it inserted, which tells `aa` typed
			// before an `a` from `aa` typed after it.
			const shared = Math.min(value.length, old.length);
			let suffix = value.length - selectionStart;
			if (suffix > shared || !old.endsWith(value.slice(selectionStart))) {
				suffix = 0;
				while (suffix < shared && old.at(-1 - suffix) === value.at(-1 - suffix)) suffix++;
			}
			let start = 0;
			while (start < shared - suffix && old[start] === value[start]) start++;
			if (start && isHighSurrogate(value, start - 1)) start--;
			const end = old.length - suffix;
			const typed = value.length - suffix - start;
			const caret = this.#caret;
			const continued = caret && caret.at >= start && caret.at <= end ? caret.patch : undefined;
			const before = this.#characters[end > start ? start : start - 1];
			const patch = continued ? over(before, continued) : before;
			this.#characters = [
				...this.#characters.slice(0, start),
				...Array.from({ length: typed }, () => patch),
				...this.#characters.slice(end),
			];
			this.#text = value;
			this.#caret = continued && { at: start + typed, patch: continued };
		}
		if (this.#caret && (selectionStart !== this.#caret.at || selectionEnd !== selectionStart))
			this.#caret = undefined;
	}
}
