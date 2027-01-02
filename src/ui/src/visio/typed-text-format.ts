import type { VisioFormattedSpan, VisioParagraphPatch } from 'ooxml-core/visio/ui';

export type TypedPatch = VisioFormattedSpan['patch'];
/** Text that takes the place of a part of the editor's, with formats of its own. */
export interface FormattedInsert {
	start: number;
	end: number;
	text: string;
	/** From the start of the editor's text. */
	spans: readonly VisioFormattedSpan[];
}
type Range = Pick<HTMLTextAreaElement, 'value' | 'selectionStart' | 'selectionEnd'>;

const isHighSurrogate = (text: string, at: number) => {
	const code = text.charCodeAt(at);
	return code >= 0xd800 && code <= 0xdbff;
};

const breaksIn = (text: string, from = 0, to = text.length): number => {
	let count = 0;
	for (let at = text.indexOf('\n', from); at >= 0 && at < to; at = text.indexOf('\n', at + 1))
		count++;
	return count;
};

/** The part of `old` that was replaced to get `value`, which left the insertion point at `caret`. */
function replacedPart(old: string, value: string, caret: number): { start: number; end: number } {
	// The browser leaves the insertion point after what it inserted, which tells `aa` typed
	// before an `a` from `aa` typed after it.
	const shared = Math.min(value.length, old.length);
	let suffix = value.length - caret;
	if (suffix > shared || !old.endsWith(value.slice(caret))) {
		suffix = 0;
		while (suffix < shared && old.at(-1 - suffix) === value.at(-1 - suffix)) suffix++;
	}
	let start = 0;
	while (start < shared - suffix && old[start] === value[start]) start++;
	if (start && isHighSurrogate(value, start - 1)) start--;
	return { start, end: old.length - suffix };
}

/** One format over another; a plain colour also takes the place of a theme colour. */
function over(base: TypedPatch | undefined, patch: TypedPatch): TypedPatch {
	const { fontColorTheme, ...rest } = base ?? {};
	const theme = patch.fontColor === undefined && fontColorTheme ? { fontColorTheme } : {};
	return { ...rest, ...theme, ...patch };
}

/**
 * The character formats chosen at the insertion point of the plain text editor, the characters typed
 * with them, and the formats of pasted text. The editor cannot show them, so they wait here until the
 * text is stored. Every read first follows what happened to the editor's text since the last one.
 */
export class TypedTextFormat {
	#text = '';
	/** The format each character was typed with, if it was typed with one. */
	#characters: (TypedPatch | undefined)[] = [];
	/** The format each paragraph came with, if it was pasted with one. */
	#paragraphs: (VisioParagraphPatch | undefined)[] = [];
	#caret: { at: number; patch: TypedPatch } | undefined;
	#insert: FormattedInsert | undefined;
	constructor(private readonly input: Range) {}

	/** Start again from the editor's text as it is now. */
	reset(): void {
		this.#text = this.input.value;
		this.#characters = Array.from({ length: this.#text.length });
		this.#paragraphs = Array.from({ length: breaksIn(this.#text) + 1 });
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
	/** Make a change of the editor's text that brings its own formats. */
	insert(insert: FormattedInsert, change: () => void): void {
		this.follow();
		this.#insert = insert;
		try {
			change();
			this.follow();
		} finally {
			this.#insert = undefined;
		}
	}
	/** Whether any character or paragraph waits to be formatted. */
	get waiting(): boolean {
		this.follow();
		return this.#characters.some(Boolean) || this.#paragraphs.some(Boolean);
	}
	/** The text typed with a format, as the fewest spans, and after them the paragraphs with one. */
	get spans(): VisioFormattedSpan[] {
		this.follow();
		const spans: VisioFormattedSpan[] = [];
		let before: TypedPatch | undefined;
		let key: string | undefined;
		this.#characters.forEach((patch, at) => {
			const next = patch === before ? key : patch && JSON.stringify(patch);
			const last = spans.at(-1);
			if (patch && last && last.end === at && next === key) last.end = at + 1;
			else if (patch) spans.push({ start: at, end: at + 1, patch });
			before = patch;
			key = next;
		});
		if (!this.#paragraphs.some(Boolean)) return spans;
		let start = 0;
		for (const [index, text] of this.#text.split('\n').entries()) {
			const paragraph = this.#paragraphs[index];
			const end = start + text.length;
			if (paragraph) spans.push({ start, end, patch: {}, paragraph });
			start = end + 1;
		}
		return spans;
	}
	/** Take the editor's text, changed by AutoCorrect, with the spans where they are in it now. */
	replace(spans: readonly VisioFormattedSpan[]): void {
		const caret = this.#caret;
		this.reset();
		for (const { start, end, patch, paragraph } of spans)
			if (!paragraph) this.#characters.fill(patch, start, end);
		this.#setParagraphs(spans);
		if (caret) this.#caret = { ...caret, at: this.input.selectionStart };
	}
	/** Give paragraphs their formats, which are in the order of the text. */
	#setParagraphs(spans: readonly VisioFormattedSpan[]): void {
		let index = 0;
		let at = 0;
		for (const { start, end, paragraph } of spans) {
			if (!paragraph) continue;
			index += breaksIn(this.#text, at, start);
			const last = index + breaksIn(this.#text, start, end);
			for (let item = index; item <= last; item++)
				this.#paragraphs[item] = { ...this.#paragraphs[item], ...paragraph };
			at = start;
		}
	}
	/** Paragraphs made by a line break look like the one it was typed in; joined ones like the first. */
	#follows(start: number, end: number, typed: string): void {
		const old = this.#text;
		const first = breaksIn(old, 0, start);
		const last = first + breaksIn(old, start, end);
		// Whole lines that were deleted leave the line after them as it was; an empty text has no look.
		const whole = !typed && last > first && (!start || old[start - 1] === '\n');
		const emptied = !typed && !start && end === old.length;
		const kept = emptied ? undefined : this.#paragraphs[whole ? last : first];
		this.#paragraphs = [
			...this.#paragraphs.slice(0, first),
			...Array.from({ length: breaksIn(typed) + 1 }, () => kept),
			...this.#paragraphs.slice(last + 1),
		];
	}
	/** Follow the editor: typed text takes the waiting format over that of the character before it. */
	follow(): void {
		const { value, selectionStart, selectionEnd } = this.input;
		const old = this.#text;
		if (value !== old) {
			const own = this.#insert;
			const insert =
				own && value === old.slice(0, own.start) + own.text + old.slice(own.end) ? own : undefined;
			const { start, end } = insert ?? replacedPart(old, value, selectionStart);
			const typed = value.length - old.length + end - start;
			const caret = this.#caret;
			const continued = caret && caret.at >= start && caret.at <= end ? caret.patch : undefined;
			const before = this.#characters[end > start ? start : start - 1];
			const patch = continued ? over(before, continued) : before;
			this.#characters = [
				...this.#characters.slice(0, start),
				...Array.from({ length: typed }, () => patch),
				...this.#characters.slice(end),
			];
			this.#follows(start, end, value.slice(start, start + typed));
			this.#text = value;
			const spans = insert?.spans ?? [];
			for (const span of spans)
				if (!span.paragraph) this.#characters.fill(over(patch, span.patch), span.start, span.end);
			this.#setParagraphs(spans);
			this.#caret = continued && { at: start + typed, patch: continued };
		}
		if (this.#caret && (selectionStart !== this.#caret.at || selectionEnd !== selectionStart))
			this.#caret = undefined;
	}
}
