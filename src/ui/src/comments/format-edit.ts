// Formatting in the boxes of the comments pane: the text is typed in a plain box, its formatting is
// kept beside it as runs, with the undo steps of both. Loaded with the first box that is used in a
// product that offers it.
import { html, nothing, type TemplateResult } from 'lit';
import { ref } from 'lit/directives/ref.js';
import { diffText } from 'ooxml-core/text';
import type {
	OfficeCommentFormat,
	OfficeCommentFormatLabels,
	OfficeCommentLinkLabels,
	OfficeCommentRun,
} from './types';

const FORMATS: readonly OfficeCommentFormat[] = ['bold', 'italic', 'underline', 'strike'];
const KEYS: Readonly<Record<string, OfficeCommentFormat>> = {
	b: 'bold',
	i: 'italic',
	u: 'underline',
};

const formatOf = ({ text: _text, ...format }: OfficeCommentRun): string =>
	JSON.stringify(Object.entries(format).sort(([a], [b]) => (a < b ? -1 : 1)));
const textOf = (runs: readonly OfficeCommentRun[]): string => runs.map((run) => run.text).join('');

/** `runs` with neighbours that look the same joined, and without empty ones. */
function joined(runs: readonly OfficeCommentRun[]): OfficeCommentRun[] {
	const found: OfficeCommentRun[] = [];
	for (const run of runs) {
		const last = found.at(-1);
		if (last && formatOf(last) === formatOf(run)) last.text += run.text;
		else if (run.text) found.push({ ...run });
	}
	return found;
}

function slice(runs: readonly OfficeCommentRun[], from: number, to: number): OfficeCommentRun[] {
	const found: OfficeCommentRun[] = [];
	let offset = 0;
	for (const run of runs) {
		const text = run.text.slice(Math.max(0, from - offset), Math.max(0, to - offset));
		if (text) found.push({ ...run, text });
		offset += run.text.length;
	}
	return found;
}

function withFormat(run: OfficeCommentRun, format: OfficeCommentFormat, on: boolean) {
	const next = { ...run };
	delete next[format];
	if (format === 'underline') delete next.underlineStyle;
	if (on) next[format] = true;
	return next;
}

/** The link being made or changed: the text it is for and the address typed so far. */
interface LinkDraft {
	from: number;
	to: number;
	address: string;
	/** Whether the text is in a link already. */
	existing: boolean;
	invalid?: boolean;
	/** Its field has not had the focus yet. */
	opened?: boolean;
}

/** Runs, and what is selected in the box with them. */
interface DraftState {
	runs: OfficeCommentRun[];
	from: number;
	to: number;
}
/** One change of a draft; `typing` when what is typed next can still join it. */
interface DraftStep {
	before: DraftState;
	after: DraftState;
	typing: boolean;
}
const MAX_STEPS = 200;

/** The formatted text of one box. */
export class CommentFormatEdit {
	#runs: OfficeCommentRun[];
	readonly #before: string;
	readonly #done: DraftStep[] = [];
	#undone: DraftStep[] = [];
	link: LinkDraft | undefined;
	/** What the next typed text takes, chosen at a caret; it lapses when the caret moves. */
	#typing: { at: number; on: Partial<Record<OfficeCommentFormat, boolean>> } | undefined;

	constructor(text: string, runs?: readonly OfficeCommentRun[]) {
		this.#runs = joined(runs && textOf(runs) === text ? runs : [{ text }]);
		this.#before = JSON.stringify(this.#runs);
	}

	get runs(): readonly OfficeCommentRun[] {
		return this.#runs;
	}

	get changed(): boolean {
		return JSON.stringify(this.#runs) !== this.#before;
	}

	/** The runs of the text without the space around it, when any of it is formatted. */
	get trimmed(): OfficeCommentRun[] | undefined {
		if (!this.#runs.some((run) => Object.keys(run).length > 1)) return undefined;
		const text = textOf(this.#runs);
		const start = text.length - text.trimStart().length;
		return slice(this.#runs, start, start + text.trim().length);
	}

	/** Undoes or redoes the last change; the text and selection the box has then. */
	travel(back: boolean): { text: string; from: number; to: number } | undefined {
		const step = back ? this.#done.pop() : this.#undone.pop();
		if (!step) return undefined;
		step.typing = false;
		(back ? this.#undone : this.#done).push(step);
		const { runs, from, to } = back ? step.before : step.after;
		this.#runs = runs;
		this.#typing = undefined;
		this.link = undefined;
		return { text: textOf(runs), from, to };
	}

	/** Remembers a change from `before` to the runs there are now, with `from` to `to` selected. */
	#record(before: DraftState, from: number, to: number, typing = false, composing = false): void {
		if (JSON.stringify(before.runs) === JSON.stringify(this.#runs)) return;
		const last = this.#done.at(-1);
		const after = { runs: this.#runs, from, to };
		this.#undone = [];
		if (last?.typing && typing && (composing || this.#continues(last, before, to))) {
			last.after = after;
			return;
		}
		this.#done.push({ before, after, typing });
		if (this.#done.length > MAX_STEPS) this.#done.shift();
	}

	/** Ends the step that typing goes on with, as the end of a word of an input method does. */
	settle(): void {
		const last = this.#done.at(-1);
		if (last) last.typing = false;
	}

	/** Whether one letter more, or one less, goes on with the word that `last` typed or deleted. */
	#continues(last: DraftStep, before: DraftState, caret: number): boolean {
		const text = textOf(this.#runs);
		const change = text.length - textOf(before.runs).length;
		const typed = last.after.to - last.before.from;
		if (change === -1) return typed <= 0 && last.after.to - caret <= 1 && caret <= last.after.to;
		const startsWord = /\s\S$/u.test(text.slice(Math.max(0, caret - 2), caret));
		return change === 1 && typed > 0 && caret === last.after.to + 1 && !startsWord;
	}

	/** Follows an edit of the box, which left its caret at `caret`; `composing` by an input method. */
	retype(text: string, caret: number, composing = false): void {
		const old = textOf(this.#runs);
		if (text === old) return;
		// What is after the caret was not typed: equal characters on both sides leave no doubt then.
		let after = text.length - caret;
		if (after > old.length || text.slice(caret) !== old.slice(old.length - after)) {
			after = 0;
			const most = Math.min(text.length, old.length);
			while (after < most && text.at(-1 - after) === old.at(-1 - after)) after++;
		}
		let start = 0;
		const most = Math.min(text.length, old.length) - after;
		while (start < most && text[start] === old[start]) start++;
		const end = old.length - after;
		// Backspace had nothing selected.
		const from = end - start === 1 && text.length < old.length ? end : start;
		const before = { runs: this.#runs, from, to: end };
		this.#replace(start, end, text.slice(start, text.length - after));
		this.#record(before, text.length - after, text.length - after, true, composing);
	}

	/** Follows all that was typed before this module was there, in however many places. */
	catchUp(text: string): void {
		const { length } = textOf(this.#runs);
		const before = { runs: this.#runs, from: length, to: length };
		for (const change of diffText(textOf(this.#runs), text).reverse())
			this.#replace(change.fromStart, change.fromEnd, text.slice(change.toStart, change.toEnd));
		this.#record(before, text.length, text.length);
	}

	#replace(start: number, end: number, typed: string): void {
		this.link = undefined;
		const [before] = slice(this.#runs, start - 1, start);
		const [after] = slice(this.#runs, start, start + 1);
		let run: OfficeCommentRun = {
			...(end > start ? after : (before ?? this.#runs[0])),
			text: typed,
		};
		// Text typed at an edge of a link stays outside it, as it is saved.
		if (end === start && run.link && !(before && after?.link === run.link)) delete run.link;
		if (this.#typing?.at === start)
			for (const format of FORMATS) {
				const on = this.#typing.on[format];
				if (on !== undefined) run = withFormat(run, format, on);
			}
		this.#typing = undefined;
		this.#runs = joined([
			...slice(this.#runs, 0, start),
			run,
			...slice(this.#runs, end, textOf(this.#runs).length),
		]);
	}

	/** Whether all text from `from` to `to`, or what is typed at that caret, has `format`. */
	has(format: OfficeCommentFormat, from: number, to: number): boolean {
		if (from === to) {
			const chosen = this.#typing?.at === from ? this.#typing.on[format] : undefined;
			if (chosen !== undefined) return chosen;
			return Boolean(slice(this.#runs, from - 1, from)[0]?.[format]);
		}
		const runs = slice(this.#runs, from, to).filter((run) => run.text.trim());
		return runs.length > 0 && runs.every((run) => run[format]);
	}

	/** The link that all text from `from` to `to`, or that caret, is in, and where it starts and ends. */
	linkAt(from: number, to: number): { href: string; from: number; to: number } | undefined {
		let offset = 0;
		let found: { href: string; from: number; to: number } | undefined;
		for (const { text, link } of this.#runs) {
			const start = offset;
			offset += text.length;
			if (found && link === found.href) {
				found.to = offset;
				continue;
			}
			if (found && to <= found.to) break;
			found = link && from >= start ? { href: link, from: start, to: offset } : undefined;
		}
		return found && from >= found.from && to <= found.to ? found : undefined;
	}

	/** Puts the text from `from` to `to` in a link to `href`, or in none. */
	setLink(from: number, to: number, href: string | undefined): void {
		this.#typing = undefined;
		const before = { runs: this.#runs, from, to };
		this.#link(from, to, href);
		this.#record(before, from, to);
	}

	#link(from: number, to: number, href: string | undefined): void {
		this.#runs = joined([
			...slice(this.#runs, 0, from),
			...slice(this.#runs, from, to).map(({ link: _link, ...run }) => ({
				...run,
				...(href && { link: href }),
			})),
			...slice(this.#runs, to, textOf(this.#runs).length),
		]);
	}

	/** Puts `name` and a space in place of the text from `from` to `to`, with the name in a link. */
	putName(from: number, to: number, name: string, href: string | undefined): void {
		const before = { runs: this.#runs, from: to, to };
		const end = from + name.length;
		this.#replace(from, to, `${name} `);
		this.#link(from, end + 1, undefined);
		if (href) this.#link(from, end, href);
		this.#record(before, end + 1, end + 1);
	}

	/** Opens or closes the fields for a link on a selection, or on the whole link at a caret. */
	toggleLinkFields(from: number, to: number): void {
		const link = this.linkAt(from, to);
		if (this.link || (from === to && !link)) this.link = undefined;
		else
			this.link = {
				from: from === to ? link!.from : from,
				to: from === to ? link!.to : to,
				address: link?.href ?? '',
				existing: slice(this.#runs, from, to).some((run) => run.link) || Boolean(link),
				opened: true,
			};
	}

	toggle(format: OfficeCommentFormat, from: number, to: number): void {
		const on = !this.has(format, from, to);
		if (from === to) {
			const chosen = this.#typing?.at === from ? this.#typing.on : {};
			this.#typing = { at: from, on: { ...chosen, [format]: on } };
			return;
		}
		const { length } = textOf(this.#runs);
		const before = { runs: this.#runs, from, to };
		this.#runs = joined([
			...slice(this.#runs, 0, from),
			...slice(this.#runs, from, to).map((run) => withFormat(run, format, on)),
			...slice(this.#runs, to, length),
		]);
		this.#record(before, from, to);
	}
}

/** The format that Ctrl (Cmd on a Mac) and `event`'s key toggle. */
export const formatOfKey = (event: KeyboardEvent): OfficeCommentFormat | undefined =>
	(event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && !event.isComposing
		? KEYS[event.key.toLowerCase()]
		: undefined;

/** Whether the key undoes (`true`) or redoes (`false`) a change, or does neither. */
export function undoOfKey(event: KeyboardEvent): boolean | undefined {
	if (!(event.ctrlKey || event.metaKey) || event.altKey || event.isComposing) return undefined;
	const key = event.key.toLowerCase();
	if (key === 'z') return !event.shiftKey;
	return key === 'y' && !event.shiftKey ? false : undefined;
}

/** The address of a link and its buttons, under the format buttons. */
function linkFields(
	edit: CommentFormatEdit,
	draft: LinkDraft,
	labels: OfficeCommentLinkLabels,
	check: (address: string) => string | undefined,
	done: () => void,
	changed: () => void,
): TemplateResult {
	const close = (href?: string | null) => {
		if (href !== undefined) edit.setLink(draft.from, draft.to, href ?? undefined);
		edit.link = undefined;
		done();
	};
	const apply = () => {
		const href = check(draft.address);
		if (href) return close(href);
		draft.invalid = true;
		changed();
	};
	const key = (event: KeyboardEvent) => {
		// These end the link only, neither the edit nor the host's pane.
		if (event.isComposing || (event.key !== 'Enter' && event.key !== 'Escape')) return;
		event.preventDefault();
		event.stopPropagation();
		if (event.key === 'Enter') apply();
		else close();
	};
	const focus = (field: Element | undefined) => {
		if (!field || !draft.opened) return;
		draft.opened = false;
		// Once the field is in the page.
		queueMicrotask(() => (field as HTMLInputElement).focus());
	};
	return html`<div class="link"
		><input
			type="url"
			inputmode="url"
			aria-label=${labels.address}
			placeholder="https://"
			aria-invalid=${String(Boolean(draft.invalid))}
			.value=${draft.address}
			@input=${(event: Event) => {
				draft.address = (event.target as HTMLInputElement).value;
				if (!draft.invalid) return;
				draft.invalid = false;
				changed();
			}}
			@keydown=${key}
			${ref(focus)}
		/><button type="button" data-link="apply" @click=${apply}>${labels.apply}</button
		>${draft.existing ? html`<button type="button" data-link="remove" @click=${() => close(null)}>${labels.remove}</button>` : nothing}${draft.invalid ? html`<div role="alert">${labels.invalid}</div>` : nothing}</div
	>`;
}

/** The buttons over a box, and below it how formatted text will look. */
export function formatControls(
	edit: CommentFormatEdit,
	labels: OfficeCommentFormatLabels,
	box: () => HTMLTextAreaElement | null,
	changed: () => void,
	draw: (run: OfficeCommentRun) => unknown,
	checkLink?: (address: string) => string | undefined,
): { toolbar: TemplateResult; preview: TemplateResult | typeof nothing } {
	const area = box();
	const [from, to] = [area?.selectionStart ?? 0, area?.selectionEnd ?? 0];
	const press = (format: OfficeCommentFormat) => {
		const target = box();
		if (!target) return;
		edit.toggle(format, target.selectionStart, target.selectionEnd);
		target.focus();
		changed();
	};
	const links = checkLink && labels.link;
	const refocus = () => {
		box()?.focus();
		changed();
	};
	const openLink = () => {
		const target = box();
		if (!target) return;
		edit.toggleLinkFields(target.selectionStart, target.selectionEnd);
		changed();
	};
	const linked = edit.linkAt(from, to);
	const toolbar = html`<div class="format" role="group" aria-label=${labels.group}
			>${FORMATS.map(
				(format) =>
					html`<button
						type="button"
						data-format=${format}
						aria-label=${labels[format]}
						title=${labels[format]}
						aria-pressed=${String(edit.has(format, from, to))}
						@mousedown=${(event: Event) => event.preventDefault()}
						@click=${() => press(format)}
						>${draw({ text: labels[format].slice(0, 1), [format]: true })}</button
					>`,
			)}${
				links
					? html`<button
							type="button"
							data-format="link"
							aria-pressed=${String(Boolean(linked))}
							aria-expanded=${String(Boolean(edit.link))}
							?disabled=${from === to && !linked && !edit.link}
							@mousedown=${(event: Event) => event.preventDefault()}
							@click=${openLink}
							>${links.button}</button
						>`
					: nothing
			}</div
		>${links && edit.link ? linkFields(edit, edit.link, links, checkLink, refocus, changed) : nothing}`;
	const formatted = edit.runs.some((run) => Object.keys(run).length > 1);
	const preview = formatted
		? html`<p class="text preview" role="group" aria-label=${labels.preview}
				>${edit.runs.map(draw)}</p
			>`
		: nothing;
	return { toolbar, preview };
}
