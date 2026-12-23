// Formatting in the comments pane's edit box: the text is typed in a plain box, its formatting is
// kept beside it as runs. Loaded with the first comment that is edited in a product that offers it.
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

/** The formatted text of one edit box. */
export class CommentFormatEdit {
	#runs: OfficeCommentRun[];
	readonly #before: string;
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

	/** Follows an edit of the box, which left its caret at `caret`. */
	retype(text: string, caret: number): void {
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
		this.#replace(start, old.length - after, text.slice(start, text.length - after));
	}

	/** Follows all that was typed before this module was there, in however many places. */
	catchUp(text: string): void {
		for (const change of diffText(textOf(this.#runs), text).reverse())
			this.#replace(change.fromStart, change.fromEnd, text.slice(change.toStart, change.toEnd));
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
		this.#runs = joined([
			...slice(this.#runs, 0, from),
			...slice(this.#runs, from, to).map(({ link: _link, ...run }) => ({
				...run,
				...(href && { link: href }),
			})),
			...slice(this.#runs, to, textOf(this.#runs).length),
		]);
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
		this.#runs = joined([
			...slice(this.#runs, 0, from),
			...slice(this.#runs, from, to).map((run) => withFormat(run, format, on)),
			...slice(this.#runs, to, length),
		]);
	}
}

/** The format that Ctrl (Cmd on a Mac) and `event`'s key toggle. */
export const formatOfKey = (event: KeyboardEvent): OfficeCommentFormat | undefined =>
	(event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && !event.isComposing
		? KEYS[event.key.toLowerCase()]
		: undefined;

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

/** The buttons over the edit box, and below it how formatted text will look. */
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
