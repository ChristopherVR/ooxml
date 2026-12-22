/**
 * Word writes a field's code inside `<!--[if supportFields]>` comments, so browsers show only
 * its result: `field-begin`, the code, `field-separator`, then the visible result and a
 * `field-end`. The tracker reads those comments and writes the editor's field markers around the
 * result, so a pasted PAGE or DATE field stays a field that can be updated. Whether a field is
 * whole is known only at its end, so the tracker notes where its markup goes and `finish` adds it: a
 * field cut off by the selection, or one that must not be pasted, leaves just its result.
 */
import { parseDeclarations } from './css';
import { fieldFromOutside } from '../field-from-outside';
import { decodeEntities, escapeAttribute, tokenizeHtml } from './html-tokens';

interface Field {
	parent: Field | undefined;
	code: string;
	phase: 'code' | 'result';
	/** The cell (or the text outside tables) the field begins in; it has to end in the same one. */
	cell: unknown;
	/** Pasted as its result only. */
	literal: boolean;
	complete: boolean;
}

type MarkKind = 'begin' | 'separate' | 'end' | 'open' | 'close';

const MAX_CODE = 65_536;
const MAX_DEPTH = 32;
/**
 * The most field markup one paste gets, in characters: every run of a result repeats the field's
 * code, so a long code around many runs would grow far beyond what was pasted.
 */
const MAX_MARKUP = 1_048_576;

/**
 * Fields whose result alone is pasted, besides those `fieldFromOutside` refuses. The clipboard can
 * be written by any web page, so fields that run commands stay out; the others need data the HTML
 * does not carry (form field settings, embedded objects), and a hyperlink arrives as a link already.
 */
const RESULT_ONLY = new Set([
	'CONTROL',
	'EMBED',
	'FORMCHECKBOX',
	'FORMDROPDOWN',
	'FORMTEXT',
	'HTMLACTIVEX',
	'HYPERLINK',
	'MACROBUTTON',
	'PRIVATE',
	'SHAPE',
]);

/** The type of a field: `=`, or its first word when it is one plain word; else undefined. */
const fieldType = (code: string) => /^(?:=|[a-z]\w*(?=\s|$))/i.exec(code)?.[0].toUpperCase();

const marker = (kind: string, code?: string) =>
	`<span data-field-marker="${kind}"${
		code === undefined ? '' : ` data-field-code="${escapeAttribute(code)}"`
	}></span>`;

export class FieldTracker {
	private readonly open: Field[] = [];
	/** Where in the written HTML each field's markup goes, in order. */
	private readonly marks: { at: number; kind: MarkKind; field: Field }[] = [];
	/** Fields nested deeper than `MAX_DEPTH`, which are skipped. */
	private skipped = 0;

	/** Whether text belongs to a field code rather than to the document. */
	get inCode(): boolean {
		return this.skipped > 0 || this.open.some((field) => field.phase === 'code');
	}

	addCode(text: string): void {
		if (this.skipped) return;
		const field = this.open.find((candidate) => candidate.phase === 'code');
		if (!field) return;
		if (field.code.length + text.length > MAX_CODE) field.literal = true;
		else field.code += text;
	}

	/** Notes that the text written from `from` to `to` is a field's result, when it is one. */
	text(from: number, to: number): void {
		const field = this.open.at(-1);
		if (!field) return;
		this.marks.push({ at: from, kind: 'open', field }, { at: to, kind: 'close', field });
	}

	/**
	 * Reads one comment found at `at` in the written HTML. `cell` identifies the table cell (or the
	 * text outside tables) it is in, and is undefined where no paragraph is open to hold a marker.
	 */
	comment(text: string, at: number, cell: unknown): void {
		const body = /^\[if\s+supportFields\]>([\s\S]*?)<!\[endif\]$/i.exec(text.trim())?.[1];
		if (body === undefined) return;
		for (const token of tokenizeHtml(body)) {
			if (token.kind === 'text') {
				this.addCode(decodeEntities(token.text));
				continue;
			}
			if (token.kind !== 'open' || token.name !== 'span') continue;
			const element = parseDeclarations(token.attrs.get('style')).get('mso-element');
			if (element === 'field-begin') this.begin(at, cell);
			else if (element === 'field-separator') this.separate(at, cell);
			else if (element === 'field-end') this.end(at, cell);
		}
	}

	private begin(at: number, cell: unknown): void {
		if (this.open.length >= MAX_DEPTH) {
			this.skipped++;
			return;
		}
		// A field inside another's code (`IF { PAGE } = 1`) cannot be told from the code's own text,
		// so the outer field keeps its result only.
		const outer = this.open.filter((field) => field.phase === 'code');
		for (const field of outer) field.literal = true;
		const field: Field = {
			parent: this.open.at(-1),
			code: '',
			phase: 'code',
			cell,
			literal: outer.length > 0 || cell === undefined,
			complete: false,
		};
		this.open.push(field);
		this.marks.push({ at, kind: 'begin', field });
	}

	private separate(at: number, cell: unknown): void {
		const field = this.open.at(-1);
		if (this.skipped || field?.phase !== 'code') return;
		field.phase = 'result';
		if (cell !== field.cell) field.literal = true;
		this.marks.push({ at, kind: 'separate', field });
	}

	private end(at: number, cell: unknown): void {
		if (this.skipped) {
			this.skipped--;
			return;
		}
		const field = this.open.pop();
		if (!field) return;
		field.code = field.code.replace(/\s+/g, ' ').trim();
		const type = fieldType(field.code);
		field.complete =
			!field.literal &&
			cell === field.cell &&
			type !== undefined &&
			!RESULT_ONLY.has(type) &&
			!fieldFromOutside(field.code);
		this.marks.push({ at, kind: 'end', field });
	}

	/** The innermost whole field that text of `field` belongs to. */
	private owner(field: Field): Field | undefined {
		let owner: Field | undefined = field;
		while (owner && !owner.complete) owner = owner.parent;
		return owner;
	}

	/** Whether the markup of the whole fields fits `MAX_MARKUP`. */
	private fits(): boolean {
		let size = 0;
		for (const { kind, field } of this.marks) {
			if (kind === 'open') size += this.owner(field)?.code.length ?? 0;
			else if (kind === 'begin' && field.complete) size += field.code.length;
			if (size > MAX_MARKUP) return false;
		}
		return true;
	}

	/**
	 * `html` with the markers of the whole fields, and nothing of the others but their results. A
	 * paste whose field markup would pass `MAX_MARKUP` keeps the results alone.
	 */
	finish(html: string): string {
		if (!this.fits()) return html;
		let out = '';
		let from = 0;
		for (const { at, kind, field } of this.marks) {
			out += html.slice(from, at);
			from = at;
			if (kind === 'open' || kind === 'close') {
				const owner = this.owner(field);
				if (owner)
					out +=
						kind === 'close' ? '</span>' : `<span data-field="${escapeAttribute(owner.code)}">`;
			} else if (field.complete) {
				out += marker(kind);
				if (kind === 'begin') out += marker('code', ` ${field.code} `);
			}
		}
		return out + html.slice(from);
	}
}
