import { VISIO_CLIPBOARD_MAGIC, type VisioShape } from 'ooxml-core/visio';
import { loadVisioTextClipboard } from 'ooxml-core/visio/ui';
import { clipboardRtf } from '../files/clipboard-rtf';
import type { FormattedInsert } from './typed-text-format';

type TextTools = Awaited<ReturnType<typeof loadVisioTextClipboard>>;
type ClipboardReader = typeof import('../files/clipboard-read');
interface Content {
	html: string;
	text: string;
}

export const PASTED_PLAIN = 'The text was pasted without its formats.';

export interface InlineClipboardHost {
	readonly input: HTMLTextAreaElement;
	/** Stands for the edit that is going on: a paste that has to load does not go to another one. */
	session(): object | undefined;
	/** The shape with its text as typed so far. */
	shape(): VisioShape | undefined;
	/** Load what shows text in its formats. */
	prepare(): Promise<void>;
	/** Put text in; false when it went in without its formats. */
	insert(pasted: FormattedInsert): boolean;
	announce(message: string): void;
}

/** Copy, cut and paste of the text of a shape while it is edited. */
export class InlineTextClipboard {
	#tools: TextTools | undefined;
	#reader: ClipboardReader | undefined;
	/** Ctrl+Shift+V was pressed: the paste that it starts takes the text alone. */
	#plain = false;
	/** Set while the browser runs a command of ours: the text that a cut takes out afterwards. */
	#command: { cut?: FormattedInsert } | undefined;
	/** Whether the host refuses the operation (`capabilities.copy`). */
	blocked: (operation: 'copy' | 'cut') => boolean = () => false;
	constructor(private readonly host: InlineClipboardHost) {}

	/**
	 * Ready the reader of the clipboard as an edit opens: a browser may let a page read it only right
	 * after the press that asks for it.
	 */
	async open(): Promise<void> {
		try {
			this.#reader ??= await import('../files/clipboard-read');
		} catch {
			// Offline before it was ever loaded: the paste asks again.
		}
	}
	/** Ready the formats for a copy, which cannot wait for them. */
	async load(): Promise<void> {
		try {
			this.#tools ??= await loadVisioTextClipboard();
		} catch {
			// Offline before it was ever loaded: text is copied and pasted alone.
		}
	}
	key(event: KeyboardEvent): void {
		this.#plain =
			(event.ctrlKey || event.metaKey) &&
			event.shiftKey &&
			!event.altKey &&
			event.key.toLowerCase() === 'v';
	}
	/** Copy or cut without a key, as the ribbon does. */
	run(operation: 'copy' | 'cut'): void {
		const command: { cut?: FormattedInsert } = (this.#command = {});
		try {
			this.host.input.ownerDocument.execCommand?.(operation);
		} finally {
			this.#command = undefined;
		}
		// Within its own command the browser would refuse the one that its undo can take back.
		if (command.cut) this.host.insert(command.cut);
	}
	handle(event: ClipboardEvent): void {
		const operation = event.type as 'copy' | 'cut' | 'paste';
		if (operation === 'paste') this.#paste(event);
		else if (this.blocked(operation)) event.preventDefault();
		else this.#copy(event);
	}
	#copy(event: ClipboardEvent): void {
		const { input } = this.host;
		const { value, selectionStart: start, selectionEnd: end } = input;
		const data = event.clipboardData;
		if (start === end || !data) return;
		event.preventDefault();
		data.setData('text/plain', value.slice(start, end));
		const shape = this.#tools && this.host.shape();
		if (shape?.text.plainText === value)
			data.setData('text/html', this.#tools!.visioTextHtml(shape, start, end));
		if (event.type !== 'cut') return;
		const cut = { start, end, text: '', spans: [] };
		if (this.#command) this.#command.cut = cut;
		else this.host.insert(cut);
	}
	#paste(event: ClipboardEvent): void {
		const plain = this.#plain;
		this.#plain = false;
		const data = event.clipboardData;
		const text = data?.getData('text/plain') ?? '';
		const html = plain ? '' : (data?.getData('text/html') ?? '');
		const rich = html ? { html, text } : plain ? undefined : clipboardRtf(data, html, text);
		if (rich) {
			event.preventDefault();
			void this.#take(rich);
		} else if (event.defaultPrevented) {
			// The browser does not put the text in itself.
			const { selectionStart: start, selectionEnd: end } = this.host.input;
			this.host.insert({ start, end, text: text.replace(/\r\n?/g, '\n'), spans: [] });
		}
	}
	/**
	 * Paste without an event, as the ribbon does: the browser may ask for permission. False when the
	 * clipboard has shapes rather than text.
	 */
	async read(plain = false): Promise<boolean> {
		const contents = async () => {
			const reader = this.#reader ?? (await import('../files/clipboard-read'));
			const found = await reader.readClipboardContents();
			const text = found?.text ?? '';
			const html = plain ? '' : found?.html || found?.rtf?.html || '';
			return { html, text };
		};
		return this.#take(contents());
	}
	async #take(content: Content | Promise<Content>): Promise<boolean> {
		const { host } = this;
		const { input } = host;
		const session = host.session();
		const { value, selectionStart, selectionEnd } = input;
		const [{ html, text }] = await Promise.all([content, this.load(), host.prepare()]);
		if (text.startsWith(VISIO_CLIPBOARD_MAGIC)) return false;
		if (!session || session !== host.session()) return true;
		// What was typed or selected while this loaded stays.
		const same =
			input.value === value &&
			input.selectionStart === selectionStart &&
			input.selectionEnd === selectionEnd;
		const end = input.selectionEnd;
		const start = same ? selectionStart : end;
		const paragraphs = (html && this.#tools && host.shape()?.text.paragraphs) || [];
		const pasted =
			(html &&
				this.#tools?.readVisioTextHtml(html, {
					first: !start || input.value[start - 1] === '\n',
					last: end === input.value.length || input.value[end] === '\n',
					bullet: !!paragraphs.find((item) => item.end >= start)?.bullet,
				})) ||
			undefined;
		const plain = text.replace(/\r\n?/g, '\n');
		if (!pasted && !plain) return true;
		const spans = (pasted?.spans ?? []).map((span) => ({
			...span,
			start: span.start + start,
			end: span.end + start,
		}));
		const kept = host.insert({ start, end, text: pasted?.text ?? plain, spans });
		if (!kept || (html && !pasted)) host.announce(PASTED_PLAIN);
		return true;
	}
}

/** Put text in a text field the way typing does, which the field's own undo then takes back. */
export function typeInField(
	input: HTMLTextAreaElement,
	{ start, end, text }: Pick<FormattedInsert, 'start' | 'end' | 'text'>,
): void {
	if (start === end && !text) return;
	input.focus({ preventScroll: true });
	input.setSelectionRange(start, end);
	const { ownerDocument: doc } = input;
	const before = input.value;
	doc.execCommand?.(text ? 'insertText' : 'delete', false, text);
	if (input.value !== before) return;
	input.setRangeText(text, start, end, 'end');
	input.dispatchEvent(new Event('input', { bubbles: true }));
}
