import {
	inspectVisioRasterImage,
	VISIO_CLIPBOARD_MAGIC,
	VISIO_PICTURE_MAX_BYTES,
} from 'ooxml-core/visio';
import {
	editErrorMessage,
	isEditCancellation,
	visioPasteTextCommand,
	visioPictureInsertCommand,
} from 'ooxml-core/visio/ui';
import type { ViewerController } from './controller';
import { pasteSpecialText } from './locales/paste-special';
import { ribbonLocale } from './ribbon-localize';
import { choice, fieldset, ViewerDialog } from './viewer-dialog';
import type { ViewerInlineText } from './viewer-inline-text';

type Format = 'shapes' | 'rich' | 'text' | 'picture';
const LABELS: readonly (readonly [Format, string])[] = [
	['shapes', 'Visio shapes'],
	['rich', 'Formatted text'],
	['text', 'Unformatted text'],
	['picture', 'Picture (PNG, JPEG or GIF)'],
];
/** Why nothing was pasted; the dialog shows these in the language of the ribbon. */
export const PASTE_SPECIAL_ERRORS = {
	shapes: 'The clipboard holds Visio shapes.',
	chooseShapes: 'The clipboard holds Visio shapes. Choose Visio shapes to paste them.',
	refused: 'The browser did not allow reading the clipboard.',
	noText: 'The clipboard has no text to paste (or too much).',
	noPicture: 'The clipboard holds no PNG, JPEG or GIF picture.',
	largePicture: 'The clipboard picture is larger than the 8 MB picture limit.',
	noPage: 'Open a page first.',
} as const;
const PICTURE_TYPES = ['image/png', 'image/jpeg', 'image/gif'];

/**
 * The Paste Special dialog: paste the clipboard as Visio shapes (the viewer's own shape clipboard),
 * as unformatted text in a new text box, or as a picture (PNG, JPEG or GIF through the picture
 * insertion edit). While the text of a shape is edited it pastes into that text instead, with its
 * formats or without them. Reading the clipboard needs the browser's permission.
 */
export class PasteSpecialDialog {
	readonly dialog: ViewerDialog;
	#inputs = new Map<Format, HTMLInputElement>();
	readonly #as: HTMLFieldSetElement;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
		private readonly pasteShapes: () => Promise<void>,
		private readonly inlineText: () => ViewerInlineText | undefined,
	) {
		const doc = root.ownerDocument;
		this.dialog = new ViewerDialog(
			root,
			'paste-special-dialog',
			'Paste Special',
			['OK', 'Cancel'],
			(b) => (b === 'OK' ? void this.#apply() : this.dialog.close()),
		);
		const rows = LABELS.map(([format, label]) => {
			const item = choice(doc, 'radio', 'paste-as', format, label);
			this.#inputs.set(format, item.input);
			return item.row;
		});
		this.#as = fieldset(doc, 'As', ...rows);
		this.dialog.body.append(this.#as);
	}
	/** The text being edited, which the paste goes to. */
	get #text(): ViewerInlineText | undefined {
		const text = this.inlineText();
		return text?.editing ? text : undefined;
	}
	/** The wording in the language of the ribbon, which can have changed since the last time. */
	get #words(): (text: string) => string {
		const ribbon = this.root.querySelector('office-ui-ribbon');
		return pasteSpecialText(ribbon ? ribbonLocale(ribbon) : 'en');
	}
	#translate(): (text: string) => string {
		const t = this.#words;
		this.dialog.dialog.setAttribute('heading', t('Paste Special'));
		for (const [name, button] of this.dialog.buttons) button.setAttribute('label', t(name));
		this.#as.querySelector('legend')!.textContent = t('As');
		for (const [format, label] of LABELS)
			this.#inputs.get(format)!.nextSibling!.textContent = t(label);
		return t;
	}
	get #clipboard(): Clipboard | undefined {
		return this.root.ownerDocument.defaultView?.navigator.clipboard;
	}
	show(): void {
		const t = this.#translate();
		const editing = !!this.#text;
		for (const [format, input] of this.#inputs)
			input.parentElement!.hidden = format !== 'text' && (format === 'rich') !== editing;
		const first = this.#inputs.get(editing ? 'rich' : 'shapes')!;
		const picture = this.#inputs.get('picture')!;
		const canRead = typeof this.#clipboard?.read === 'function';
		picture.disabled = !canRead;
		picture.toggleAttribute('data-unavailable', !canRead);
		picture.parentElement!.title = canRead
			? ''
			: t('This browser cannot read pictures from the clipboard.');
		first.checked = true;
		this.dialog.show();
		first.focus();
	}
	async #apply(): Promise<void> {
		const format = [...this.#inputs].find(([, input]) => input.checked)?.[0] ?? 'shapes';
		const clipboard = this.#clipboard;
		const text = this.#text;
		if (!clipboard) return;
		this.dialog.busy(true);
		try {
			if (text) {
				if (!(await text.clipboard.read(format === 'text')))
					throw new Error(PASTE_SPECIAL_ERRORS.shapes);
			} else if (format === 'shapes') await this.pasteShapes();
			else if (format === 'text') await this.#textBox(await clipboard.readText());
			else await this.#picture(clipboard);
			this.dialog.close();
			text?.focus();
		} catch (error) {
			if (!isEditCancellation(error) && this.dialog.open)
				this.dialog.error.textContent = this.#words(
					error instanceof DOMException && error.name === 'NotAllowedError'
						? PASTE_SPECIAL_ERRORS.refused
						: editErrorMessage(error),
				);
		} finally {
			this.dialog.busy(false);
		}
	}
	async #textBox(text: string): Promise<void> {
		if (text.startsWith(VISIO_CLIPBOARD_MAGIC)) throw new Error(PASTE_SPECIAL_ERRORS.chooseShapes);
		const state = this.controller.state;
		const page = state.document?.pages[state.pageIndex];
		const command = page && visioPasteTextCommand(page, text);
		if (!page || !command) throw new Error(PASTE_SPECIAL_ERRORS.noText);
		const token = this.controller.captureCreationToken(page.id);
		await this.controller.applyCreationEdits([command], token);
		this.announce('Pasted the clipboard text as a text box.');
	}
	async #picture(clipboard: Clipboard): Promise<void> {
		const items = await clipboard.read();
		let blob: Blob | undefined;
		for (const item of items) {
			const type = item.types.find((candidate) => PICTURE_TYPES.includes(candidate));
			if (type) {
				blob = await item.getType(type);
				break;
			}
		}
		if (!blob) throw new Error(PASTE_SPECIAL_ERRORS.noPicture);
		if (blob.size > VISIO_PICTURE_MAX_BYTES) throw new Error(PASTE_SPECIAL_ERRORS.largePicture);
		const bytes = new Uint8Array(await blob.arrayBuffer());
		const state = this.controller.state;
		const page = state.document?.pages[state.pageIndex];
		if (!page) throw new Error(PASTE_SPECIAL_ERRORS.noPage);
		const command = visioPictureInsertCommand(page, inspectVisioRasterImage(bytes), bytes);
		const token = this.controller.captureCreationToken(page.id);
		await this.controller.applyCreationEdits([command], token);
		this.announce('Pasted the clipboard picture.');
	}
}
