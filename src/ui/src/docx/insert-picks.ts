// Insert > Symbol, Insert > Icons and Graphics Fill: each asks in a picker, then edits the
// document it was asked for. Loaded with the first of them.
import { diagramColorTheme, type DocumentModel } from 'ooxml-core/docx';
import type { Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { focusView } from './focus-view';
import { pickOfficeIcon, pickOfficeSymbol } from './insert-pickers';
import { insertPlainText } from './insert-text-commands';
import { translate, type EditorLocale, type LocalizationKey } from './localization';
import { pictureOf, selectedPicturePos, setGraphicsFillAt } from './picture-format-commands';

export interface InsertPickHost {
	view(): EditorView | undefined;
	/** Where a picker opens. */
	toolbar(): HTMLElement | undefined;
	theme(): DocumentModel['theme'];
	locale: EditorLocale;
	insertFiles(files: readonly File[]): Promise<unknown>;
}

const texts = (host: InsertPickHost) => (label: LocalizationKey) => translate(host.locale, label);
const current = (view: EditorView, host: InsertPickHost) => host.view() === view && view.editable;

export async function insertSymbol(view: EditorView, host: InsertPickHost): Promise<void> {
	const toolbar = host.toolbar();
	if (!toolbar?.isConnected) return;
	const t = texts(host);
	const symbol = await pickOfficeSymbol(toolbar, {
		heading: t('Symbol'),
		close: t('Close'),
		font: t('Font'),
	});
	if (symbol && current(view, host)) {
		insertPlainText(view, symbol);
		focusView(view);
	}
}

export async function insertIcon(view: EditorView, host: InsertPickHost): Promise<void> {
	const toolbar = host.toolbar();
	if (!toolbar?.isConnected) return;
	const t = texts(host);
	const icons = await pickOfficeIcon(toolbar, {
		heading: t('Icons'),
		search: t('Search icons'),
		color: t('Icon color'),
		empty: t('No matching icons.'),
		cancel: t('Cancel'),
		insert: t('Insert'),
		close: t('Close'),
	});
	if (current(view, host))
		await host.insertFiles(
			icons.map((icon) => new File([icon.svg], `${icon.name}.svg`, { type: 'image/svg+xml' })),
		);
}

/** Recolours `node`, the SVG picture at `pos`, unless it changed while the picker was open. */
export async function graphicsFill(
	view: EditorView,
	pos: number,
	node: Node,
	host: InsertPickHost,
): Promise<void> {
	const { pickGraphicsFill } = await import('../form/graphics-fill');
	const toolbar = host.toolbar();
	if (!toolbar || !current(view, host)) return;
	const t = texts(host);
	const patch = await pickGraphicsFill(toolbar, pictureOf(node).pictureFill?.effects, {
		heading: t('Graphics Fill'),
		locale: host.locale,
		theme: diagramColorTheme(host.theme()),
		reset: t('No Recolor'),
		cancel: t('Cancel'),
		close: t('Close'),
		apply: t('OK'),
	});
	if (!patch || !current(view, host)) return;
	if (selectedPicturePos(view.state) === pos && view.state.doc.nodeAt(pos) === node)
		setGraphicsFillAt(view, pos, patch);
}
