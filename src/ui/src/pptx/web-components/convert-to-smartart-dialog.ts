/**
 * Home > Convert to SmartArt: the shared SmartArt picker over the built-in layouts that draw a list of
 * texts well, by category, without its items editor (the selected text box supplies the items).
 *
 * Loaded on demand from the Home strip (`on-demand.ts`); the strip loads the built-in layout
 * library, a separate chunk, before it opens the picker.
 *
 * @module web-components/convert-to-smartart-dialog
 */
import { DIAGRAM_NAMED_LAYOUT_CATEGORIES } from 'ooxml-core/diagram';

import { createInsertDialogFrame } from '../../dialog/insert-dialog-frame';
import { defineSmartArtPicker, type OfficeUiSmartArtPicker } from '../../smartart/smartart-picker';
import { smartArtLayoutNameKey } from '../render/ribbon-galleries/smartart-layouts-gallery';
import { drawSmartArtTile } from '../render/ribbon-galleries/smartart-live-tiles';
import { SMARTART_LAYOUT_LABEL_KEYS } from '../render/schema-label-keys';
import type { requireSmartArtBuiltinLayouts } from '../render/smartart-builtin-layouts';

/** Resolves with the chosen built-in layout id, or `undefined` when the dialog is cancelled. */
export function pickSmartArtLayout(
	host: HTMLElement,
	library: Awaited<ReturnType<typeof requireSmartArtBuiltinLayouts>>,
	text: (key: string, fallback: string) => string,
	notice = '',
): Promise<string | undefined> {
	const doc = host.ownerDocument;
	defineSmartArtPicker(doc.defaultView?.customElements);
	const picker = doc.createElement('office-ui-smartart-picker') as OfficeUiSmartArtPicker;
	picker.itemsEditor = false;
	const status = doc.createElement('div');
	status.setAttribute('role', 'status');
	status.textContent = notice;
	const body = doc.createElement('div');
	body.append(picker, status);
	const title = text('pptx.gallery.convertToSmartArt.title', 'Convert to SmartArt');
	picker.labels = {
		categories: text('pptx.insertSmartArt.categories', 'SmartArt categories'),
		layouts: text('pptx.insertSmartArt.layouts', 'SmartArt layouts'),
	};
	return new Promise((resolve) => {
		const finish = (layout?: string) => {
			frame.dialog.remove();
			resolve(layout);
		};
		const choose = () => {
			const { layout } = picker.value;
			if (layout) finish(layout);
		};
		const frame = createInsertDialogFrame(host, body, choose, () => finish());
		const sync = () =>
			frame.sync(
				title,
				text('pptx.common.close', 'Close'),
				text('pptx.common.cancel', 'Cancel'),
				text('pptx.common.ok', 'OK'),
				picker.value.layout !== '',
			);
		// The slide editor's shortcuts must not see the keys the dialog handles.
		frame.dialog.addEventListener('keydown', (event) => event.stopPropagation());
		picker.addEventListener('office-smartart-change', sync);
		picker.addEventListener('office-smartart-activate', choose);
		const entries = library.listTextSmartArtLayouts();
		picker.categories = DIAGRAM_NAMED_LAYOUT_CATEGORIES.filter(([id]) =>
			entries.some((entry) => entry.category === id),
		).map(([id, label]) => ({
			id,
			label: text(SMARTART_LAYOUT_LABEL_KEYS[id] ?? `pptx.smartart.category.${id}`, label),
		}));
		picker.drawLatePreview = (layout, size) =>
			drawSmartArtTile(library, layout.id, picker.accent ?? undefined, size);
		picker.layouts = entries.map((entry) => ({
			id: entry.id,
			category: entry.category,
			label: text(smartArtLayoutNameKey(entry.title), entry.title),
			family: entry.category,
		}));
		sync();
		frame.dialog.show();
	});
}
