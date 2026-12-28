import { canEditDiagram } from './controller';
import type { VisioEdit, VisioLayer } from 'ooxml-core/visio';
import { editErrorMessage, isEditCancellation } from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller';
import { LayerColorField } from './layer-color-field';
import { layerText, type LayerTranslate } from './locales/layers';
import { ribbonLocale } from './ribbon-localize';
import { ViewerDialog } from './viewer-dialog';
import { layerOverrideMaps, VIEWER_LAYER_LIMITS } from './viewer-layers';
import { LAYER_PROPERTIES as LABEL, layerSources } from './viewer-layer-properties';
import { ViewerMoreColors } from './viewer-more-colors';

const FLAGS = [
	['visible', 'Visible'],
	['print', 'Print'],
	['lock', 'Lock'],
] as const;
type Flag = (typeof FLAGS)[number][0];
const saved = (layer: VisioLayer, flag: Flag): boolean =>
	flag === 'visible' ? layer.visible : flag === 'print' ? layer.printable : layer.locked;

/**
 * Home > Editing > Layers > Layer Properties, as Visio's dialog: one row per layer of the page
 * (and of its background pages) with its shape count, Visible, Print and Lock boxes, colour and the
 * transparency of that colour. OK saves the changes as one `set-layer-properties` edit. A read-only drawing can still
 * show or hide layers here, for this view only.
 */
export class LayerPropertiesDialog {
	readonly dialog: ViewerDialog;
	#table: HTMLTableElement;
	#note: HTMLElement;
	#generation: number | undefined;
	#initialChecks = new WeakMap<HTMLInputElement, boolean>();
	#colors = new WeakMap<HTMLTableRowElement, LayerColorField>();
	#moreColors: ViewerMoreColors | undefined;
	#t: LayerTranslate = layerText('en');
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
	) {
		const doc = root.ownerDocument;
		this.dialog = new ViewerDialog(root, 'layer-properties-dialog', LABEL, ['OK', 'Cancel'], (b) =>
			b === 'OK' ? void this.#apply() : this.dialog.close(),
		);
		this.#table = doc.createElement('table');
		this.#table.className = 'layer-table';
		this.#note = doc.createElement('p');
		this.#note.className = 'layer-note';
		this.dialog.body.append(this.#table, this.#note);
	}
	open(): void {
		const state = this.controller.state;
		const model = state.document;
		const sources = layerSources(state);
		const ribbon = this.root.querySelector('office-ui-ribbon');
		const t = (this.#t = layerText(ribbon ? ribbonLocale(ribbon) : 'en'));
		if (!model || !sources.some((source) => source.layers?.length)) {
			this.announce(
				`${t(LABEL)}: ${t('This page has no layers. Use Assign to Layer to add one.')}`,
			);
			return;
		}
		this.dialog.dialog.setAttribute('heading', t(LABEL));
		for (const [name, button] of this.dialog.buttons) button.setAttribute('label', t(name));
		const doc = this.root.ownerDocument;
		const editable = canEditDiagram(state);
		const overrides = layerOverrideMaps(model, state.layerVisibilityOverrides);
		const cell = (tag: 'th' | 'td', text = '') =>
			Object.assign(doc.createElement(tag), { textContent: text });
		const head = doc.createElement('thead');
		const titles = doc.createElement('tr');
		for (const title of ['Name', '#', 'Visible', 'Print', 'Lock', 'Color', 'Transparency (%)'])
			titles.append(Object.assign(cell('th', t(title)), { scope: 'col' }));
		head.append(titles);
		const body = doc.createElement('tbody');
		let shown = 0;
		for (const source of sources) {
			const page = model.pages.find((candidate) => candidate.id === source.id);
			const layers = source.layers ?? [];
			if (!layers.length) continue;
			if (sources.length > 1) {
				const caption = doc.createElement('tr');
				const label = cell(
					'th',
					source.id === sources[0]!.id
						? source.name
						: t('{page} (background)', { page: source.name }),
				);
				label.colSpan = 7;
				label.scope = 'rowgroup';
				caption.className = 'layer-page';
				caption.append(label);
				body.append(caption);
			}
			for (const layer of layers) {
				if (shown >= VIEWER_LAYER_LIMITS.controls) break;
				++shown;
				const name = layer.name.slice(0, 256) || t('Layer');
				const row = doc.createElement('tr');
				row.dataset.pageId = source.id;
				row.dataset.layerId = layer.id;
				const count = (page?.shapes ?? []).filter((shape) =>
					shape.layerIds?.includes(layer.id),
				).length;
				row.append(Object.assign(cell('th', name), { scope: 'row' }), cell('td', String(count)));
				for (const [flag, title] of FLAGS) {
					const box = doc.createElement('input');
					box.type = 'checkbox';
					box.dataset.flag = flag;
					box.setAttribute('aria-label', t('{layer}: {flag}', { layer: name, flag: t(title) }));
					const override = flag === 'visible' ? overrides.get(source.id)?.get(layer.id) : undefined;
					box.checked = override ?? saved(layer, flag);
					this.#initialChecks.set(box, box.checked);
					// A read-only drawing can only be shown differently, not saved.
					box.disabled = !editable && flag !== 'visible';
					const holder = cell('td');
					holder.append(box);
					row.append(holder);
				}
				const colour = new LayerColorField(
					doc,
					layer,
					name,
					editable,
					page,
					t,
					() => (this.#moreColors ??= new ViewerMoreColors(this.root)),
				);
				this.#colors.set(row, colour);
				row.append(...colour.cells);
				body.append(row);
			}
		}
		this.#table.replaceChildren(head, body);
		this.#note.textContent = editable
			? ''
			: t('This drawing is read-only: Visible changes how it is shown here and is not saved.');
		this.#generation = this.controller.documentGeneration;
		this.dialog.show();
		this.#table.querySelector<HTMLInputElement>('input:not([disabled])')?.focus();
	}
	async #apply(): Promise<void> {
		const state = this.controller.state;
		const model = state.document;
		if (!model || this.controller.documentGeneration !== this.#generation) {
			this.dialog.close();
			return;
		}
		const editable = canEditDiagram(state);
		const sources = new Map(layerSources(state).map((source) => [source.id, source]));
		const edits: VisioEdit[] = [];
		const shown: { pageId: string; layerId: string; visible: boolean | null }[] = [];
		for (const row of this.#table.querySelectorAll<HTMLTableRowElement>('tr[data-layer-id]')) {
			const pageId = row.dataset.pageId!,
				layerId = row.dataset.layerId!;
			const layer = sources.get(pageId)?.layers?.find((candidate) => candidate.id === layerId);
			if (!layer) continue;
			// Untouched boxes can differ from saved flags when a visibility override is active.
			const changes = new Map<Flag, boolean>();
			for (const [flag] of FLAGS) {
				const box = row.querySelector<HTMLInputElement>(`input[data-flag="${flag}"]`);
				if (!box) continue;
				const before = this.#initialChecks.get(box);
				if (before !== undefined && box.checked !== before) changes.set(flag, box.checked);
			}
			const visible = changes.get('visible');
			if (!editable) {
				if (visible !== undefined)
					shown.push({ pageId, layerId, visible: visible === layer.visible ? null : visible });
				continue;
			}
			const field = this.#colors.get(row);
			if (field && !field.valid) {
				this.dialog.error.textContent = this.#t('Enter a transparency from 0 to 100 percent.');
				field.focusTransparency();
				return;
			}
			const changed = {
				...Object.fromEntries([...changes].filter(([flag, value]) => value !== saved(layer, flag))),
				...field?.changes(),
			};
			if (Object.keys(changed).length)
				edits.push({ type: 'set-layer-properties', pageId, layerId, ...changed });
			// Only a deliberate Visible change replaces the display-only override.
			if (visible !== undefined) shown.push({ pageId, layerId, visible: null });
		}
		this.dialog.busy(true);
		try {
			if (edits.length) await this.controller.applyEdits(edits);
			for (const item of shown)
				this.controller.setLayerVisibility(item.pageId, item.layerId, item.visible);
			this.dialog.close();
			if (edits.length)
				this.announce(
					edits.length === 1
						? this.#t('Updated 1 layer.')
						: this.#t('Updated {count} layers.', { count: String(edits.length) }),
				);
		} catch (error) {
			if (this.dialog.open && !isEditCancellation(error))
				this.dialog.error.textContent = editErrorMessage(error);
		} finally {
			this.dialog.busy(false);
		}
	}
	render(state: ViewerState): void {
		if (
			this.dialog.open &&
			(state.loading || this.controller.documentGeneration !== this.#generation)
		) {
			this.#moreColors?.close();
			this.dialog.close();
		}
	}
}
