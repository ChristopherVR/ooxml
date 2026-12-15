import { defineElement } from '../../registry';
import { defineChartPicker } from '../../dialog/chart-picker';
import type {
	OfficeChartPreview,
	OfficeChartValue,
	OfficeUiChartPicker,
} from '../../dialog/chart-picker';
import {
	DEFAULT_INSERT_CHART_KIND,
	GROUPED_INSERT_CHART_KINDS,
	INSERT_CHART_GROUPINGS,
	INSERT_CHART_TYPES,
} from '../render';
import type { InsertChartGrouping, InsertChartKind } from '../render';
import { createInsertDialogFrame, insertDialogText } from '../../dialog/insert-dialog-frame';
import type { InsertDialogFrame, InsertDialogTranslate } from '../../dialog/insert-dialog-frame';

/** Insert and Change Chart Type use the same labels and stacking choices. */
export function configureChartPicker(
	picker: OfficeUiChartPicker,
	types: readonly { id: string; labelKey: string; label: string }[],
	text: (key: string, fallback: string) => string,
) {
	picker.groupedTypes = [...GROUPED_INSERT_CHART_KINDS];
	picker.types = types.map(({ id, labelKey, label }) => ({ id, label: text(labelKey, label) }));
	picker.groupings = INSERT_CHART_GROUPINGS.map(({ id, labelKey, label }) => ({
		id,
		label: text(labelKey, label),
	}));
	picker.labels = {
		chartType: text('pptx.ribbon.chartType', 'Chart type'),
		grouping: text('pptx.chart.grouping', 'Grouping'),
		title: text('pptx.chart.titlePlaceholder', 'Chart title'),
		preview: text('pptx.insertChart.preview', 'Preview'),
	};
}

/** What Insert hands the host: build the chart with `createDefaultChartElement(kind, _, rest)`. */
export interface InsertChartDialogDetail {
	kind: InsertChartKind;
	title: string;
	grouping: InsertChartGrouping;
}
export type InsertChartDialogInsertEvent = CustomEvent<InsertChartDialogDetail>;

export interface PptxUiInsertChartDialogElement extends HTMLElement {
	open: boolean;
	/** The chart type selected when the dialog opens. */
	kind: InsertChartKind;
	translateLabel: InsertDialogTranslate | undefined;
}

type PreviewModule = typeof import('../render/insert-chart-preview');
let previewModule: PreviewModule | undefined;
let previewLoading: Promise<PreviewModule> | undefined;

/**
 * The previews draw with the slide's chart renderer, which a deck without charts never loads, so
 * it loads when the dialog is first built. A failed load is retried on the next build.
 */
function loadPreview(): Promise<PreviewModule> {
	previewLoading ??= import('../render/insert-chart-preview').then(
		(loaded) => (previewModule = loaded),
		(error: unknown) => {
			previewLoading = undefined;
			throw error;
		},
	);
	return previewLoading;
}

/** Sample title of a new chart, as `createDefaultChartElement` writes it. */
const DEFAULT_TITLE = 'Chart Title';

/**
 * `pptx-ui-insert-chart-dialog`: PowerPoint's Insert Chart dialog, the shared
 * `office-ui-chart-picker` (type gallery with live previews drawn by the slide's chart
 * renderer, grouping, title) in the shared dialog. Controlled: the host sets `open` (and
 * optionally `kind` and `translateLabel`); Insert emits `insert-chart` with
 * {@link InsertChartDialogDetail}, and every close (Insert, Cancel, Escape, the backdrop)
 * emits `dialog-close` so the host clears its open state. The host inserts the chart.
 */
export function definePptxInsertChartDialog(registry: CustomElementRegistry): void {
	if (registry.get('pptx-ui-insert-chart-dialog')) {
		return;
	}
	defineChartPicker(registry);

	class InsertChartDialog extends HTMLElement implements PptxUiInsertChartDialogElement {
		static observedAttributes = ['open'];
		#frame: InsertDialogFrame | undefined;
		#picker: OfficeUiChartPicker | undefined;
		#translate: InsertDialogTranslate | undefined;
		#kind: InsertChartKind = DEFAULT_INSERT_CHART_KIND;

		get open(): boolean {
			return this.hasAttribute('open');
		}
		set open(value: boolean) {
			this.toggleAttribute('open', Boolean(value));
		}
		get kind(): InsertChartKind {
			return this.#kind;
		}
		set kind(value: InsertChartKind) {
			this.#kind = INSERT_CHART_TYPES.some((entry) => entry.id === value)
				? value
				: DEFAULT_INSERT_CHART_KIND;
		}
		get translateLabel(): InsertDialogTranslate | undefined {
			return this.#translate;
		}
		set translateLabel(value: InsertDialogTranslate | undefined) {
			if (value === this.#translate) {
				return;
			}
			this.#translate = value;
			this.#sync();
		}

		connectedCallback(): void {
			this.#build();
			this.#sync();
			this.#show();
		}

		attributeChangedCallback(): void {
			if (this.isConnected) {
				this.#show();
			}
		}

		#text(key: string, fallback: string): string {
			return insertDialogText(this.#translate, key, fallback);
		}

		#build(): void {
			if (this.#frame) {
				return;
			}
			const picker = this.ownerDocument.createElement(
				'office-ui-chart-picker',
			) as OfficeUiChartPicker;
			const draw: OfficeChartPreview = (value, size, tile) =>
				previewModule?.insertChartPreviewSvg(this.ownerDocument, value, size, tile, (key) =>
					this.#text(key, key),
				) ?? '';
			picker.drawPreview = draw;
			if (!previewModule) {
				// Setting the same drawer again draws the previews once the renderer is in.
				loadPreview().then(
					() => {
						if (this.#picker === picker) picker.drawPreview = draw;
					},
					() => undefined,
				);
			}
			this.#picker = picker;
			this.#frame = createInsertDialogFrame(
				this,
				picker,
				() => this.#insert(),
				() => this.#closed(),
			);
		}

		#sync(): void {
			const picker = this.#picker;
			if (!picker || !this.#frame) {
				return;
			}
			configureChartPicker(picker, INSERT_CHART_TYPES, (key, fallback) =>
				this.#text(key, fallback),
			);
			this.#frame.sync(
				this.#text('pptx.insertChart.title', 'Insert Chart'),
				this.#text('pptx.smartart.close', 'Close'),
				this.#text('pptx.common.cancel', 'Cancel'),
				this.#text('pptx.common.insert', 'Insert'),
				true,
			);
		}

		#show(): void {
			const frame = this.#frame;
			const picker = this.#picker;
			if (!frame || !picker || frame.dialog.open === this.open) {
				return;
			}
			if (this.open) {
				const value: OfficeChartValue = {
					type: this.#kind,
					grouping: 'clustered',
					title: DEFAULT_TITLE,
				};
				picker.value = value;
			}
			frame.dialog.open = this.open;
			if (this.open) {
				picker.shadowRoot
					?.querySelector<HTMLElement>(`[data-gallery-item="${this.#kind}"]`)
					?.focus();
			}
		}

		#insert(): void {
			const value = this.#picker?.value;
			if (!value) {
				return;
			}
			const kind = INSERT_CHART_TYPES.find((entry) => entry.id === value.type)?.id;
			if (!kind) {
				return;
			}
			const grouping =
				INSERT_CHART_GROUPINGS.find((entry) => entry.id === value.grouping)?.id ?? 'clustered';
			this.dispatchEvent(
				new CustomEvent<InsertChartDialogDetail>('insert-chart', {
					detail: { kind, title: value.title, grouping },
					bubbles: true,
					composed: true,
				}),
			);
			if (this.#frame) {
				this.#frame.dialog.open = false;
			}
			this.#closed();
		}

		#closed(): void {
			this.removeAttribute('open');
			this.dispatchEvent(new CustomEvent('dialog-close', { bubbles: true, composed: true }));
		}
	}

	defineElement(registry, 'pptx-ui-insert-chart-dialog', InsertChartDialog);
}
