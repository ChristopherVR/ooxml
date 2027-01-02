import { html, type PropertyValues } from 'lit';
import { OfficeElement, controlStyles } from '../../base';
import { defineOnce } from '../../registry';
import css from './cameo-still.css?raw';
import { cameoPicture, cameoViewer, watchCameoPicture } from './cameo-stills';

/** The last camera picture of a Cameo, on a thumbnail of its slide. Never opens the camera. */
export class PptxUiCameoStill extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		cameoId: { type: String, attribute: 'cameo-id' },
		picture: { state: true },
	};

	declare cameoId?: string;
	declare private picture?: string;
	#unwatch?: () => void;

	override connectedCallback(): void {
		super.connectedCallback();
		// A picture or a PDF of the slide shows the poster, as the file does.
		this.setAttribute('data-export-ignore', 'true');
		this.#watch();
	}

	override disconnectedCallback(): void {
		this.#unwatch?.();
		super.disconnectedCallback();
	}

	override updated(changed: PropertyValues): void {
		if (changed.has('cameoId') && this.isConnected) this.#watch();
	}

	override render() {
		return this.picture ? html`<img src=${this.picture} alt="" draggable="false" />` : html``;
	}

	#watch() {
		this.#unwatch?.();
		const id = this.cameoId;
		if (!id) return;
		const viewer = cameoViewer(this);
		const show = () => (this.picture = cameoPicture(viewer, id));
		this.#unwatch = watchCameoPicture(viewer, id, show);
		show();
	}
}

export function definePptxCameoStill(registry: CustomElementRegistry): void {
	defineOnce(registry, 'pptx-ui-cameo-still', () => PptxUiCameoStill);
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-cameo-still': PptxUiCameoStill;
	}
}
