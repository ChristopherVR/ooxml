import { html } from 'lit';
import { OfficeElement, controlStyles } from '../../base';
import { defineElement } from '../../registry';
import { openOfficeAddIns, officeAddInsMount } from '../../ribbon/add-in-dialog';
import { canRequestHome, homeControlKey, homeLabel } from '../render';
import type { RibbonHomeFamily, RibbonHomeIntent, RibbonHomeViewState } from '../render';
import type { HomeLayoutArtwork } from './ribbon-home-layout';
import { attachRibbonHomeStyles } from './ribbon-home-styles';
import css from './ribbon-home.css?raw';
import { createRibbonHomeView } from './ribbon-home-view';

export type RibbonHomeRequestEvent = CustomEvent<RibbonHomeIntent>;
/** Emitted when one of the element's own popovers opens or closes. */
export type RibbonHomePopupEvent = CustomEvent<{ id: string; open: boolean }>;
export interface PptxUiRibbonHomeElement extends HTMLElement {
	state: RibbonHomeViewState;
	/** Draws a layout's real artwork inside a gallery tile; the host owns element rendering. */
	layoutArtwork: HomeLayoutArtwork | undefined;
	/** Wrapper (or button) of a control id. */
	anchor(id: string): HTMLElement | undefined;
}
declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-ribbon-home-clipboard': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-font': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-paragraph': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-editing': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-add-ins': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-slides': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-drawing': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-arrange-align': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-arrange-flip': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-arrange-order': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-arrange-edit': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-font-picker': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-arrange-painter': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-arrange-shape': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-picture-size': PptxUiRibbonHomeElement;
		'pptx-ui-ribbon-home-chart-selection': PptxUiRibbonHomeElement;
	}
}

/** Controlled Home command strips; document edits stay with the host that listens. */
export function definePptxRibbonHome(
	registry: CustomElementRegistry,
	family: RibbonHomeFamily,
): void {
	const tag = `pptx-ui-ribbon-home-${family}`;
	if (registry.get(tag)) {
		return;
	}
	// The view stays in the light DOM (slotted), so host customization and layout selectors reach it.
	class RibbonHome extends OfficeElement implements PptxUiRibbonHomeElement {
		static override styles = controlStyles(css);
		private model: RibbonHomeViewState = { controls: {} };
		layoutArtwork: HomeLayoutArtwork | undefined;
		private readonly view = createRibbonHomeView(
			this.ownerDocument,
			family,
			(picked) => {
				const half =
					picked.value === undefined &&
					this.model.controls[homeControlKey(picked)]?.pressed === 'mixed';
				const intent: RibbonHomeIntent = half ? { ...picked, mixed: true } : picked;
				if (canRequestHome(family, this.model, intent)) {
					if (intent.id === 'home.addIns.addIns') {
						const host = officeAddInsMount(this);
						if (host)
							void openOfficeAddIns(
								host,
								'myAddIns',
								(label) => homeLabel(this.model, `pptx.addIns.${label}`, label),
								'powerpoint',
								homeLabel(this.model, 'pptx.addIns.manifestLocale', 'en'),
							);
						return;
					}
					this.dispatchEvent(
						new CustomEvent('home-request', { detail: intent, bubbles: true, composed: true }),
					);
				}
			},
			(id, open) =>
				this.dispatchEvent(
					new CustomEvent('home-popup', { detail: { id, open }, bubbles: true, composed: true }),
				),
			() => this.layoutArtwork,
		);
		anchor(id: string): HTMLElement | undefined {
			return this.view.anchor(id);
		}
		get state() {
			return this.model;
		}
		set state(value: RibbonHomeViewState) {
			this.model = value;
			this.sync();
		}
		protected override render() {
			return html`<slot></slot>`;
		}
		override connectedCallback(): void {
			super.connectedCallback();
			attachRibbonHomeStyles(this.ownerDocument);
			this.sync();
		}
		private sync(): void {
			if (!this.contains(this.view.root)) {
				this.append(this.view.root);
			}
			this.view.sync(this.model);
		}
	}
	defineElement(registry, tag, RibbonHome);
}

export const definePptxRibbonHomeClipboard = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'clipboard');
export const definePptxRibbonHomeFont = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'font');
export const definePptxRibbonHomeParagraph = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'paragraph');
export const definePptxRibbonHomeEditing = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'editing');
export const definePptxRibbonHomeAddIns = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'add-ins');
export const definePptxRibbonHomeSlides = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'slides');
export const definePptxRibbonHomeDrawing = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'drawing');
export const definePptxRibbonHomeArrangeAlign = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'arrange-align');
export const definePptxRibbonHomeArrangeFlip = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'arrange-flip');
export const definePptxRibbonHomeArrangeOrder = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'arrange-order');
export const definePptxRibbonHomeArrangeEdit = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'arrange-edit');
export const definePptxRibbonHomeFontPicker = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'font-picker');
export const definePptxRibbonHomeArrangePainter = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'arrange-painter');
export const definePptxRibbonHomeArrangeShape = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'arrange-shape');
export const definePptxRibbonHomePictureSize = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'picture-size');
export const definePptxRibbonHomeChartSelection = (registry: CustomElementRegistry) =>
	definePptxRibbonHome(registry, 'chart-selection');
