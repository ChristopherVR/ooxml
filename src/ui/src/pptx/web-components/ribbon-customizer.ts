import { html, nothing } from 'lit';
import { OfficeElement, controlStyles } from '../../base';
import { defineOnce } from '../../registry';
import type { RibbonLayoutChangeEvent } from '../../ribbon/customize/customizer';
import { loadForCommand } from '../on-demand-loader';
import type { RibbonCustomizerState } from '../render';
import { bridgeCss } from './office-token-bridge';
import css from './ribbon-customizer.css?raw';

export type { RibbonLayoutChangeEvent };

/**
 * `<pptx-ui-ribbon-customizer>`: Options > Customize Ribbon, the customizer Word, Excel and Visio
 * use (`office-ui-ribbon-customizer`) for the tabs of `state` (`buildRibbonCustomizerState`). The
 * customizer loads when the page first shows. Its `office-ribbon-layout` event carries the whole
 * layout after each edit; the binding hands that to the options store (`setRibbonLayout`).
 */
export class PptxUiRibbonCustomizer extends OfficeElement {
	static override styles = controlStyles(bridgeCss('pptx-ui-ribbon-customizer') + css);
	static override properties = { state: { attribute: false }, ready: { state: true } };

	declare state: RibbonCustomizerState | undefined;
	declare ready: boolean;
	#loading: AbortController | undefined;

	constructor() {
		super();
		this.ready = false;
	}

	override connectedCallback(): void {
		super.connectedCallback();
		if (!this.ready) void this.#load();
	}

	override disconnectedCallback(): void {
		this.#loading?.abort();
		super.disconnectedCallback();
	}

	async #load(): Promise<void> {
		const { signal } = (this.#loading = new AbortController());
		const key = 'pptx.options.ribbon.label';
		const title = this.state?.translate(key);
		const code = await loadForCommand(() => import('../../ribbon/customize/customizer'), {
			host: this,
			title: title && title !== key ? title : 'Customize Ribbon',
			translate: (name) => this.state?.translate(name),
			signal,
		});
		if (!code) return;
		code.defineRibbonCustomizer();
		this.ready = true;
	}

	protected override render() {
		if (!this.ready || !this.state) return nothing;
		return html`<office-ui-ribbon-customizer
			product="powerpoint"
			tabs-only
			locale=${this.state.locale}
			.catalog=${this.state.catalog}
			.layout=${this.state.layout}
		></office-ui-ribbon-customizer>`;
	}
}

export function definePptxRibbonCustomizer(registry: CustomElementRegistry): void {
	defineOnce(registry, 'pptx-ui-ribbon-customizer', () => PptxUiRibbonCustomizer);
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-ribbon-customizer': PptxUiRibbonCustomizer;
	}
}
