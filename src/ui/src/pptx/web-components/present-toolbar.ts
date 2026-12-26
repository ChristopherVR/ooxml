import { defineElement } from '../../registry';
import type { PresentToolbarIntent, PresentToolbarViewState } from '../render';
import { attachControlStyles } from './control-styles';
import { createLiveShowControls } from './live-show-controls';
import { PRESENT_TOOLBAR_STYLES } from './present-toolbar-styles';
import { createPresentToolbarView } from './present-toolbar-view';

export type PresentToolbarRequestEvent = CustomEvent<PresentToolbarIntent>;
export interface PptxUiPresentToolbarElement extends HTMLElement {
	state: PresentToolbarViewState;
	/** Close an open colour palette, e.g. when the host auto-hides the bar. */
	closePalettes(): void;
}
declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-present-toolbar': PptxUiPresentToolbarElement;
	}
}

/**
 * The floating slide-show toolbar: previous/next with a counter, the elapsed
 * readout, the annotation tools with their colour palettes, Blackboard, Clear,
 * the optional presenter-view toggle and End. It renders from the shared
 * `PRESENT_TOOLBAR_CONTROLS` inventory and keeps each control's
 * `data-pptx-present-control` id. Hosts keep the auto-hide wrapper, the
 * annotation model and every effect; each activation emits one bubbling,
 * composed `present-toolbar-request` intent. Palettes are element state: they
 * close on a tool choice, a swatch pick, Blackboard, an outside mousedown and
 * `closePalettes()`. On a narrow screen (`PRESENT_TOOLBAR_COMPACT_QUERY`) the tools in
 * `PRESENT_TOOLBAR_COLLAPSIBLE` fold into a panel opened by a More button
 * (`data-pptx-present-more`, not an inventory slot), so the bar fits a phone; tool
 * choices, an outside press, Escape and `closePalettes()` close that panel too.
 * The host is the toolbar: it carries `data-pptx-present-toolbar`,
 * `role="toolbar"` and its accessible name.
 */
export function definePptxPresentToolbar(registry: CustomElementRegistry): void {
	if (registry.get('pptx-ui-present-toolbar')) {
		return;
	}
	class PresentToolbar extends HTMLElement implements PptxUiPresentToolbarElement {
		private model: PresentToolbarViewState = {
			current: 0,
			total: 0,
			tool: 'none',
			penColor: '#ff0000',
			highlighterColor: '#ffff00',
			hasAnnotations: false,
			blackout: 'none',
			startTime: null,
		};
		private readonly view = createPresentToolbarView(this.ownerDocument, (intent) =>
			this.dispatchEvent(
				new CustomEvent('present-toolbar-request', {
					detail: intent,
					bubbles: true,
					composed: true,
				}),
			),
		);
		private readonly live = createLiveShowControls(this.ownerDocument);
		private tick: number | undefined;
		private readonly onOutside = (event: Event): void => {
			if (!event.composedPath().includes(this.view.bar)) {
				this.view.closePalettes();
			}
		};
		constructor() {
			super();
			const root = this.attachShadow({ mode: 'open' });
			attachControlStyles(root, PRESENT_TOOLBAR_STYLES);
			this.view.placeUpdate(this.live.update, this.live.status);
			root.append(this.view.bar);
		}
		get state() {
			return this.model;
		}
		set state(value: PresentToolbarViewState) {
			this.model = value;
			this.render();
		}
		closePalettes(): void {
			this.view.closePalettes();
		}
		connectedCallback(): void {
			this.render();
			this.live.connect(this);
			this.ownerDocument.addEventListener('mousedown', this.onOutside, true);
			const view = this.ownerDocument.defaultView;
			this.tick = view?.setInterval(() => this.view.renderElapsed(this.model.startTime), 1000);
		}
		disconnectedCallback(): void {
			this.live.disconnect();
			this.ownerDocument.removeEventListener('mousedown', this.onOutside, true);
			this.ownerDocument.defaultView?.clearInterval(this.tick);
			this.tick = undefined;
		}
		private render(): void {
			const t = this.model.translate ?? ((key: string) => key);
			this.dataset.pptxPresentToolbar = '';
			// The host is the toolbar. Named so a screen reader announces the bar rather
			// than a run of anonymous buttons, and only programmatically focusable: a
			// running show keeps keyboard focus on the stage, where the navigation keys
			// are bound.
			this.setAttribute('role', 'toolbar');
			this.setAttribute('aria-label', t('pptx.toolbar.presentationToolbarAria'));
			this.tabIndex = -1;
			this.view.render(this.model);
		}
	}
	defineElement(registry, 'pptx-ui-present-toolbar', PresentToolbar);
}
