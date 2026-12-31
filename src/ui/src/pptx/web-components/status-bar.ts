import { defineElement } from '../../registry';
import { AccessibilityWatch, type AccessibilityStatus } from '../../chrome/accessibility-watch';
import { defineStatusBar } from '../../chrome/status-bar';
import type { OfficeStatusBarState, OfficeStatusButton } from '../../chrome/status-bar';
import { registerIcon } from '../../icons';

import { collectAccessibilityIssues } from '../render/accessibility-issues';
import type { StatusBarControlId, StatusBarIntent, StatusBarViewState } from '../render';
import { attachControlStyles } from './control-styles';
import { bridgeCss } from './office-token-bridge';
import { STATUS_BAR_ICON_PATHS } from './status-bar-icons';

export type StatusBarRequestEvent = CustomEvent<StatusBarIntent>;
export interface PptxUiStatusBarElement extends HTMLElement {
	state: StatusBarViewState;
}
declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-status-bar': PptxUiStatusBarElement;
	}
}

const ICON_PREFIX = 'pptx:status-';
const ACCESSIBILITY_TEXT: Record<AccessibilityStatus, string> = {
	good: 'pptx.statusBar.accessibilityGood',
	investigate: 'pptx.statusBar.accessibilityInvestigate',
};
const EMPTY_STATE: StatusBarViewState = { slideCount: 0, activeSlideIndex: 0, saveText: '' };

/** The pptx model (slide counter, views, i18n keys) resolved into the shared bar's state. */
export function officeStatusBarState(
	state: StatusBarViewState,
	accessibility?: AccessibilityStatus,
): OfficeStatusBarState {
	const t = state.translate ?? ((key: string) => key);
	const count = Math.max(0, state.slideCount);
	const views = state.showViewModes !== false;
	const view = (id: StatusBarControlId, labelKey: string, shown = true): OfficeStatusButton => ({
		id,
		icon: `${ICON_PREFIX}${id}`,
		label: t(labelKey),
		pressed: state.viewMode === id,
		hidden: !views || !shown,
	});
	return {
		items: [
			{
				id: 'counter',
				live: true,
				text:
					count > 0
						? t('pptx.statusBar.slideOf', {
								current: Math.min(Math.max(state.activeSlideIndex, 0) + 1, count),
								total: count,
							})
						: t('pptx.statusBar.noSlides'),
			},
			{ id: 'language', text: t('pptx.statusBar.language'), narrowHide: true },
			...(accessibility
				? [
						{
							id: 'accessibility',
							text: t(ACCESSIBILITY_TEXT[accessibility]),
							title: t('pptx.statusBar.showAccessibility'),
							action: true,
							narrowHide: true,
						},
					]
				: []),
			{ id: 'save', text: state.saveText, tone: state.saveKind, narrowHide: true },
			// The deck is already shown; its webfonts are still on their way.
			...(state.fontText
				? [
						{
							id: 'fonts',
							text: state.fontText,
							title: state.fontTitle,
							tone: 'saving' as const,
							narrowHide: true,
						},
					]
				: []),
			// Announced politely and only on steps worth hearing; the visible text above is not live.
			{ id: 'save-live', text: state.saveAnnouncement ?? '', live: true, srOnly: true },
		],
		toggles: [
			{
				id: 'notes',
				icon: `${ICON_PREFIX}notes`,
				label: t('pptx.statusBar.toggleNotes'),
				text: t('pptx.notes.title'),
				pressed: state.notesExpanded === true,
				hidden: !state.showNotes,
			},
		],
		// Every control stays rendered and named; gating only hides it.
		views: [
			view('normal', 'pptx.statusBar.normalView'),
			view('sorter', 'pptx.statusBar.slideSorter', state.showSorter !== false),
			view('slideShow', 'pptx.statusBar.slideShow', state.showSlideShow !== false),
		],
		zoom: {
			percent: state.zoomPercent ?? 100,
			hidden: state.zoomPercent === undefined,
			outLabel: t('pptx.statusBar.zoomOut'),
			fitLabel: t('pptx.statusBar.zoomToFit'),
			inLabel: t('pptx.statusBar.zoomIn'),
			outIcon: `${ICON_PREFIX}zoomOut`,
			inIcon: `${ICON_PREFIX}zoomIn`,
		},
	};
}

/**
 * `pptx-ui-status-bar`: the shared `office-ui-status-bar` in controlled mode under its published
 * pptx contract. Hosts set a `StatusBarViewState` and own every effect; activation emits one
 * bubbling, composed `status-request` `{ id }`. The `collaboration` slot holds the host's
 * connection indicator. While the state names slides to check, the bar checks them in the pauses of
 * the work and shows the result; activating that asks for the findings (`accessibility`).
 */
export function definePptxStatusBar(registry: CustomElementRegistry): void {
	if (registry.get('pptx-ui-status-bar')) {
		return;
	}
	for (const [name, d] of Object.entries(STATUS_BAR_ICON_PATHS)) {
		registerIcon(`${ICON_PREFIX}${name}`, { d, viewBox: '0 0 16 16' });
	}
	defineStatusBar(registry);
	const Base = registry.get('office-ui-status-bar') as unknown as new () => HTMLElement & {
		connectedCallback(): void;
		disconnectedCallback(): void;
	};
	const setShared = Object.getOwnPropertyDescriptor(Base.prototype, 'state')!.set!;
	class PptxStatusBar extends Base {
		static activateEvent = 'status-request';
		#model: StatusBarViewState = EMPTY_STATE;
		#accessibility: AccessibilityStatus | undefined;
		readonly #watch = new AccessibilityWatch({
			revision: () => this.#model.accessibilitySlides,
			check: () =>
				collectAccessibilityIssues(this.#model.accessibilitySlides ?? []).filter(
					({ severity }) => severity !== 'tip',
				).length,
			show: (status) => {
				this.#accessibility = status;
				this.#render();
			},
		});
		constructor() {
			super();
			if (this.shadowRoot) {
				attachControlStyles(this.shadowRoot, bridgeCss('pptx-ui-status-bar'));
			}
		}
		override connectedCallback(): void {
			super.connectedCallback();
			// A host that never sets state still gets the controlled bar; constructors may not
			// add attributes, so the first sync waits for connection.
			this.#sync();
		}
		override disconnectedCallback(): void {
			super.disconnectedCallback();
			this.#watch.stop();
		}
		get state(): StatusBarViewState {
			return this.#model;
		}
		set state(value: StatusBarViewState) {
			this.#model = value;
			this.#sync();
		}
		#sync(): void {
			this.#render();
			this.#watch.enabled = this.isConnected && this.#model.accessibilitySlides !== undefined;
			this.#watch.touch();
		}
		#render(): void {
			setShared.call(this, officeStatusBarState(this.#model, this.#accessibility));
		}
	}
	defineElement(registry, 'pptx-ui-status-bar', PptxStatusBar);
}
