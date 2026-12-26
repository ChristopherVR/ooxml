import { defineElement } from '../../registry';
import { defineRibbonSection } from '../../ribbon/ribbon-section';
import type { OfficeUiRibbonSection } from '../../ribbon/ribbon-section';

import { preserveInlineSymbolCaret } from '../render/inline-symbol';
import {
	editorRootOf,
	INK_VISIBILITY_EVENT,
	inkHidden,
	setInkHidden,
} from '../render/ink-visibility';
import type { RibbonGroupView } from '../render/ribbon-command-view';
import type { RibbonCommandRequestEvent } from './office-alias-types';
import {
	definePptxContextMenu,
	definePptxRibbonCommand,
	definePptxRibbonGroup,
} from './office-aliases';
import { openRibbonMenu, withMenuArrows } from './ribbon-menu-arrow';

/** Commands that read the text selected in the shape being edited, which must stay open. */
const USES_CARET =
	'[data-ribbon-control="review.proofing.thesaurus"], [data-ribbon-control="review.language.translate"]';

const HIDE_INK = 'review.ink.hideInk';

export interface PptxUiRibbonSectionElement extends HTMLElement {
	groups: readonly RibbonGroupView[];
	/** Run a row of a split button's menu; one that is disabled opens the menu, with its reason. */
	runMenuRow(id: string): void;
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-ribbon-section': PptxUiRibbonSectionElement;
	}
}

/**
 * `pptx-ui-ribbon-section`: the shared keyed `office-ui-ribbon-section` building pptx groups
 * and commands, so the `data-ribbon-group` / `data-ribbon-control` customization ids and the
 * existing intent events stay unchanged. A command with a `menu` gets an arrow beside it; a row
 * chosen there is sent as a `command-request` with the row's id.
 */
export function definePptxRibbonSection(registry: CustomElementRegistry): void {
	if (registry.get('pptx-ui-ribbon-section')) {
		return;
	}
	definePptxRibbonGroup(registry);
	definePptxRibbonCommand(registry);
	definePptxContextMenu(registry);
	defineRibbonSection(registry);
	const Base = registry.get('office-ui-ribbon-section') as unknown as typeof OfficeUiRibbonSection;
	class PptxRibbonSection extends Base {
		static override groupTag = 'pptx-ui-ribbon-group';
		static override commandTag = 'pptx-ui-ribbon-command';
		static override groupIdAttribute = 'data-ribbon-group';
		static override commandIdAttribute = 'data-ribbon-control';
		#root: Element | null = null;
		#groups: readonly RibbonGroupView[] = [];
		#menus: ReturnType<typeof withMenuArrows>['menus'] = new Map();
		#openMenu: string | undefined;
		#closeMenu: (() => void) | undefined;
		readonly #syncInk = () => {
			const button = this.querySelector(`[data-ribbon-control="${HIDE_INK}"]`);
			if (!button) return;
			const hidden = inkHidden(this);
			button.toggleAttribute('active', hidden);
			button.setAttribute('pressed', String(hidden));
		};
		constructor() {
			super();
			this.addEventListener('pointerdown', (event) => {
				if (event.target instanceof Element && event.target.closest(USES_CARET))
					preserveInlineSymbolCaret(event, this.ownerDocument);
			});
			// Added before a binding can listen, so neither Hide Ink nor an arrow reaches its handler.
			this.addEventListener('command-request', (event) => {
				const { id } = (event as RibbonCommandRequestEvent).detail;
				const menu = this.#menus.get(id);
				if (!menu && id !== HIDE_INK) return;
				event.stopImmediatePropagation();
				if (menu) this.#toggleMenu(id);
				else setInkHidden(this, !inkHidden(this));
			});
		}
		#request(id: string): void {
			this.dispatchEvent(
				new CustomEvent('command-request', { detail: { id }, bubbles: true, composed: true }),
			);
		}
		runMenuRow(id: string): void {
			for (const [arrow, menu] of this.#menus) {
				const row = menu.items.find((item) => item.id === id);
				if (!row) continue;
				if (!row.disabled) this.#request(id);
				else if (this.#openMenu !== arrow) this.#toggleMenu(arrow);
			}
		}
		#arrow(id: string): Element | null {
			return this.querySelector(`[data-ribbon-control="${CSS.escape(id)}"]`);
		}
		#toggleMenu(id: string): void {
			const menu = this.#menus.get(id);
			const arrow = this.#arrow(id);
			const wasOpen = this.#openMenu === id;
			this.#closeMenu?.();
			if (!menu || !arrow || wasOpen) return;
			arrow.setAttribute('expanded', 'true');
			this.#openMenu = id;
			this.#closeMenu = openRibbonMenu(
				arrow,
				this.#root ?? this.ownerDocument.body,
				menu,
				(row) => this.#request(row),
				() => {
					this.#closeMenu = undefined;
					this.#openMenu = undefined;
					arrow.setAttribute('expanded', 'false');
				},
			);
		}
		override get groups() {
			return this.#groups;
		}
		override set groups(value) {
			this.#groups = value ?? [];
			const { groups, menus } = withMenuArrows(this.#groups);
			this.#menus = menus;
			super.groups = groups;
			for (const id of menus.keys()) {
				const arrow = this.#arrow(id);
				arrow?.toggleAttribute('icon-only', true);
				// The binding draws again while the menu is open.
				if (this.#openMenu === id) arrow?.setAttribute('expanded', 'true');
			}
			if (this.#openMenu && !menus.has(this.#openMenu)) this.#closeMenu?.();
			this.#syncInk();
		}
		override connectedCallback(): void {
			super.connectedCallback();
			this.#root = editorRootOf(this);
			this.#root?.addEventListener(INK_VISIBILITY_EVENT, this.#syncInk);
			this.#syncInk();
		}
		override disconnectedCallback(): void {
			super.disconnectedCallback();
			this.#closeMenu?.();
			this.#root?.removeEventListener(INK_VISIBILITY_EVENT, this.#syncInk);
			this.#root = null;
		}
	}
	defineElement(registry, 'pptx-ui-ribbon-section', PptxRibbonSection);
}
