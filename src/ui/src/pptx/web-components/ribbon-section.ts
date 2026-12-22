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
import { definePptxRibbonCommand, definePptxRibbonGroup } from './office-aliases';

/** Commands that read the text selected in the shape being edited, which must stay open. */
const USES_CARET =
	'[data-ribbon-control="review.proofing.thesaurus"], [data-ribbon-control="review.language.translate"]';

const HIDE_INK = 'review.ink.hideInk';

export interface PptxUiRibbonSectionElement extends HTMLElement {
	groups: readonly RibbonGroupView[];
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-ribbon-section': PptxUiRibbonSectionElement;
	}
}

/**
 * `pptx-ui-ribbon-section`: the shared keyed `office-ui-ribbon-section` building pptx groups
 * and commands, so the `data-ribbon-group` / `data-ribbon-control` customization ids and the
 * existing intent events stay unchanged.
 */
export function definePptxRibbonSection(registry: CustomElementRegistry): void {
	if (registry.get('pptx-ui-ribbon-section')) {
		return;
	}
	definePptxRibbonGroup(registry);
	definePptxRibbonCommand(registry);
	defineRibbonSection(registry);
	const Base = registry.get('office-ui-ribbon-section') as unknown as typeof OfficeUiRibbonSection;
	class PptxRibbonSection extends Base {
		static override groupTag = 'pptx-ui-ribbon-group';
		static override commandTag = 'pptx-ui-ribbon-command';
		static override groupIdAttribute = 'data-ribbon-group';
		static override commandIdAttribute = 'data-ribbon-control';
		#root: Element | null = null;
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
			// Added before a binding can listen, so Hide Ink never reaches its command handler.
			this.addEventListener('command-request', (event) => {
				if ((event as RibbonCommandRequestEvent).detail.id !== HIDE_INK) return;
				event.stopImmediatePropagation();
				setInkHidden(this, !inkHidden(this));
			});
		}
		override get groups() {
			return super.groups;
		}
		override set groups(value) {
			super.groups = value;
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
			this.#root?.removeEventListener(INK_VISIBILITY_EVENT, this.#syncInk);
			this.#root = null;
		}
	}
	defineElement(registry, 'pptx-ui-ribbon-section', PptxRibbonSection);
}
