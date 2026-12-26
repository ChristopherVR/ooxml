import { html } from 'lit';

import { controlStyles, OfficeElement } from '../../base';
import { defineElement } from '../../registry';
import { watchLiveShow } from '../render';
import type { LiveShowSource } from '../render';
import css from './keep-slides-updated.css?raw';
import { definePptxCheckbox } from './office-aliases';

const TAG = 'pptx-ui-keep-slides-updated';

/** The Keep Slides Updated box of a dialog: the choice waits for the dialog's OK button. */
export interface PptxUiKeepSlidesUpdatedElement extends HTMLElement {
	/** The viewer it belongs to, for a dialog that is drawn outside of it. */
	source: LiveShowSource | undefined;
	/** Takes over the choice. */
	commit(): void;
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-keep-slides-updated': PptxUiKeepSlidesUpdatedElement;
	}
}

class KeepSlidesUpdated extends OfficeElement implements PptxUiKeepSlidesUpdatedElement {
	static override styles = controlStyles(css);
	static override properties = {
		source: { attribute: false },
		choice: { state: true },
	};

	declare source: LiveShowSource | undefined;
	declare private choice: boolean | undefined;
	private found: LiveShowSource | undefined;
	private unwatch: (() => void) | undefined;

	constructor() {
		super();
		this.source = undefined;
		this.choice = undefined;
	}

	override connectedCallback(): void {
		super.connectedCallback();
		this.unwatch = watchLiveShow(this, (source) => {
			this.found = source;
			this.requestUpdate();
		});
	}

	override disconnectedCallback(): void {
		this.unwatch?.();
		this.unwatch = undefined;
		// The dialog was closed without OK. Some keep the element and show it again later.
		this.choice = undefined;
		super.disconnectedCallback();
	}

	commit(): void {
		if (this.choice !== undefined) (this.source ?? this.found)?.setKeepUpdated(this.choice);
		this.choice = undefined;
	}

	protected override render() {
		const view = (this.source ?? this.found)?.view();
		const isEnabled = view?.isEnabled ?? false;
		const isChecked = (isEnabled ? this.choice : undefined) ?? view?.isChecked ?? false;
		return html`<label title=${view?.hint ?? ''} aria-disabled=${String(!isEnabled)}
			><pptx-ui-checkbox
				aria-label=${view?.label ?? ''}
				aria-description=${view?.hint ?? ''}
				.checked=${isChecked}
				.disabled=${!isEnabled}
				@change=${(event: Event) => {
					event.stopPropagation();
					this.choice = (event.currentTarget as HTMLInputElement).checked;
				}}
			></pptx-ui-checkbox
			><span>${view?.label ?? ''}</span></label
		>`;
	}
}

/** For the OK button of Set Up Slide Show: takes over what the box in the dialog says. */
export function commitKeepSlidesUpdated(page: ParentNode = document): void {
	page.querySelectorAll<PptxUiKeepSlidesUpdatedElement>(TAG).forEach((box) => box.commit());
}

export function definePptxKeepSlidesUpdated(registry: CustomElementRegistry): void {
	if (registry.get(TAG)) return;
	definePptxCheckbox(registry);
	defineElement(registry, TAG, KeepSlidesUpdated);
}
