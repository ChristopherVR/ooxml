import { html, nothing, type PropertyValues } from 'lit';
import { repeat } from 'lit/directives/repeat.js';

import { controlStyles, OfficeElement } from '../../base';
import { defineElement } from '../../registry';
import { legacyThemeBridge } from '../../theme';
import { withOfficeThemeCss } from '../theme/office-css';
import css from './designer-pane.css?raw';
import { attachNarrowSheet } from './designer-place';

const TAG = 'pptx-ui-designer-pane';

export interface DesignerPaneIdea {
	id: string;
	/** The kind of design, as a tooltip and in place of a preview that is not there yet. */
	name: string;
	/** What a screen reader says: the kind and its place among the ideas. */
	label: string;
	isApplied: boolean;
	/** Source of the preview picture. */
	preview: string | undefined;
}

/** All the pane shows, with its texts in the language `lang`. */
export interface DesignerPaneView {
	lang: string;
	title: string;
	closeLabel: string;
	listLabel: string;
	/** Undefined when every idea is shown. */
	moreLabel: string | undefined;
	isBusy: boolean;
	/** In place of ideas: that they are on their way, or why there are none. */
	status: string | undefined;
	/** Who gets the text of the slide, above the ideas. */
	disclosure: string | undefined;
	/** That the host's provider did not answer, below them. */
	failure: string | undefined;
	/** Width of a slide over its height. */
	ratio: number;
	ideas: readonly DesignerPaneIdea[];
}

export interface PptxUiDesignerPaneElement extends HTMLElement {
	view: DesignerPaneView | undefined;
	/** Says `message` to screen readers without moving the focus. */
	announce(message: string): void;
	/** Moves the focus to the heading. */
	focusTitle(): void;
	addEventListener(
		type: 'designer-pick',
		listener: (event: CustomEvent<{ id: string }>) => void,
	): void;
	/** `designer-more`, `designer-close`, and `designer-leave` for Escape. */
	addEventListener(type: string, listener: EventListenerOrEventListenerObject | null): void;
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-designer-pane': PptxUiDesignerPaneElement;
	}
}

/** The Design Ideas pane: draws a {@link DesignerPaneView} and says what the user does. */
class DesignerPane extends OfficeElement {
	static override styles = controlStyles(
		`${withOfficeThemeCss(legacyThemeBridge(':host > *', '--_pptx-'), ':host')}\n${css}`,
	);
	static override properties = {
		view: { attribute: false },
		position: { state: true },
		message: { state: true },
	};

	declare view: DesignerPaneView | undefined;
	/** The idea that Tab stops at. */
	declare private position: number;
	declare private message: string;
	private detach: (() => void) | undefined;
	private focused: Element | null = null;

	constructor() {
		super();
		this.view = undefined;
		this.position = 0;
		this.message = '';
	}

	override connectedCallback(): void {
		super.connectedCallback();
		this.detach = attachNarrowSheet(this);
	}

	override disconnectedCallback(): void {
		this.detach?.();
		this.detach = undefined;
		super.disconnectedCallback();
	}

	protected override willUpdate(changed: PropertyValues): void {
		super.willUpdate(changed);
		this.focused = this.shadowRoot?.activeElement ?? null;
	}

	protected override updated(changed: PropertyValues): void {
		super.updated(changed);
		// The idea or button that had the focus is gone; without this the keys of the viewer stop.
		if (this.focused && !this.focused.isConnected)
			this.renderRoot.querySelector('h2')?.focus({ preventScroll: true });
		this.focused = null;
	}

	announce(message: string): void {
		// The same words again are only read when they arrive anew.
		this.message = '';
		void this.updateComplete.then(() => (this.message = message));
	}

	focusTitle(): void {
		void this.updateComplete.then(() =>
			this.renderRoot.querySelector('h2')?.focus({ preventScroll: true }),
		);
	}

	private focusIdea(position: number): void {
		const last = (this.view?.ideas.length ?? 0) - 1;
		this.position = Math.max(0, Math.min(position, last));
		void this.updateComplete.then(() => {
			const idea = this.renderRoot.querySelectorAll<HTMLElement>('[role="option"]')[this.position];
			idea?.focus();
		});
	}

	private pick(position: number): void {
		const idea = this.view?.ideas[position];
		if (!idea) return;
		this.position = position;
		this.fire('designer-pick', { id: idea.id });
	}

	private more(): void {
		const first = this.view?.ideas.length ?? 0;
		this.fire('designer-more', undefined);
		this.focusIdea(first);
	}

	private onKey(event: KeyboardEvent): void {
		if (event.key !== 'Escape' || event.defaultPrevented) return;
		event.preventDefault();
		event.stopPropagation();
		this.fire('designer-leave', undefined);
	}

	private onListKey(event: KeyboardEvent): void {
		if (event.ctrlKey || event.metaKey || event.altKey) return;
		const last = (this.view?.ideas.length ?? 0) - 1;
		const moves: Record<string, number> = {
			ArrowDown: this.position + 1,
			ArrowRight: this.position + 1,
			ArrowUp: this.position - 1,
			ArrowLeft: this.position - 1,
			Home: 0,
			End: last,
		};
		const next = moves[event.key];
		if (next !== undefined) this.focusIdea(next);
		else if (event.key === 'Enter' || event.key === ' ') this.pick(this.position);
		else return;
		event.preventDefault();
		event.stopPropagation();
	}

	private renderIdea(idea: DesignerPaneIdea, index: number, stop: number) {
		return html`<li
			role="option"
			tabindex=${index === stop ? 0 : -1}
			aria-label=${idea.label}
			aria-selected=${String(idea.isApplied)}
			title=${idea.name}
			@click=${() => this.pick(index)}
			@focus=${() => (this.position = index)}
		>
			${
				idea.preview
					? html`<img alt="" draggable="false" src=${idea.preview} />`
					: html`<span class="blank">${idea.name}</span>`
			}
		</li>`;
	}

	protected override render() {
		const { view } = this;
		if (!view) return nothing;
		const stop = Math.min(this.position, view.ideas.length - 1);
		return html`<section
			aria-labelledby="title"
			lang=${view.lang}
			style=${`--_ratio: ${view.ratio}`}
			@keydown=${this.onKey}
		>
			<header>
				<h2 id="title" tabindex="-1">${view.title}</h2>
				<button
					type="button"
					class="close"
					aria-label=${view.closeLabel}
					title=${view.closeLabel}
					@click=${() => this.fire('designer-close', undefined)}
				>
					<svg viewBox="0 0 16 16" aria-hidden="true"><path d="m4 4 8 8m0-8-8 8" /></svg>
				</button>
			</header>
			<div class="content">
				${view.disclosure === undefined ? nothing : html`<p class="note">${view.disclosure}</p>`}
				${view.status === undefined ? nothing : html`<p class="status">${view.status}</p>`}
				${
					view.ideas.length === 0
						? nothing
						: html`<ul
								role="listbox"
								aria-label=${view.listLabel}
								aria-busy=${String(view.isBusy)}
								@keydown=${this.onListKey}
							>
								${repeat(
									view.ideas,
									({ id }) => id,
									(idea, index) => this.renderIdea(idea, index, stop),
								)}
							</ul>`
				}
				${
					view.moreLabel === undefined
						? nothing
						: html`<button type="button" class="more" @click=${this.more}>
								${view.moreLabel}
							</button>`
				}
				${view.failure === undefined ? nothing : html`<p class="note">${view.failure}</p>`}
			</div>
			<div class="message" role="status">${this.message}</div>
		</section>`;
	}
}

export function defineDesignerPane(registry: CustomElementRegistry = customElements): void {
	if (!registry.get(TAG)) defineElement(registry, TAG, DesignerPane);
}
