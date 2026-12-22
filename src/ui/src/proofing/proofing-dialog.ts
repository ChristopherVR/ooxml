import { html, nothing, type TemplateResult } from 'lit';
import { OfficeElement, controlStyles } from '../base';
import { defineDialog } from '../dialog/dialog';
import { definer } from '../registry';
import { proofingText, type ProofingLabel, type ProofingText } from './proofing-strings';
import css from './proofing-dialog.css?raw';

/** What a page needs of the dialog that shows it. */
export interface ProofingPageHost {
	readonly text: ProofingText;
	/** Aborted when the dialog closes, so a service that answers later changes nothing. */
	readonly signal: AbortSignal;
	refresh(): void;
	close(): void;
}

/** One proofing command: what it shows and what its buttons do. */
export interface ProofingPage {
	readonly heading: ProofingLabel;
	/** Starts the page's first request once the dialog shows. */
	open?(host: ProofingPageHost): void;
	/** What a service is doing, or why it did not answer. */
	readonly status?: ProofingLabel | undefined;
	body(host: ProofingPageHost): TemplateResult;
	actions?(host: ProofingPageHost): TemplateResult;
}

/**
 * `<office-ui-proofing-dialog>`: Spelling, Thesaurus, Translate or the user's dictionary, through
 * the services the host supplied (`customization.proofing`). `page` is the command to show and
 * `locale` the language of the dialog. It removes itself when it closes.
 */
export class OfficeUiProofingDialog extends OfficeElement implements ProofingPageHost {
	static override styles = controlStyles(css);
	static override properties = { page: { attribute: false }, locale: { type: String } };
	declare page: ProofingPage | undefined;
	declare locale: string;
	private closing = new AbortController();

	constructor() {
		super();
		this.page = undefined;
		this.locale = 'en';
	}

	get text(): ProofingText {
		return proofingText(this.locale);
	}
	get signal(): AbortSignal {
		return this.closing.signal;
	}

	override connectedCallback(): void {
		if (this.closing.signal.aborted) this.closing = new AbortController();
		super.connectedCallback();
		this.page?.open?.(this);
	}
	override disconnectedCallback(): void {
		this.closing.abort();
		super.disconnectedCallback();
	}

	refresh(): void {
		this.requestUpdate();
	}
	close(): void {
		this.renderRoot.querySelector<HTMLElement & { close(): void }>('office-ui-dialog')?.close();
	}

	protected override render() {
		const { page, text } = this;
		if (!page) return nothing;
		return html`<office-ui-dialog
			open
			heading=${text(page.heading)}
			close-label=${text('Close')}
			@office-dialog-closed=${() => this.remove()}
		>
			<div class="fields">
				${page.body(this)}
				<p class="status" role="status">${page.status ? text(page.status) : ''}</p>
			</div>
			<div class="actions" slot="footer">
				${page.actions?.(this)}
				<button type="button" @click=${() => this.close()}>${text('Close')}</button>
			</div>
		</office-ui-dialog>`;
	}
}

export const defineProofingDialog = definer(
	'office-ui-proofing-dialog',
	() => OfficeUiProofingDialog,
	[defineDialog],
);
