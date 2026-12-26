import { html, nothing } from 'lit';

import { OfficeElement } from '../../base';
import { defineDialog } from '../../dialog/dialog';
import { defineDialogFooter } from '../../dialog/dialog-footer';
import { definer } from '../../registry';
import css from '../coach/coach-dialog.css?raw';
import { themedCoachStyles } from '../coach/coach-start';
import type { NarrationText } from './narration-text';

export interface NarrationResultView {
	text: NarrationText;
	/** What is still done to the sound. The slides are there once it is over. */
	progress: string | undefined;
	/** What went wrong with all of it. */
	notice: string | undefined;
	slides: readonly { readonly label: string; readonly problem?: string | undefined }[];
	/** The person decided before the sound was ready. */
	isBusy: boolean;
}

/** The dialog after a recording: `narration-keep` and `narration-discard`. */
export class PptxUiNarrationResult extends OfficeElement {
	static override styles = themedCoachStyles(css);
	static override properties = { view: { attribute: false } };
	declare view: NarrationResultView | undefined;

	constructor() {
		super();
		this.view = undefined;
	}

	protected override render() {
		const { view } = this;
		if (!view) return nothing;
		const { text, progress, notice, slides, isBusy } = view;
		const isEmpty = !progress && !slides.length;
		return html`<office-ui-dialog
			open
			lang=${text.lang}
			heading=${text.t('result')}
			close-label=${text.t('close')}
			@office-dialog-close=${(event: Event) => {
				event.stopPropagation();
				// It goes once the sound is on the slides.
				event.preventDefault();
				this.fire('narration-keep', undefined);
			}}
		>
			<div role="alert">${notice ? html`<p class="error">${notice}</p>` : nothing}</div>
			<p>${text.t(isEmpty ? 'nothing' : 'keepQuestion')}</p>
			<p role="status" class="note">${progress ?? ''}</p>
			${
				slides.length
					? html`<div class="sections" tabindex="0" role="group" aria-label=${text.t('result')}
							><ul
								>${slides.map(
									({ label, problem }) =>
										html`<li
											>${label}${problem ? html`<p class="warning">${problem}</p>` : nothing}</li
										>`,
								)}</ul
							></div
						>`
					: nothing
			}
			<office-ui-dialog-footer
				slot="footer"
				.state=${{
					actions: isEmpty
						? [{ id: 'keep', label: text.t('close'), variant: 'primary' }]
						: [
								// First, so that Enter keeps what was recorded.
								{ id: 'keep', label: text.t('keep'), variant: 'primary', busy: isBusy },
								{ id: 'discard', label: text.t('discard') },
							],
				}}
				@office-dialog-footer-request=${(event: CustomEvent<{ id: string }>) =>
					this.fire(event.detail.id === 'keep' ? 'narration-keep' : 'narration-discard', undefined)}
			></office-ui-dialog-footer>
		</office-ui-dialog>`;
	}
}

export const defineNarrationResult = definer(
	'pptx-ui-narration-result',
	() => PptxUiNarrationResult,
	[defineDialog, defineDialogFooter],
);
