import { html, nothing } from 'lit';

import { OfficeElement } from '../../base';
import { defineDialog } from '../../dialog/dialog';
import { defineDialogFooter } from '../../dialog/dialog-footer';
import { definer } from '../../registry';
import css from '../coach/coach-dialog.css?raw';
import { themedCoachStyles } from '../coach/coach-start';
import type { MicrophoneRequestState } from '../coach/microphone-request';
import type { NarrationText } from './narration-text';

export interface NarrationStartView extends Omit<MicrophoneRequestState, 'failure'> {
	text: NarrationText;
	/** Others are in the presentation. */
	isShared: boolean;
	failure?: MicrophoneRequestState['failure'] | 'noShow';
}

/** The dialog before a recording: `narration-start` and `narration-close`. */
export class PptxUiNarrationStart extends OfficeElement {
	static override styles = themedCoachStyles(css);
	static override properties = { view: { attribute: false } };
	declare view: NarrationStartView | undefined;

	constructor() {
		super();
		this.view = undefined;
	}

	protected override render() {
		const { view } = this;
		if (!view) return nothing;
		const { text, isShared, failure, isBusy, isReady } = view;
		return html`<office-ui-dialog
			open
			lang=${text.lang}
			heading=${text.t('title')}
			close-label=${text.t('close')}
			@office-dialog-close=${(event: Event) => {
				event.stopPropagation();
				this.fire('narration-close', undefined);
			}}
		>
			<p>${text.t('intro')}</p>
			<p>${text.t('replaces')}</p>
			<p class="note">${text.t('private')}${isShared ? html` ${text.t('shared')}` : nothing}</p>
			<div role="alert"
				>${failure ? html`<p class="error">${text.t(failure)}</p>` : nothing}${
					isReady ? html`<p>${text.t('ready')}</p>` : nothing
				}</div
			>
			<office-ui-dialog-footer
				slot="footer"
				.state=${{
					actions: [
						{ id: 'start', label: text.t('start'), variant: 'primary', busy: isBusy === true },
					],
				}}
				@office-dialog-footer-request=${() => this.fire('narration-start', undefined)}
			></office-ui-dialog-footer>
		</office-ui-dialog>`;
	}
}

export const defineNarrationStart = definer('pptx-ui-narration-start', () => PptxUiNarrationStart, [
	defineDialog,
	defineDialogFooter,
]);
