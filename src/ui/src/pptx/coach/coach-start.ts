import { html, nothing } from 'lit';

import { controlStyles, OfficeElement } from '../../base';
import { defineDialog } from '../../dialog/dialog';
import { defineDialogFooter } from '../../dialog/dialog-footer';
import { definer } from '../../registry';
import { legacyThemeBridge } from '../../theme';
import { withOfficeThemeCss } from '../theme/office-css';
import css from './coach-dialog.css?raw';
import type { CoachText } from './coach-text';
import type { MicrophoneFailure } from './microphone';
import type { DeviceSpeech } from './words';

export const themedCoachStyles = (css: string) =>
	controlStyles(
		`${withOfficeThemeCss(legacyThemeBridge(':host > *', '--_pptx-'), ':host')}\n${css}`,
	);

/** What the person can set before a rehearsal. */
export interface CoachChoice {
	language: string;
	showsTips: boolean;
	/** Offered only when they are here. */
	usesProvider?: boolean | undefined;
	usesOnline?: boolean | undefined;
}

export interface CoachStartView {
	text: CoachText;
	languages: ReadonlyArray<{ value: string; label: string }>;
	choice: CoachChoice;
	/** Undefined while the browser is asked. */
	device: DeviceSpeech | undefined;
	providerName: string | undefined;
	failure: MicrophoneFailure | 'noShow' | undefined;
	/** Between a click on Start and the answer about the microphone. */
	isBusy: boolean;
	/** The microphone is there, and only the click that a full screen needs is missing. */
	isReady: boolean;
}

/**
 * The dialog before a rehearsal: `coach-choice` `{ detail: Partial<CoachChoice> }`,
 * `coach-download`, `coach-start` and `coach-close`.
 */
export class PptxUiCoachStart extends OfficeElement {
	static override styles = themedCoachStyles(css);
	static override properties = { view: { attribute: false } };
	declare view: CoachStartView | undefined;

	constructor() {
		super();
		this.view = undefined;
	}

	private choose(choice: Partial<CoachChoice>): void {
		this.fire('coach-choice', choice);
	}

	private check(name: 'showsTips' | 'usesProvider' | 'usesOnline', label: string, isOn: boolean) {
		return html`<label class="check"
			><input
				type="checkbox"
				data-choice=${name}
				.checked=${isOn}
				@change=${(event: Event) =>
					this.choose({ [name]: (event.target as HTMLInputElement).checked })}
			/>${label}</label
		>`;
	}

	/** Who hears the voice, and where the words come from. */
	private words({ text, choice, device, providerName: provider = '' }: CoachStartView) {
		const { usesProvider, usesOnline } = choice;
		return html`${
				usesProvider === undefined
					? nothing
					: this.check('usesProvider', text.t('provider', { provider }), usesProvider)
			}${usesOnline === undefined ? nothing : this.check('usesOnline', text.t('online'), usesOnline)}
			<div role="status">
				${
					usesProvider || usesOnline
						? html`<p class="warning"
								>${usesProvider ? text.t('providerWarning', { provider }) : text.t('onlineWarning')}</p
							>`
						: html`<p class="note">${text.t('private')}</p>${this.device(text, device)}`
				}
			</div>
			${
				!usesProvider && !usesOnline && (device === 'downloadable' || device === 'downloading')
					? html`<button
							class="download"
							type="button"
							?disabled=${device === 'downloading'}
							@click=${() => this.fire('coach-download', undefined)}
							>${text.t('download')}</button
						>`
					: nothing
			}`;
	}

	private device(text: CoachText, device: DeviceSpeech | undefined) {
		if (!device) return nothing;
		const key = {
			available: 'onDevice',
			downloadable: 'downloadNote',
			downloading: 'downloading',
			unavailable: 'soundOnly',
		} as const;
		return html`<p class="note">${text.t(key[device])}</p>`;
	}

	protected override render() {
		const { view } = this;
		if (!view) return nothing;
		const { text, languages, choice, failure, isBusy, isReady } = view;
		return html`<office-ui-dialog
			open
			lang=${text.lang}
			heading=${text.t('title')}
			close-label=${text.t('close')}
			@office-dialog-close=${(event: Event) => {
				event.stopPropagation();
				this.fire('coach-close', undefined);
			}}
		>
			<p>${text.t('intro')}</p>
			<label class="field"
				>${text.t('language')}<select
					@change=${(event: Event) =>
						this.choose({ language: (event.target as HTMLSelectElement).value })}
				>
					${languages.map(
						({ value, label }) =>
							html`<option value=${value} ?selected=${value === choice.language}>${label}</option>`,
					)}
				</select></label
			>
			${this.check('showsTips', text.t('showTips'), choice.showsTips)} ${this.words(view)}
			<div role="alert"
				>${failure ? html`<p class="error">${text.t(failure)}</p>` : nothing}${
					isReady ? html`<p>${text.t('ready')}</p>` : nothing
				}</div
			>
			<office-ui-dialog-footer
				slot="footer"
				.state=${{
					actions: [{ id: 'start', label: text.t('start'), variant: 'primary', busy: isBusy }],
				}}
				@office-dialog-footer-request=${() => this.fire('coach-start', undefined)}
			></office-ui-dialog-footer>
		</office-ui-dialog>`;
	}
}

export const defineCoachStart = definer('pptx-ui-coach-start', () => PptxUiCoachStart, [
	defineDialog,
	defineDialogFooter,
]);
