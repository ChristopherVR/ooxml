import { html, nothing } from 'lit';
import { ifDefined } from 'lit/directives/if-defined.js';
import { OfficeElement, controlStyles } from '../base';
import { glyph } from '../glyph';
import { definer } from '../registry';
import { defineCloudDialog, type OfficeUiCloudDialog } from './cloud-dialog';
import { fillLabel, messageOf } from './cloud-files-labels';
import { DEFAULT_CLOUD_LINK_LABELS, type OfficeCloudLinkLabels } from './cloud-link-labels';
import css from './cloud-link.css?raw';

export type { OfficeCloudLinkLabels } from './cloud-link-labels';

const KINDS = [
	['docx', 'W', 'Word'],
	['xlsx', 'X', 'Excel'],
	['pptx', 'P', 'PowerPoint'],
	['vsdx', 'V', 'Visio'],
] as const;

/** Opens what the link names. A rejection's message is shown beside the field. */
export type OfficeCloudLinkOpener = (
	link: string,
	options: { signal: AbortSignal; onProgress: (loaded: number, total?: number) => void },
) => Promise<void>;

const isWebLink = (text: string) => URL.canParse(text) && /^https:\/\/\S+$/iu.test(text);

/**
 * `<office-ui-cloud-link>`: the "Open from OneDrive" dialog of a host that opens files by link. It
 * is open while connected. Properties: `provider` (the storage's name), `link` (filled in),
 * `reference` (the storage takes any reference, not only web links), `live` (edits save by
 * themselves), `disconnected` (the storage is not set up: explains that instead), `labels`
 * (partial) and `opener`, which downloads the file. The dialog stays open with the error when that
 * fails and closes when it succeeds; closing it earlier aborts the download. Events:
 * `office-cloud-link-closed`, and `office-cloud-link-device` for "Open from this device".
 */
export class OfficeUiCloudLink extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		provider: { type: String },
		link: { type: String },
		reference: { type: Boolean },
		live: { type: Boolean },
		disconnected: { type: Boolean },
		labels: { attribute: false },
		opener: { attribute: false },
		problem: { state: true },
		opening: { state: true },
		percent: { state: true },
	};
	declare provider: string;
	declare link: string;
	declare reference: boolean;
	declare live: boolean;
	declare disconnected: boolean;
	declare labels: Partial<OfficeCloudLinkLabels>;
	declare opener: OfficeCloudLinkOpener | undefined;
	declare private problem: string;
	declare private opening: boolean;
	declare private percent: number | undefined;
	private transfer: AbortController | undefined;

	constructor() {
		super();
		this.provider = 'OneDrive';
		this.link = '';
		this.reference = false;
		this.live = false;
		this.disconnected = false;
		this.labels = {};
		this.opener = undefined;
		this.problem = '';
		this.opening = false;
		this.percent = undefined;
	}

	override disconnectedCallback(): void {
		super.disconnectedCallback();
		this.transfer?.abort();
	}

	close(): void {
		this.renderRoot.querySelector<OfficeUiCloudDialog>('office-ui-cloud-dialog')?.close();
	}

	private text(key: keyof OfficeCloudLinkLabels, values: Record<string, string> = {}): string {
		const label = this.labels[key] ?? DEFAULT_CLOUD_LINK_LABELS[key];
		return fillLabel(label, { provider: this.provider, ...values });
	}

	private onInput(event: Event): void {
		this.link = (event.target as HTMLInputElement).value;
		this.problem = '';
	}

	private refuse(problem: string): void {
		this.problem = problem;
		this.renderRoot.querySelector('input')?.focus();
	}

	private async submit(event: Event): Promise<void> {
		event.preventDefault();
		if (this.opening) return;
		const link = this.link.trim();
		if (!link) return this.refuse(this.text('missing'));
		if (!this.reference && !isWebLink(link)) return this.refuse(this.text('invalid'));
		const transfer = new AbortController();
		this.transfer = transfer;
		const { signal } = transfer;
		this.problem = '';
		this.percent = undefined;
		this.opening = true;
		try {
			await this.opener?.(link, {
				signal,
				onProgress: (loaded, total) => {
					if (total) this.percent = Math.min(100, Math.round((loaded / total) * 100));
				},
			});
			this.opening = false;
			if (!signal.aborted) this.close();
		} catch (error) {
			this.opening = false;
			// `AbortError`: the user closed the dialog, or the sign-in window of the host.
			if ((error as Error | null)?.name !== 'AbortError' && !signal.aborted)
				this.refuse(messageOf(error, this.text('failed')));
		}
	}

	private onClosed(): void {
		this.transfer?.abort();
		this.fire('office-cloud-link-closed', undefined);
	}

	private form() {
		const { problem, opening, percent } = this;
		return html`<form id="onedrive-open-form" novalidate @submit=${this.submit}>
				<label for="onedrive-link">${this.text(this.reference ? 'reference' : 'link')}</label>
				<input
					id="onedrive-link"
					name="link"
					type=${this.reference ? 'text' : 'url'}
					placeholder=${ifDefined(this.reference ? undefined : 'https://1drv.ms/...')}
					autocomplete="off"
					spellcheck="false"
					aria-describedby="problem hint"
					aria-invalid=${problem ? 'true' : 'false'}
					.value=${this.link}
					?readonly=${opening}
					@input=${this.onInput}
				/>
				<p id="problem" class="problem" role="alert"
					>${problem ? html`${glyph('warning', 'icon')}<span>${problem}</span>` : nothing}</p
				>
				${this.reference ? nothing : html`<p id="hint" class="muted">${this.text('linkHint')}</p>`}
				<div class="facts">
					<span id="kinds">${this.text('opens')}</span>
					<ul aria-labelledby="kinds">
						${KINDS.map(
							([kind, letter, name]) =>
								html`<li><b class=${kind} aria-hidden="true">${letter}</b>${name}</li>`,
						)}
					</ul>
					<p>${glyph('save', 'icon')}<span>${this.text(this.live ? 'live' : 'saves')}</span></p>
				</div>
				<div class="status" role="status"
					>${
						opening
							? html`<span
										>${
											percent === undefined
												? this.text('opening')
												: this.text('openingPercent', { percent: String(percent) })
										}</span
									>${
										percent === undefined
											? nothing
											: html`<progress aria-hidden="true" max="100" value=${percent}></progress>`
									}`
							: nothing
					}</div
				>
			</form>
			<button slot="footer" type="button" @click=${this.close}>${this.text('cancel')}</button>
			<button
				id="onedrive-open-submit"
				slot="footer"
				class="primary"
				form="onedrive-open-form"
				?disabled=${opening}
				>${this.text('open')}</button
			>`;
	}

	private notice() {
		return html`<h3>${this.text('disconnected')}</h3>
			<p>${this.text('disconnectedText')}</p>
			<button
				slot="footer"
				class="primary"
				type="button"
				@click=${() => {
					this.close();
					this.fire('office-cloud-link-device', undefined);
				}}
				>${this.text('device')}</button
			>`;
	}

	protected override render() {
		return html`<office-ui-cloud-dialog
			open
			heading=${this.text('heading')}
			close-label=${this.text('close')}
			@office-dialog-closed=${this.onClosed}
			>${this.disconnected ? this.notice() : this.form()}</office-ui-cloud-dialog
		>`;
	}
}

export const defineCloudLink = definer('office-ui-cloud-link', () => OfficeUiCloudLink, [
	defineCloudDialog,
]);
