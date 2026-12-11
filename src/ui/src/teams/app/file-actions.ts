import { definer } from '../../registry';
import { html, nothing, unsafeCSS, type PropertyValues } from 'lit';
import { withTokens } from '../../base';
import { TeamsLitElement } from '../i18n/lit-element';
import { contentUrl, readContent, type FileEntry, type TeamsClient } from 'ooxml-core/teams';
import { downloadBytes } from '../../xlsx/file-commands';
import css from './file-actions.css?raw';
import { localizeCoreText } from '../i18n/core-text';
import { toggleAnchoredPopover } from './anchored-popover';
const fileKey = (file: FileEntry | null | undefined): string =>
	JSON.stringify([file?.channelId, file?.messageId, file?.url, file?.name]);

export class TeamsFileActions extends TeamsLitElement {
	static override styles = unsafeCSS(withTokens(css));
	static override properties = {
		file: { attribute: false },
		client: { attribute: false },
		busy: { state: true },
		error: { state: true },
		copied: { state: true },
		copyUrl: { state: true },
		menuOpen: { state: true },
	};
	declare file: FileEntry | null;
	declare client: TeamsClient | null;
	declare busy: boolean;
	declare error: string;
	declare copied: boolean;
	declare copyUrl: string;
	declare menuOpen: boolean;
	private abort: AbortController | undefined;
	private toggleMenu(): void {
		const menu = this.renderRoot.querySelector<HTMLElement>('[popover]')!;
		toggleAnchoredPopover(menu, this.renderRoot.querySelector('button')!);
	}
	constructor() {
		super();
		this.file = null;
		this.client = null;
		this.busy = false;
		this.error = '';
		this.copied = false;
		this.copyUrl = '';
		this.menuOpen = false;
	}
	override disconnectedCallback(): void {
		this.abort?.abort();
		super.disconnectedCallback();
	}
	protected override willUpdate(changed: PropertyValues<this>): void {
		if (
			(changed.has('file') && fileKey(changed.get('file')) !== fileKey(this.file)) ||
			(changed.has('client') && changed.get('client') !== undefined)
		) {
			this.abort?.abort();
			this.copyUrl = '';
			this.error = '';
			this.copied = false;
			this.renderRoot.querySelector<HTMLElement>('[popover]')?.hidePopover();
		}
	}
	private open(action: 'open' | 'browser' | 'pin'): void {
		this.renderRoot.querySelector<HTMLElement>('[popover]')?.hidePopover();
		this.dispatchEvent(
			new CustomEvent(`teams-files-${action}`, {
				detail: { attachment: this.file, ...(action === 'open' ? { mode: 'teams' } : {}) },
				bubbles: true,
				composed: true,
			}),
		);
	}
	private async transfer(action: 'copy' | 'download', trigger: HTMLButtonElement): Promise<void> {
		// Transfer buttons stay focusable while pending; block repeated activation here.
		if (this.busy || !this.file || !this.client) return;
		const { file, client } = this;
		// Suite hosts may own local files which are not ordinary HTTP downloads.
		if (
			!this.dispatchEvent(
				new CustomEvent('teams-file-transfer', {
					detail: { attachment: file, action },
					bubbles: true,
					composed: true,
					cancelable: true,
				}),
			)
		)
			return;
		const abort = new AbortController();
		this.abort = abort;
		this.busy = true;
		this.error = '';
		this.copied = false;
		try {
			const url = contentUrl(await client.fileUrl(file), this.ownerDocument.baseURI);
			if (!this.isConnected || abort.signal.aborted) return;
			if (!url) throw new Error(this.t('core.fileGone'));
			if (action === 'download') {
				const bytes = await readContent(url, abort.signal, 33_554_432);
				if (this.isConnected && !abort.signal.aborted)
					downloadBytes(
						this.ownerDocument,
						bytes,
						file.name,
						file.mime ?? 'application/octet-stream',
					);
			} else {
				this.copyUrl = url;
				try {
					await navigator.clipboard.writeText(url);
					if (!abort.signal.aborted && this.isConnected) this.copied = true;
				} catch {
					/* The selectable URL remains available when clipboard access is blocked. */
				}
			}
		} catch (error) {
			if (!abort.signal.aborted)
				this.error =
					error instanceof Error
						? localizeCoreText(error.message, this.i18n)
						: this.t('files.accessFailed');
		} finally {
			if (this.abort === abort) {
				this.abort = undefined;
				if (this.renderRoot.querySelector('.cancel-transfer:focus')) trigger.focus();
				this.busy = false;
			}
		}
	}
	protected override render() {
		return html`<button
				type="button"
				aria-label=${this.t('files.moreActions', { name: this.file?.name ?? this.t('files.fileFallback') })}
				?disabled=${!this.file?.url}
				aria-controls="actions"
				aria-expanded=${String(this.menuOpen)}
				@click=${this.toggleMenu}
			>
				…
			</button>
			<div
				id="actions"
				popover="auto"
				aria-label=${this.t('files.actions')}
				@toggle=${() => (this.menuOpen = this.renderRoot.querySelector<HTMLElement>('[popover]')!.matches(':popover-open'))}
			>
				<button type="button" @click=${() => this.open('open')}>
					${this.t('files.openInTeams')}
				</button>
				<button type="button" @click=${() => this.open('browser')}>
					${this.t('files.openInBrowser')}
				</button>
				<button
					type="button"
					aria-disabled=${String(this.busy)}
					@click=${(event: MouseEvent) => void this.transfer('download', event.currentTarget as HTMLButtonElement)}
				>
					${this.t('files.download')}
				</button>
				<button
					type="button"
					aria-disabled=${String(this.busy)}
					@click=${(event: MouseEvent) => void this.transfer('copy', event.currentTarget as HTMLButtonElement)}
				>
					${this.t('files.copyLink')}
				</button>
				<button type="button" @click=${() => this.open('pin')}>${this.t('files.pinAsTab')}</button>
				${
					this.busy
						? html`<p role="status">${this.t('files.preparingFile')}</p>
								<button type="button" class="cancel-transfer" @click=${() => this.abort?.abort()}>
									${this.t('common.cancel')}
								</button>`
						: nothing
				}
				${this.error ? html`<p role="alert">${this.error}</p>` : nothing}
				${this.copied ? html`<p role="status">${this.t('files.linkCopied')}</p>` : nothing}
				${this.copyUrl ? html`<label>${this.t('files.fileLink')}<input readonly .value=${this.copyUrl} @focus=${(event: Event) => (event.target as HTMLInputElement).select()} /></label>` : nothing}
			</div>`;
	}
}
export const defineTeamsFileActions = definer('teams-file-actions', () => TeamsFileActions);
