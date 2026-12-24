import { html, nothing, type TemplateResult } from 'lit';
import type { MergeChoices, MergeOverlap, MergeSide } from 'ooxml-core/embedding';
import { controlStyles } from '../base';
import { OfficeUiMessageDialog, type OfficeMessageDialogResult } from '../dialog/message-dialog';
import { definer } from '../registry';
import { conflictDetails } from './conflict-details';
import css from './conflict-dialog.css?raw';
import { keptChoices, nextUnresolved, overlapList } from './conflict-overlaps';
import { englishConflictText, type ConflictText, type ConflictTextKey } from './conflict-text';
import {
	compareConflict,
	conflictArchive,
	nameWithNote,
	type ConflictComparison,
	type ConflictVersions,
} from './conflict-versions';
import { downloadFile } from './download';

/** What the dialog is about, and what the storage and the editor can do about it. */
export interface SaveConflictRequest extends ConflictVersions {
	/** Choices made before: the list opens with those that still apply. */
	choices?: MergeChoices;
	/**
	 * Why the dialog is shown again. With `again`, `more` and `saveFailed` the list opens at once;
	 * after `failed` choosing cannot help, so only whole versions are offered.
	 */
	problem?: { key: ConflictProblem; reason?: string };
	canCopy: boolean;
	canReload: boolean;
	/** Where the user's version goes before the latest one opens. Default: a download. */
	keeps?: 'download' | 'library';
}

export type ConflictProblem = Extract<
	ConflictTextKey,
	'again' | 'more' | 'failed' | 'saveFailed' | 'copyFailed' | 'latestFailed' | 'editedMeanwhile'
>;
const REOPENS_LIST: ReadonlySet<ConflictProblem> = new Set(['again', 'more', 'saveFailed']);

export type SaveConflictAnswer =
	| { action: 'cancel' }
	| { action: 'copy' }
	| { action: 'latest' }
	| { action: 'choose'; choices: Record<string, MergeSide> };

export interface SaveConflictResultDetail extends OfficeMessageDialogResult {
	answer: SaveConflictAnswer;
}

/**
 * `<office-ui-save-conflict>`: what to do when a save meets a newer version that cannot be combined
 * with the user's edits. Built on `<office-ui-message-dialog>` (the same top-layer modal, focus trap
 * and focus return). It offers a version for every overlap, a copy, the latest version, every
 * version as a download, and to keep editing; only downloads happen here, the rest is the answer in
 * `office-save-conflict-result`. Escape goes back from the list of changes, then keeps editing;
 * Enter outside a button and the backdrop do nothing. Use `askSaveConflict` rather than creating it
 * by hand.
 */
export class OfficeUiSaveConflict extends OfficeUiMessageDialog {
	static override resultEvent = 'office-save-conflict-result';
	static override styles = [...OfficeUiMessageDialog.styles, ...controlStyles(css).slice(1)];
	static override properties = {
		...OfficeUiMessageDialog.properties,
		request: { attribute: false },
		text: { attribute: false },
		choosing: { state: true },
		choices: { state: true },
		isExpanded: { state: true },
		comparison: { state: true },
		problem: { state: true },
	};
	declare request: SaveConflictRequest | null;
	declare text: ConflictText;
	/** The list of overlaps is shown instead of the actions. */
	declare private choosing: boolean;
	declare private choices: Record<string, MergeSide>;
	declare private isExpanded: boolean;
	declare private comparison: ConflictComparison | 'failed' | undefined;
	declare private problem: string;
	private answer: SaveConflictAnswer = { action: 'cancel' };
	private readonly listId = `office-conflict-${++nextId}`;

	constructor() {
		super();
		this.kind = 'confirm';
		this.request = null;
		this.text = englishConflictText;
		this.choosing = false;
		this.choices = {};
		this.isExpanded = false;
		this.comparison = undefined;
		this.problem = '';
	}

	/** Fills the dialog in before it is connected. */
	open(request: SaveConflictRequest, text: ConflictText): void {
		this.text = text;
		this.request = request;
		const { choices, problem } = request;
		this.choices = keptChoices(this.overlaps, choices);
		if (!problem) return;
		this.choosing = REOPENS_LIST.has(problem.key) && this.overlaps.length > 0;
		this.problem = [text.t(problem.key), problem.reason].filter(Boolean).join(' ');
	}

	private get overlaps(): readonly MergeOverlap[] {
		const { conflict, problem } = this.request ?? {};
		return problem?.key === 'failed' ? [] : (conflict?.overlaps ?? []);
	}

	private finishWith(answer: SaveConflictAnswer): void {
		this.answer = answer;
		this.finish(answer.action !== 'cancel');
	}

	protected override resultDetail(confirmed: boolean): SaveConflictResultDetail {
		return { confirmed, value: '', answer: confirmed ? this.answer : { action: 'cancel' } };
	}

	/** Losing choices to a stray press outside the box would be costly: only Escape leaves. */
	protected override dismiss(reason: 'escape' | 'backdrop'): void {
		if (reason === 'backdrop') return;
		if (this.choosing) this.showList(false);
		else this.finish(false);
	}

	protected override accept(): void {}

	protected override initialFocus(): HTMLElement | null {
		return this.renderRoot.querySelector<HTMLElement>(this.choosing ? 'h2' : '.choice, .cancel');
	}

	private showList(choosing: boolean): void {
		this.choosing = choosing;
		this.problem = '';
		this.renderRoot.querySelector<HTMLElement>(choosing ? 'h2' : '[data-action="choose"]')?.focus();
	}

	/** Moves to the next change without a choice, after the one that has focus. */
	private showNext(): void {
		const root = this.renderRoot as ShadowRoot;
		const last = root.querySelector<HTMLElement>('[data-current]');
		const at = nextUnresolved(this.overlaps, this.choices, Number(last?.dataset.overlap ?? -1));
		const item = root.querySelector<HTMLElement>(`[data-overlap="${at}"]`);
		if (!item) return;
		this.markCurrent(item);
		item.querySelector<HTMLElement>('input')?.focus({ preventScroll: true });
		item.scrollIntoView({ block: 'start' });
	}

	/** The change the user is at, which "next" counts from. Not rendered state: it only moves focus. */
	private markCurrent(item: Element | null | undefined): void {
		if (!item) return;
		this.renderRoot.querySelector('[data-current]')?.removeAttribute('data-current');
		item.setAttribute('data-current', '');
	}

	private chooseRest(side: MergeSide): void {
		this.choices = {
			...Object.fromEntries(this.overlaps.map(({ id }) => [id, side])),
			...this.choices,
		};
	}

	private async run(work: () => void | Promise<void>, failed: ConflictTextKey): Promise<void> {
		this.problem = '';
		try {
			await work();
		} catch {
			this.problem = this.text.t(failed);
		}
	}

	private download(which: 'mine' | 'latest' | 'all'): void {
		const { request, ownerDocument: doc } = this;
		if (!request) return;
		const { conflict, fileName, mine } = request;
		const { t } = this.text;
		if (which === 'all')
			void this.run(async () => {
				const archive = await conflictArchive(request);
				if (this.isConnected) downloadFile(doc, archive.bytes, archive.name);
			}, 'archiveFailed');
		else
			void this.run(() => {
				if (which === 'mine') return downloadFile(doc, mine, fileName);
				const { file, bytes } = conflict.remote;
				downloadFile(doc, bytes, nameWithNote(file.name, t('downloadLatest')));
			}, 'downloadFailed');
	}

	private toggleDetails(): void {
		this.isExpanded = !this.isExpanded;
		const { conflict } = this.request ?? {};
		if (!this.isExpanded || this.comparison || !conflict) return;
		void compareConflict(conflict).then(
			(comparison) => (this.comparison = comparison),
			() => (this.comparison = 'failed'),
		);
	}

	private alert(): TemplateResult {
		// Always there, so that a text put into it later is announced.
		return html`<p class="problem" role="alert">${this.problem}</p>`;
	}

	private actions(title: string, body: string, request: SaveConflictRequest): TemplateResult {
		const { t } = this.text;
		const { conflict } = request;
		const isOtherFormat = conflict.remote.file.kind !== conflict.base.file.kind;
		const canChoose = this.overlaps.length > 0;
		const choice = (action: 'choose' | 'copy' | 'latest', hint: ConflictTextKey, isMain = false) =>
			html`<button
				type="button"
				class=${isMain ? 'choice primary' : 'choice'}
				data-action=${action}
				@click=${() => (action === 'choose' ? this.showList(true) : this.finishWith({ action }))}
				><strong>${t(action)}</strong><span>${t(hint)}</span></button
			>`;
		const save = (which: 'mine' | 'latest' | 'all', label: ConflictTextKey) =>
			html`<button type="button" data-download=${which} @click=${() => this.download(which)}
				>${t(label)}</button
			>`;
		return html`<h2 id=${title}>${t('title')}</h2>
			${this.alert()}
			<div class="explanation" id=${body}>
				<p>${t(canChoose ? 'introOverlaps' : 'introWhole', { file: request.fileName })}</p>
				<p>${t(request.keeps === 'library' ? 'keptDevice' : 'keptOpen')}</p>
				${isOtherFormat ? html`<p>${t('formatChanged')}</p>` : nothing}
			</div>
			<div class="choices">
				${canChoose ? choice('choose', 'chooseHint', true) : nothing}
				${request.canCopy ? choice('copy', 'copyHint', !canChoose) : nothing}
				${
					request.canReload && !isOtherFormat
						? choice(
								'latest',
								request.keeps === 'library' ? 'latestHintLibrary' : 'latestHintDownload',
							)
						: nothing
				}
			</div>
			<div class="downloads" role="group" aria-labelledby="${title}-downloads">
				<span id="${title}-downloads">${t('downloads')}</span>
				${save('mine', 'downloadMine')}${save('latest', 'downloadLatest')}${save('all', 'downloadAll')}
			</div>
			<div class="details">
				<button
					type="button"
					class="disclosure"
					aria-expanded=${this.isExpanded ? 'true' : 'false'}
					aria-controls="${title}-details"
					@click=${() => this.toggleDetails()}
					>${t('inspect')}</button
				>
				<div id="${title}-details" ?hidden=${!this.isExpanded}
					>${
						this.isExpanded
							? conflictDetails(conflict.issues ?? [], this.comparison, this.text)
							: nothing
					}</div
				>
			</div>
			<div class="actions">
				<button type="button" class="cancel" @click=${() => this.finish(false)}
					>${t('cancel')}</button
				>
			</div>`;
	}

	private list(title: string, body: string): TemplateResult {
		const { t } = this.text;
		const { overlaps, choices } = this;
		const total = overlaps.length;
		const n = overlaps.filter(({ id }) => choices[id]).length;
		const rest = (side: MergeSide, label: ConflictTextKey) =>
			html`<button
				type="button"
				data-rest=${side}
				?disabled=${n === total}
				@click=${() => this.chooseRest(side)}
				>${t(label)}</button
			>`;
		return html`<h2 id=${title} tabindex="-1">${t('title')}</h2>
			${this.alert()}
			<p class="explanation" id=${body}>${t('note')}</p>
			<div class="bulk">
				${rest('mine', 'restMine')}${rest('theirs', 'restTheirs')}
				<button type="button" data-clear ?disabled=${n === 0} @click=${() => (this.choices = {})}
					>${t('clear')}</button
				>
			</div>
			<div
				class="list"
				@focusin=${(event: Event) =>
					this.markCurrent((event.target as Element).closest('[data-overlap]'))}
				>${overlapList({
					overlaps,
					choices,
					text: this.text,
					uid: this.listId,
					choose: ({ id }, side) => (this.choices = { ...this.choices, [id]: side }),
				})}</div
			>
			<div class="actions footer">
				<span class="progress" role="status">${t('progress', { n, total })}</span>
				<button type="button" data-next ?disabled=${n === total} @click=${() => this.showNext()}
					>${t('next')}</button
				>
				<button type="button" class="cancel" @click=${() => this.showList(false)}
					>${t('back')}</button
				>
				<button
					type="button"
					class="primary"
					data-apply
					?disabled=${n !== total}
					@click=${() => this.finishWith({ action: 'choose', choices: { ...choices } })}
					>${t('apply')}</button
				>
			</div>`;
	}

	protected override renderContent(title: string, body: string): TemplateResult {
		const { request, text } = this;
		if (!request) return html`<h2 id=${title}>${text.t('title')}</h2><p id=${body}></p>`;
		return html`<div class="conflict" lang=${text.lang}
			>${this.choosing ? this.list(title, body) : this.actions(title, body, request)}</div
		>`;
	}
}

let nextId = 0;

export const defineSaveConflict = definer('office-ui-save-conflict', () => OfficeUiSaveConflict);
