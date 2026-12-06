import { html, nothing, type PropertyValues, type TemplateResult } from 'lit';
import { live } from 'lit/directives/live.js';
import { OfficeElement, controlStyles, flag } from '../base';
import { defineDialog } from '../dialog/dialog';
import { confirmDialog } from '../dialog/message-dialogs';
import { definer } from '../registry';
import { renderMacroOptions, type MacroOptionsDraft } from './macro-options';
import css from './macros-dialog.css?raw';
import { filterMacros, macrosCommands, matchMacro, type VbaCommandState } from './macros-model';
import { vbaTranslator, vbaUiStrings, type VbaTranslate, type VbaUiStrings } from './strings/index';
import type { VbaMacroEntry, VbaMacrosModel } from './types';

/** The Macros dialog's events; each detail is {@link VbaMacrosEventDetail}. */
export const VBA_MACROS_EVENTS = {
	run: 'office-vba-macro-run',
	edit: 'office-vba-macro-edit',
	create: 'office-vba-macro-create',
	delete: 'office-vba-macro-delete',
	optionsChange: 'office-vba-macro-options-change',
	scopeChange: 'office-vba-macro-scope-change',
	close: 'office-vba-macros-close',
} as const;

export interface VbaMacrosEventDetail {
	/** The macro the name box names; null for `create` (a new name) and `scope-change`. */
	macro: VbaMacroEntry | null;
	/** The name box's text. */
	name: string;
	scope: string;
	/** `options-change` only: the new shortcut letter (`''` for none) and description. */
	shortcut?: string;
	description?: string;
}

const EMPTY: VbaMacrosModel = { macros: [], scopes: [], canRun: false, canEdit: false };
type Command = 'run' | 'edit' | 'create' | 'delete';

/**
 * `<office-ui-vba-macros-dialog>`: the Macros dialog (Alt+F8), on `<office-ui-dialog>`. Typing in
 * the Macro name box filters the list by prefix (a combobox: Up and Down walk the list and put the
 * macro's name in the box, Enter runs);
 * "Macros in" picks the scope; the description of the named macro shows below. Run, Edit, Create,
 * Delete and Options... (shortcut key and description) report what the user asked for; the host
 * does it and updates `model`. Step Into is always unavailable (there is no debugger) and says so;
 * every unavailable command with a reason stays focusable and announces it. Delete asks first.
 * Events: see {@link VBA_MACROS_EVENTS}; any command closes the dialog except Delete and Options.
 */
export class OfficeUiVbaMacrosDialog extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		open: flag,
		model: { attribute: false },
		locale: { type: String },
		strings: { attribute: false },
		typed: { state: true },
		query: { state: true },
		active: { state: true },
		draft: { state: true },
	};
	declare open: boolean;
	declare model: VbaMacrosModel;
	declare locale: string;
	declare strings: Partial<VbaUiStrings> | null;
	declare typed: string;
	/** What the user typed last: it filters the list (picking a macro leaves it alone). */
	declare query: string;
	declare active: number;
	declare draft: MacroOptionsDraft | null;

	constructor() {
		super();
		this.open = false;
		this.model = EMPTY;
		this.locale = '';
		this.strings = null;
		this.typed = '';
		this.query = '';
		this.active = -1;
		this.draft = null;
	}

	private get t(): VbaTranslate {
		return vbaTranslator(vbaUiStrings(this.locale, this.strings));
	}

	private get scope(): string {
		return this.model.scope ?? this.model.scopes[0]?.id ?? '';
	}

	private detail(macro: VbaMacroEntry | null): VbaMacrosEventDetail {
		return { macro, name: this.typed.trim(), scope: this.scope };
	}

	protected override willUpdate(changed: PropertyValues<this>): void {
		const opened = changed.has('open') && this.open;
		if (opened || (changed.has('model') && !this.typed)) {
			this.typed = this.model.selected ?? this.model.macros[0]?.name ?? '';
			this.query = '';
			this.active = -1;
			this.draft = null;
		}
	}

	/** Focus the first field when the dialog or its Options dialog opens. */
	protected override updated(changed: PropertyValues<this>): void {
		const field =
			changed.has('draft') && this.draft && !changed.get('draft')
				? '#shortcut'
				: changed.has('open') && this.open
					? '#name'
					: '';
		if (field) this.renderRoot.querySelector<HTMLElement>(field)?.focus();
	}

	private close(): void {
		this.open = false;
		this.draft = null;
		this.fire(VBA_MACROS_EVENTS.close, this.detail(null));
	}

	private async command(name: Command, state: VbaCommandState): Promise<void> {
		if (!state.enabled) return;
		const macro = matchMacro(this.model.macros, this.typed);
		if (name === 'delete') {
			if (!macro) return;
			const sure = await confirmDialog({
				title: this.t('deleteTitle'),
				message: this.t('deleteMessage', { name: macro.name }),
				confirmLabel: this.t('yes'),
				cancelLabel: this.t('no'),
				tone: 'danger',
				host: this.renderRoot.querySelector('office-ui-dialog'),
			});
			if (sure) this.fire(VBA_MACROS_EVENTS.delete, this.detail(macro));
			return;
		}
		this.fire(VBA_MACROS_EVENTS[name], this.detail(name === 'create' ? null : macro));
		this.open = false;
	}

	private pick(macro: VbaMacroEntry, index: number): void {
		this.typed = macro.name;
		this.active = index;
	}

	private onNameKey(event: KeyboardEvent, shown: readonly VbaMacroEntry[], run: VbaCommandState) {
		if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
			event.preventDefault();
			if (!shown.length) return;
			const step = event.key === 'ArrowDown' ? 1 : -1;
			const next = Math.min(shown.length - 1, Math.max(0, this.active + step));
			this.pick(shown[next]!, next);
		} else if (event.key === 'Enter' && !event.isComposing) {
			event.preventDefault();
			void this.command('run', run);
		}
	}

	private saveOptions(draft: MacroOptionsDraft): void {
		this.draft = null;
		this.fire(VBA_MACROS_EVENTS.optionsChange, {
			...this.detail(draft.macro),
			shortcut: draft.shortcut,
			description: draft.description,
		});
	}

	private button(
		label: string,
		id: string,
		state: VbaCommandState,
		press: () => void,
	): TemplateResult {
		const reason = state.reason ? `${id}-reason` : undefined;
		return html`<button
				type="button"
				data-command=${id}
				?disabled=${!state.enabled && !reason}
				aria-disabled=${!state.enabled && reason ? 'true' : nothing}
				aria-describedby=${reason ?? nothing}
				title=${state.reason ?? nothing}
				@click=${press}
				>${label}</button
			>${reason ? html`<span id=${reason} class="sr-only">${state.reason}</span>` : nothing}`;
	}

	protected override render() {
		const t = this.t;
		const model = this.model;
		const shown = filterMacros(model.macros, this.query);
		const match = matchMacro(model.macros, this.typed);
		const commands = macrosCommands(model, this.typed, t);
		const activeId = this.active >= 0 && this.active < shown.length ? `macro-${this.active}` : '';
		const notice = !model.canRun ? (model.disabledReason ?? t('macrosDisabled')) : '';
		return html`<office-ui-dialog
				?open=${this.open}
				heading=${t('macrosTitle')}
				close-label=${t('close')}
				@office-dialog-close=${(event: Event) => {
					if (event.target !== event.currentTarget) return;
					event.preventDefault();
					this.close();
				}}
				><div class="layout"
					><div class="main"
						><label for="name">${t('macroName')}</label
						><input
							id="name"
							type="text"
							role="combobox"
							autocomplete="off"
							spellcheck="false"
							aria-autocomplete="list"
							aria-expanded="true"
							aria-controls="list"
							aria-activedescendant=${activeId || nothing}
							.value=${live(this.typed)}
							@input=${(event: Event) => {
								this.typed = (event.target as HTMLInputElement).value;
								this.query = this.typed;
								this.active = -1;
							}}
							@keydown=${(event: KeyboardEvent) => this.onNameKey(event, shown, commands.run)}
						/><div id="list" class="list" role="listbox" aria-label=${t('macroList')}
							>${
								shown.length
									? shown.map(
											(macro, index) =>
												html`<div
													id=${`macro-${index}`}
													role="option"
													class="option"
													aria-selected=${macro === match ? 'true' : 'false'}
													?data-active=${index === this.active}
													@click=${() => this.pick(macro, index)}
													@dblclick=${() => void this.command('run', commands.run)}
													>${macro.name}</div
												>`,
										)
									: html`<p class="empty">${t('noMacros')}</p>`
							}</div
						><label for="scope">${t('macrosIn')}</label
						><select
							id="scope"
							.value=${live(this.scope)}
							@change=${(event: Event) =>
								this.fire(VBA_MACROS_EVENTS.scopeChange, {
									...this.detail(null),
									scope: (event.target as HTMLSelectElement).value,
								})}
							>${model.scopes.map(
								(scope) =>
									html`<option value=${scope.id} ?selected=${scope.id === this.scope}
										>${scope.label}</option
									>`,
							)}</select
						><div class="description" role="group" aria-labelledby="description-label"
							><span id="description-label">${t('description')}</span
							><p>${match?.description || (match ? t('noDescription') : '')}</p></div
						>${notice ? html`<p class="notice" role="note">${notice}</p>` : nothing}</div
					><div class="commands"
						>${this.button(t('run'), 'run', commands.run, () => void this.command('run', commands.run))}${this.button(
							t('stepInto'),
							'step-into',
							commands.stepInto,
							() => undefined,
						)}${this.button(t('edit'), 'edit', commands.edit, () => void this.command('edit', commands.edit))}${this.button(
							t('create'),
							'create',
							commands.create,
							() => void this.command('create', commands.create),
						)}${this.button(t('delete'), 'delete', commands.delete, () => void this.command('delete', commands.delete))}${
							model.hasOptions === false
								? nothing
								: this.button(t('options'), 'options', commands.options, () => {
										if (commands.options.enabled && match)
											this.draft = {
												macro: match,
												shortcut: match.shortcut ?? '',
												description: match.description ?? '',
												error: '',
											};
									})
						}<button type="button" data-command="cancel" class="cancel" @click=${() => this.close()}
							>${t('cancel')}</button
						></div
					></div
				></office-ui-dialog
			>${renderMacroOptions(this.draft, t, {
				change: (draft) => (this.draft = draft),
				save: (draft) => this.saveOptions(draft),
				cancel: () => (this.draft = null),
			})}`;
	}
}

export const defineVbaMacrosDialog = definer(
	'office-ui-vba-macros-dialog',
	() => OfficeUiVbaMacrosDialog,
	[defineDialog],
);
