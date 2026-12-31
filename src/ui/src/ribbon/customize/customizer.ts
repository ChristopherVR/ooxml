import { html, nothing } from 'lit';
import { repeat } from 'lit/directives/repeat.js';
import { OfficeElement, controlStyles, flag } from '../../base';
import { glyph } from '../../glyph';
import { definer, present } from '../../registry';
import { addableCommands, type GroupView, type TabView } from './view';
import type { RibbonCatalog, RibbonCatalogCommand } from './arrange';
import { customizeText, type CustomizeText } from './customize-strings';
import { RibbonLayoutEditor } from './edit';
import { EMPTY_RIBBON_LAYOUT, RIBBON_LAYOUT_LIMITS, type RibbonLayout } from './layout';
import {
	RIBBON_LAYOUT_FILE_LIMIT,
	RibbonLayoutFileError,
	exportRibbonLayout,
	importRibbonLayout,
	type RibbonProduct,
} from './layout-file';
import css from './customizer.css?raw';

/**
 * Emitted after every edit, with the whole layout; the product applies and keeps it. `reset` tells
 * Reset all customizations from an edit that happens to leave nothing changed.
 */
export type RibbonLayoutChangeEvent = CustomEvent<{ layout: RibbonLayout; reset: boolean }>;

/**
 * `<office-ui-ribbon-customizer>`: the Customize Ribbon page of a product's Options dialog. An
 * outline of the tabs, groups and commands of `catalog` under `layout`: tabs and groups open to
 * show what is in them, a checkbox shows each tab and command, buttons move them, and the user
 * can add tabs and groups. `tabs-only` lists tabs alone,
 * for a product whose groups stay on their tab; `no-new-groups` keeps New Group away. `product`
 * names the layout files it writes and reads. Every edit fires `office-ribbon-layout`.
 */
export class OfficeUiRibbonCustomizer extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		catalog: { attribute: false },
		layout: { attribute: false },
		product: { type: String },
		locale: { type: String },
		tabsOnly: { attribute: 'tabs-only', ...flag },
		noNewGroups: { attribute: 'no-new-groups', ...flag },
		renaming: { state: true },
		open: { state: true },
		message: { state: true },
	};
	declare catalog: RibbonCatalog;
	declare layout: RibbonLayout;
	declare product: RibbonProduct;
	declare locale: string;
	declare tabsOnly: boolean;
	declare noNewGroups: boolean;
	/** The tab or group whose name is being typed. */
	declare renaming: string | null;
	/** The tabs and groups whose content is listed. */
	declare open: ReadonlySet<string>;
	declare message: string;
	/** What takes the focus after the next render, the first one that can. */
	private focusNext: readonly string[] = [];

	constructor() {
		super();
		this.catalog = [];
		this.layout = EMPTY_RIBBON_LAYOUT;
		this.product = 'word';
		this.locale = 'en';
		this.tabsOnly = false;
		this.noNewGroups = false;
		this.renaming = null;
		this.open = new Set();
		this.message = '';
	}

	private get edit(): RibbonLayoutEditor {
		return new RibbonLayoutEditor(this.catalog, this.layout, this.locale);
	}

	private get text(): CustomizeText {
		return customizeText(this.locale);
	}

	private change(layout: RibbonLayout, ...focus: readonly string[]): void {
		this.focusNext = focus;
		this.message = '';
		this.layout = layout;
		this.fire('office-ribbon-layout', { layout, reset: layout === EMPTY_RIBBON_LAYOUT });
	}

	/** At the top or bottom the pressed button turns off; its partner keeps the focus nearby. */
	private moved(layout: RibbonLayout, key: string, by: -1 | 1): void {
		this.change(layout, `move:${key}:${by}`, `move:${key}:${-by}`);
	}

	protected override updated(): void {
		const wanted = this.focusNext;
		this.focusNext = [];
		for (const key of wanted) {
			const target = this.renderRoot.querySelector<HTMLElement>(
				`[data-focus="${CSS.escape(key)}"]:not(:disabled)`,
			);
			if (!target) continue;
			target.focus();
			if (target instanceof HTMLInputElement && target.type === 'text') target.select();
			return;
		}
	}

	private toggle(key: string): void {
		const open = new Set(this.open);
		if (!open.delete(key)) open.add(key);
		this.open = open;
	}

	private reveal(...keys: readonly string[]): void {
		this.open = new Set([...this.open, ...keys]);
	}

	private startRename(key: string): void {
		this.focusNext = [`name:${key}`];
		this.renaming = key;
	}

	private finishRename(key: string, name: string | undefined, keepFocus = true): void {
		// Removing the field blurs it, so only the first of Enter, Escape and blur counts.
		if (this.renaming !== key) return;
		this.renaming = null;
		const focus = keepFocus ? [`rename:${key}`] : [];
		if (name !== undefined) this.change(this.edit.rename(key, name), ...focus);
		else {
			this.focusNext = focus;
			this.requestUpdate();
		}
	}

	private addTab(): void {
		const added = this.edit.addTab(this.text('New Tab'));
		if (!added) return;
		this.change(added.layout);
		this.reveal(added.key);
		this.startRename(added.key);
	}

	private addGroup(tab: string): void {
		const added = this.edit.addGroup(tab, this.text('New Group'));
		if (!added) return;
		this.change(added.layout);
		this.reveal(tab, added.key);
		this.startRename(added.key);
	}

	private exportFile(): void {
		const url = URL.createObjectURL(
			new Blob([exportRibbonLayout(this.product, this.layout)], { type: 'application/json' }),
		);
		const link = this.ownerDocument.createElement('a');
		link.href = url;
		link.download = `${this.product}-ribbon.json`;
		link.click();
		setTimeout(() => URL.revokeObjectURL(url), 0);
	}

	private async importFile(event: Event): Promise<void> {
		const input = event.currentTarget as HTMLInputElement;
		const file = input.files?.[0];
		input.value = '';
		if (!file) return;
		try {
			if (file.size > RIBBON_LAYOUT_FILE_LIMIT) throw new RibbonLayoutFileError('invalid');
			this.change(importRibbonLayout(this.product, await file.text()));
			this.message = this.text('The layout was imported.');
		} catch (error) {
			this.message = this.text(
				error instanceof RibbonLayoutFileError && error.reason === 'product'
					? 'The layout was exported by another app, so nothing changed.'
					: 'The file is not a ribbon layout, so nothing changed.',
			);
		}
	}

	private button(options: {
		label: string;
		icon: string;
		focus: string;
		run: () => void;
		disabled?: boolean;
	}) {
		return html`<button
			type="button"
			class="tool"
			data-focus=${options.focus}
			aria-label=${options.label}
			title=${options.label}
			?disabled=${options.disabled ?? false}
			@click=${options.run}
		>
			${glyph(options.icon)}
		</button>`;
	}

	private moveButtons(
		key: string,
		name: string,
		index: number,
		count: number,
		move: (by: -1 | 1) => RibbonLayout,
	) {
		return ([-1, 1] as const).map((by) =>
			this.button({
				label: this.text(by < 0 ? 'Move {name} up' : 'Move {name} down', name),
				icon: by < 0 ? 'arrowUp' : 'arrowDown',
				focus: `move:${key}:${by}`,
				disabled: by < 0 ? index === 0 : index === count - 1,
				run: () => this.moved(move(by), key, by),
			}),
		);
	}

	/** Opens and closes what a tab or group holds. */
	private disclosure(key: string, label: string) {
		const isOpen = this.open.has(key);
		return html`<button
			type="button"
			class="tool"
			data-focus=${`open:${key}`}
			aria-label=${label}
			aria-expanded=${isOpen}
			@click=${() => this.toggle(key)}
		>
			${glyph(isOpen ? 'chevronDown' : 'chevronRight')}
		</button>`;
	}

	/** The name of a tab or group, or the field that changes it. */
	private name(key: string, label: string) {
		if (this.renaming !== key)
			// The disclosure button does the same for the keyboard and assistive technology.
			return html`<span
				class="name"
				@click=${() => {
					if (!present(this.tabsOnly)) this.toggle(key);
				}}
				>${label}</span
			>`;
		const value = (event: Event) => (event.currentTarget as HTMLInputElement).value;
		return html`<input
			type="text"
			data-focus=${`name:${key}`}
			aria-label=${this.text('New name of {name}', label)}
			maxlength=${RIBBON_LAYOUT_LIMITS.name}
			.value=${label}
			@blur=${(event: Event) => this.finishRename(key, value(event), false)}
			@keydown=${(event: KeyboardEvent) => {
				if (event.key !== 'Enter' && event.key !== 'Escape') return;
				// The key is for the field, not for the dialog around it.
				event.preventDefault();
				event.stopPropagation();
				this.finishRename(key, event.key === 'Enter' ? value(event) : undefined);
			}}
		/>`;
	}

	private renameButton(key: string, label: string) {
		return this.button({
			label: this.text('Rename {name}', label),
			icon: 'pencil',
			focus: `rename:${key}`,
			run: () => this.startRename(key),
		});
	}

	private removeButton(key: string, label: string, run: () => void) {
		return this.button({
			label: this.text('Remove {name}', label),
			icon: 'close',
			focus: `remove:${key}`,
			run,
		});
	}

	private commandCheckbox({ id, label }: { readonly id: string; readonly label: string }) {
		return html`<label class="name"
			><input
				type="checkbox"
				.checked=${!this.layout.hidden.includes(id)}
				@change=${(event: Event) =>
					this.change(
						this.edit.setCommandHidden(id, !(event.currentTarget as HTMLInputElement).checked),
					)}
			/><span>${label}</span></label
		>`;
	}

	/** A command, with the variants that move with it (Paste Values under Paste) below it. */
	private commandRow(group: GroupView, command: RibbonCatalogCommand, index: number) {
		const key = `${group.key}|${command.id}`;
		const [first = command, ...variants] = command.parts ?? [command];
		return html`<div class="item command">
				${group.custom ? html`<span class="name">${command.label}</span>` : this.commandCheckbox(first)}
				<span class="tools">
					${
						group.custom
							? this.removeButton(key, command.label, () =>
									this.change(this.edit.removeCommand(group.key, command.id), `add:${group.key}`),
								)
							: nothing
					}
					${this.moveButtons(key, command.label, index, group.commands.length, (by) =>
						this.edit.moveCommand(group.key, command.id, by),
					)}
				</span>
			</div>
			${
				group.custom
					? nothing
					: variants.map(
							(variant) =>
								html`<div class="item command variant">${this.commandCheckbox(variant)}</div>`,
						)
			}`;
	}

	private addCommandSelect(group: GroupView) {
		const present = new Set(group.commands.map(({ id }) => id));
		return html`<select
			data-focus=${`add:${group.key}`}
			aria-label=${this.text('Add a command to {name}', group.label)}
			.value=${''}
			@change=${(event: Event) => {
				const select = event.currentTarget as HTMLSelectElement;
				const id = select.value;
				select.value = '';
				if (id) this.change(this.edit.addCommand(group.key, id), `add:${group.key}`);
			}}
		>
			<option value="">${this.text('Add a command')}</option>
			${addableCommands(this.catalog)
				.filter(({ id }) => !present.has(id))
				.map(({ id, label }) => html`<option value=${id}>${label}</option>`)}
		</select>`;
	}

	/** Moves a group to another tab. */
	private tabSelect(tab: TabView, group: GroupView, tabs: readonly TabView[]) {
		return html`<select
			data-focus=${`tab:${group.key}`}
			aria-label=${this.text('Tab of {name}', group.label)}
			title=${this.text('Tab of {name}', group.label)}
			@change=${(event: Event) => {
				const to = (event.currentTarget as HTMLSelectElement).value;
				this.reveal(to);
				this.change(this.edit.moveGroupTo(tab.key, group.key, to), `tab:${group.key}`);
			}}
		>
			${tabs.map(
				({ key, label }) =>
					html`<option value=${key} ?selected=${key === tab.key}>${label}</option>`,
			)}
		</select>`;
	}

	private groupSection(tab: TabView, group: GroupView, index: number, tabs: readonly TabView[]) {
		return html`<div role="group" aria-label=${group.label} data-group=${group.key}>
			<div class="item">
				${this.disclosure(group.key, group.label)} ${this.name(group.key, group.label)}
				<span class="tools">
					${tab.contextual ? nothing : this.tabSelect(tab, group, tabs)}
					${
						group.custom
							? this.removeButton(group.key, group.label, () =>
									this.change(this.edit.removeGroup(tab.key, group.key), `new-group:${tab.key}`),
								)
							: nothing
					}
					${this.renameButton(group.key, group.label)}
					${this.moveButtons(group.key, group.label, index, tab.groups.length, (by) =>
						this.edit.moveGroup(tab.key, group.key, by),
					)}
				</span>
			</div>
			${
				this.open.has(group.key)
					? html`<div class="children">
							${repeat(
								group.commands,
								({ id }) => id,
								(command, position) => this.commandRow(group, command, position),
							)}
							${group.custom ? this.addCommandSelect(group) : nothing}
						</div>`
					: nothing
			}
		</div>`;
	}

	private tabCheckbox(tab: TabView, tabs: readonly TabView[]) {
		// The ribbon keeps one tab: the last one that shows cannot be turned off.
		const last = !tab.hidden && tabs.filter(({ hidden }) => !hidden).length === 1;
		return html`<input
			type="checkbox"
			aria-label=${tab.label}
			.checked=${!tab.hidden}
			?disabled=${last}
			@change=${(event: Event) =>
				this.change(
					this.edit.setTabHidden(tab.key, !(event.currentTarget as HTMLInputElement).checked),
				)}
		/>`;
	}

	private tabSection(tab: TabView, index: number, tabs: readonly TabView[]) {
		const tabsOnly = present(this.tabsOnly);
		const fixed = tab.contextual || tabsOnly || present(this.noNewGroups);
		return html`<section data-tab=${tab.key} aria-label=${tab.label}>
			<div class="item tab">
				${tabsOnly ? nothing : this.disclosure(tab.key, tab.label)}
				${tab.contextual ? nothing : this.tabCheckbox(tab, tabs)} ${this.name(tab.key, tab.label)}
				${
					tab.contextual
						? html`<span class="note">${this.text('Shown for a matching selection')}</span>`
						: nothing
				}
				<span class="tools">
					${
						fixed
							? nothing
							: this.button({
									label: this.text('New Group in {name}', tab.label),
									icon: 'plus',
									focus: `new-group:${tab.key}`,
									run: () => this.addGroup(tab.key),
								})
					}
					${
						tab.custom
							? this.removeButton(tab.key, tab.label, () =>
									this.change(this.edit.removeTab(tab.key), 'new-tab'),
								)
							: nothing
					}
					${this.renameButton(tab.key, tab.label)}
					${
						tab.contextual
							? nothing
							: this.moveButtons(tab.key, tab.label, index, tabs.length, (by) =>
									this.edit.moveTab(tab.key, by),
								)
					}
				</span>
			</div>
			${
				!tabsOnly && this.open.has(tab.key)
					? html`<div class="children">
							${repeat(
								tab.groups,
								({ key }) => key,
								(group, position) => this.groupSection(tab, group, position, tabs),
							)}
						</div>`
					: nothing
			}
		</section>`;
	}

	protected override render() {
		const { tabs, movableTabs } = this.edit;
		const tabsOnly = present(this.tabsOnly);
		return html`
			<p class="note">
				${this.text(
					tabsOnly
						? 'Choose the tabs the ribbon shows, their names and their order.'
						: 'Choose the tabs, groups and commands the ribbon shows, and their order.',
				)}
			</p>
			<div class="actions">
				${
					tabsOnly
						? nothing
						: html`<button type="button" data-focus="new-tab" @click=${this.addTab}>
								${this.text('New Tab')}
							</button>`
				}
				<button
					type="button"
					@click=${() => this.renderRoot.querySelector<HTMLElement>('input[type="file"]')?.click()}
				>
					${this.text('Import layout')}
				</button>
				<input
					type="file"
					accept=".json,application/json"
					aria-label=${this.text('Import layout')}
					hidden
					@change=${this.importFile}
				/>
				<button type="button" @click=${this.exportFile}>${this.text('Export layout')}</button>
				<button
					type="button"
					data-focus="reset"
					@click=${() => this.change(EMPTY_RIBBON_LAYOUT, 'reset')}
				>
					${this.text('Reset all customizations')}
				</button>
			</div>
			<p class="message" role="status">${this.message}</p>
			<div class="outline">
				${repeat(
					tabs,
					({ key }) => key,
					(tab) => this.tabSection(tab, movableTabs.indexOf(tab), movableTabs),
				)}
			</div>
		`;
	}
}

export const defineRibbonCustomizer = definer(
	'office-ui-ribbon-customizer',
	() => OfficeUiRibbonCustomizer,
);
