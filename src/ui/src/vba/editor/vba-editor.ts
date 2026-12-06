import { html, nothing, type PropertyValues } from 'lit';
import { repeat } from 'lit/directives/repeat.js';
import { OfficeElement, controlStyles, flag } from '../../base';
import { confirmDialog } from '../../dialog/message-dialogs';
import { modalActiveElement } from '../../dialog/focus';
import { definer } from '../../registry';
import { vbaGlyph } from '../icons';
import { isVbaModuleName } from '../macros-model';
import {
	vbaTranslator,
	vbaUiStrings,
	type VbaTranslate,
	type VbaUiStrings,
} from '../strings/index';
import type { VbaEditorModule, VbaEditorProject, VbaHighlighter } from '../types';
import { defineVbaCodePane, type OfficeUiVbaCodePane } from './code-pane';
import { renderBottom, type BottomTab } from './editor-bottom';
import {
	editorRegions,
	focusRegion,
	keepTabStop,
	regionOf,
	roveEditor,
	trapTab,
} from './editor-keys';
import { renderSide, renderToolbar, type Problem } from './editor-panels';
import { defineVbaProjectTree } from './project-tree';
import css from './vba-editor.css?raw';

/** The editor's events and their details. */
export const VBA_EDITOR_EVENTS = {
	/** `{ module, source }` after each edit of a module's code. */
	sourceChange: 'office-vba-source-change',
	/** `{ kind: 'standard' | 'class' }` */
	insert: 'office-vba-module-insert',
	/** `{ module }`, after the user confirmed. */
	remove: 'office-vba-module-remove',
	/** `{ module, name }`, a valid name no other module has. */
	rename: 'office-vba-module-rename',
	/** `{ module, procedure }`: Run Sub (F5); `procedure` is the one the caret is in, or null. */
	run: 'office-vba-run',
	reset: 'office-vba-reset',
	close: 'office-vba-editor-close',
} as const;

/** How many lines the Immediate window keeps, as the VBA editor does. */
export const IMMEDIATE_LINES = 200;

/**
 * `<office-ui-vba-editor>`: the VBA editor window. The Project Explorer and the Properties window
 * on the side, a code pane per opened module (`office-ui-vba-code-pane`), the Immediate window
 * and the error list below. The host owns the project (`project`), the language service
 * (`highlighter`, and each module's `procedures` and `diagnostics`) and the runtime (`running`,
 * `appendImmediate`); the editor reports what the user did (see {@link VBA_EDITOR_EVENTS}). A
 * locked project lists nothing; a read-only one shows its code but changes nothing. Docked by
 * default; `modal` makes it a full-window dialog (for small screens) that keeps Tab inside and
 * closes on Escape. F5 runs, F6 moves between the regions.
 */
export class OfficeUiVbaEditor extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		project: { attribute: false },
		active: { type: String },
		highlighter: { attribute: false },
		running: flag,
		modal: flag,
		locale: { type: String },
		strings: { attribute: false },
		explorerOpen: { state: true },
		tab: { state: true },
		selected: { state: true },
		nameDraft: { state: true },
		nameError: { state: true },
		immediateLines: { state: true },
	};
	declare project: VbaEditorProject | null;
	declare active: string;
	declare highlighter: VbaHighlighter | null;
	declare running: boolean;
	declare modal: boolean;
	declare locale: string;
	declare strings: Partial<VbaUiStrings> | null;
	declare explorerOpen: boolean;
	declare tab: BottomTab;
	declare selected: string;
	declare nameDraft: string | null;
	declare nameError: string;
	declare immediateLines: readonly string[];
	private opened: string[] = [];
	private returnFocus: HTMLElement | null = null;

	constructor() {
		super();
		this.project = null;
		this.active = '';
		this.highlighter = null;
		this.running = false;
		this.modal = false;
		this.locale = '';
		this.strings = null;
		this.explorerOpen = true;
		this.tab = 'immediate';
		this.selected = '';
		this.nameDraft = null;
		this.nameError = '';
		this.immediateLines = [];
		this.addEventListener('keydown', (event) => this.onKey(event));
	}

	private get t(): VbaTranslate {
		return vbaTranslator(vbaUiStrings(this.locale, this.strings));
	}
	private get modules(): readonly VbaEditorModule[] {
		return this.project && !this.project.locked ? this.project.modules : [];
	}
	private module(id: string): VbaEditorModule | null {
		return this.modules.find((module) => module.id === id) ?? null;
	}
	private get editable(): boolean {
		return !!this.project && !this.project.locked && !this.project.readOnly;
	}
	/** The code pane of the module on show. */
	get codePane(): OfficeUiVbaCodePane | null {
		return this.renderRoot.querySelector(
			`office-ui-vba-code-pane[data-module="${CSS.escape(this.active)}"]`,
		);
	}

	/** Add Debug.Print output; the window keeps the last {@link IMMEDIATE_LINES} lines. */
	appendImmediate(text: string): void {
		const lines = String(text).replace(/\r\n?/g, '\n').split('\n');
		if (lines.at(-1) === '') lines.pop();
		this.immediateLines = [...this.immediateLines, ...lines].slice(-IMMEDIATE_LINES);
		const log = this.renderRoot.querySelector('.immediate-log');
		if (log) log.scrollTop = log.scrollHeight;
	}

	clearImmediate(): void {
		this.immediateLines = [];
	}

	/** Show a module's code, at a 1-based line when given. */
	openModule(id: string, line?: number, column?: number): void {
		if (!this.module(id)) return;
		this.active = id;
		this.selected = id;
		if (line !== undefined) this.codePane?.reveal(line, column);
		else this.codePane?.focusCode();
	}

	protected override willUpdate(changed: PropertyValues<this>): void {
		const ids = new Set(this.modules.map((module) => module.id));
		// A module the project no longer has closes; with no project yet, the host's choice waits.
		if (this.active && this.project && !ids.has(this.active)) this.active = '';
		if (!this.active && changed.has('project'))
			this.active =
				this.modules.find((m) => m.kind !== 'document')?.id ?? this.modules[0]?.id ?? '';
		this.opened = this.opened.filter((id) => ids.has(id));
		if (this.active && !this.opened.includes(this.active))
			this.opened = [...this.opened, this.active];
		if (!this.selected || !ids.has(this.selected)) this.selected = this.active;
		if (changed.has('selected')) {
			this.nameDraft = null;
			this.nameError = '';
		}
		if (changed.has('modal') && this.modal) {
			const active = modalActiveElement(this.ownerDocument);
			this.returnFocus = active instanceof HTMLElement && !this.contains(active) ? active : null;
		}
	}

	protected override updated(changed: PropertyValues<this>): void {
		const tools = [...this.renderRoot.querySelectorAll<HTMLElement>('.toolbar .tool')];
		keepTabStop(
			tools,
			tools.find((tool) => tool.tabIndex === 0),
		);
		if (changed.has('modal') && this.modal) this.codePane?.focusCode();
		else if (changed.has('modal') && changed.get('modal')) this.restoreFocus();
	}

	override disconnectedCallback(): void {
		super.disconnectedCallback();
		if (this.modal) this.restoreFocus();
	}

	private restoreFocus(): void {
		const target = this.returnFocus;
		this.returnFocus = null;
		if (target?.isConnected) target.focus();
	}

	private run(): void {
		if (!this.active || this.running || this.project?.locked) return;
		const procedure = this.codePane?.currentProcedure?.name ?? null;
		this.fire(VBA_EDITOR_EVENTS.run, { module: this.active, procedure });
	}

	private async confirmRemove(): Promise<void> {
		const module = this.module(this.selected);
		if (!module || !this.editable || module.kind === 'document') return;
		const sure = await confirmDialog({
			title: this.t('removeTitle'),
			message: this.t('removeMessage', { module: module.name }),
			confirmLabel: this.t('removeConfirm'),
			cancelLabel: this.t('cancel'),
			tone: 'danger',
			host: this,
		});
		if (sure) this.fire(VBA_EDITOR_EVENTS.remove, { module: module.id });
	}

	private commitName(): void {
		const module = this.module(this.selected);
		const name = (this.nameDraft ?? '').trim();
		if (!module || this.nameDraft === null || name === module.name) return;
		const taken = this.modules.some(
			(other) => other.id !== module.id && other.name.toLowerCase() === name.toLowerCase(),
		);
		if (!isVbaModuleName(name)) this.nameError = this.t('invalidModuleName');
		else if (taken) this.nameError = this.t('duplicateModuleName', { name });
		else {
			this.nameError = '';
			this.nameDraft = null;
			this.fire(VBA_EDITOR_EVENTS.rename, { module: module.id, name });
		}
	}

	private onKey(event: KeyboardEvent): void {
		const root = this.renderRoot as ShadowRoot;
		if (event.key === 'F5' && !event.ctrlKey && !event.altKey && !event.shiftKey) {
			event.preventDefault();
			this.run();
		} else if (event.key === 'F6') {
			event.preventDefault();
			const regions = editorRegions(root, this.codePane);
			const at = regionOf(regions, modalActiveElement(this.ownerDocument));
			const step = event.shiftKey ? -1 : 1;
			focusRegion(regions[(at + step + regions.length) % regions.length]);
		} else if (roveEditor(root, event)) {
			return;
		} else if (this.modal && event.key === 'Escape' && !event.defaultPrevented) {
			event.preventDefault();
			this.fire(VBA_EDITOR_EVENTS.close, {});
		} else if (this.modal) {
			const window = root.querySelector<HTMLElement>('.window');
			if (window) trapTab(event, window);
		}
	}

	private onCodeChange(event: Event): void {
		event.stopPropagation();
		const pane = event.target as OfficeUiVbaCodePane;
		const module = pane.dataset.module ?? '';
		this.fire(VBA_EDITOR_EVENTS.sourceChange, {
			module,
			source: (event as CustomEvent<{ source: string }>).detail.source,
		});
		this.requestUpdate();
	}

	protected override render() {
		const t = this.t;
		const project = this.project;
		const locked = !!project?.locked;
		const editable = this.editable;
		const selected = this.module(this.selected);
		const shown = this.module(this.active);
		const pane = this.codePane;
		const problems: Problem[] = this.modules.flatMap((module) =>
			(module.diagnostics ?? []).map((item) => ({ ...item, module })),
		);
		const title = project ? t('editorTitleProject', { project: project.name }) : t('editorTitle');
		return html`<div
			class="window"
			role=${this.modal ? 'dialog' : 'region'}
			aria-modal=${this.modal ? 'true' : nothing}
			aria-labelledby="title"
			><header class="title"
				><h2 id="title">${title}</h2>${
					this.modal
						? html`<button
								type="button"
								class="close"
								aria-label=${t('close')}
								title=${t('close')}
								@click=${() => this.fire(VBA_EDITOR_EVENTS.close, {})}
								>${vbaGlyph('close')}</button
							>`
						: nothing
				}</header
			>${renderToolbar(
				{
					editable,
					running: this.running,
					canUndo: !!pane?.canUndo,
					canRedo: !!pane?.canRedo,
					hasCode: !!shown,
					module: selected,
					explorerOpen: this.explorerOpen,
				},
				t,
				{
					insert: (kind) => this.fire(VBA_EDITOR_EVENTS.insert, { kind }),
					remove: () => void this.confirmRemove(),
					undo: () => {
						pane?.undo();
						this.requestUpdate();
					},
					redo: () => {
						pane?.redo();
						this.requestUpdate();
					},
					find: (replace) => pane?.openFind(replace),
					run: () => this.run(),
					reset: () => this.fire(VBA_EDITOR_EVENTS.reset, {}),
					toggleExplorer: () => (this.explorerOpen = !this.explorerOpen),
				},
			)}${
				project?.readOnly && !locked
					? html`<p class="banner" role="note">${project.readOnlyReason ?? t('readOnly')}</p>`
					: nothing
			}<div class="body"
				>${renderSide(
					{
						project,
						selected: this.selected,
						module: selected,
						open: this.explorerOpen,
						locale: this.locale,
						strings: this.strings,
						draft: this.nameDraft,
						error: this.nameError,
						editable,
					},
					t,
					{
						select: (module) => (this.selected = module),
						open: (module) => this.openModule(module),
						input: (name) => {
							this.nameDraft = name;
							this.nameError = '';
						},
						commit: () => this.commitName(),
						revert: () => {
							this.nameDraft = null;
							this.nameError = '';
						},
					},
				)}<div class="panes" @office-vba-code-change=${this.onCodeChange}
					>${
						locked
							? html`<div class="notice" role="note"
									><strong>${t('lockedTitle')}</strong><p>${t('lockedMessage')}</p></div
								>`
							: shown
								? nothing
								: html`<p class="notice" role="note">${t('noModule')}</p>`
					}${repeat(
						this.opened.map((id) => this.module(id)).filter((m): m is VbaEditorModule => !!m),
						(module) => module.id,
						(module) =>
							html`<office-ui-vba-code-pane
								data-module=${module.id}
								?hidden=${module.id !== this.active}
								?read-only=${!editable}
								label=${module.name}
								locale=${this.locale}
								.strings=${this.strings}
								.value=${module.source}
								.highlighter=${this.highlighter}
								.procedures=${module.procedures ?? []}
								.diagnostics=${module.diagnostics ?? []}
							></office-ui-vba-code-pane>`,
					)}</div
				></div
			>${renderBottom({ tab: this.tab, immediate: this.immediateLines, problems }, t, {
				select: (tab) => (this.tab = tab),
				clear: () => this.clearImmediate(),
				open: (problem) => this.openModule(problem.module.id, problem.line, problem.column),
			})}</div
		>`;
	}
}

export const defineVbaEditor = definer('office-ui-vba-editor', () => OfficeUiVbaEditor, [
	defineVbaProjectTree,
	defineVbaCodePane,
]);
