import type { PropertyValues } from 'lit';
import type { VbaEditorModule } from '../types';
import { debugKey, EditorDebugger, evaluationMessage, type DebugAction } from './debugger';
import { renderBottom, type BottomState } from './editor-bottom';
import { VbaEditorBase, VBA_EDITOR_EVENTS } from './editor-base';
import { renderSide, renderToolbar, type Problem } from './editor-panels';
import { renderEditorView, renderPanes } from './editor-view';
import { definer } from '../../controls';
import { defineVbaCodePane } from './code-pane';
import { defineVbaProjectTree } from './project-tree';

export { IMMEDIATE_LINES } from './editor-immediate';
export { VBA_EDITOR_EVENTS } from './editor-base';

/**
 * `<office-ui-vba-editor>`: the VBA editor window. The Project Explorer and the Properties window
 * on the side, a code pane per opened module (`office-ui-vba-code-pane`), the Immediate window
 * and the error list below, with splitters between them (drag, or arrow keys) and a button that
 * hides the bottom panel. The host owns the project (`project`), the language service
 * (`highlighter`, and each module's `procedures` and `diagnostics`) and the runtime (`running`,
 * `appendImmediate`, and the statements typed in the Immediate window: set
 * `immediateDisabledReason` when there is nothing to run them); the editor reports what the user
 * did (see {@link VBA_EDITOR_EVENTS}). A locked project lists nothing; a read-only one shows its
 * code but changes nothing. Docked by default; `modal` makes it a full-window dialog (for small
 * screens) that keeps Tab inside and closes on Escape. F5 runs, F6 moves between the regions.
 * `note` is a line the host shows under the toolbar (a read-only project's reason wins).
 */
export class OfficeUiVbaEditor extends VbaEditorBase {
	readonly debug = new EditorDebugger((frame) => {
		if (frame) {
			this.selectTab(this.tab === 'watches' ? 'watches' : 'locals');
			const id = this.modules.find((m) => m.name.toLowerCase() === frame.module.toLowerCase())?.id;
			if (id) {
				this.openModule(id);
				void this.updateComplete.then(async () => {
					const pane = this.codePane;
					await pane?.updateComplete;
					if (this.isConnected && this.active === id && this.debug.current === frame)
						pane?.reveal(frame.line, frame.column);
				});
			}
		}
		this.requestUpdate();
	});

	private inspector: BottomState['inspector'] = null;
	private inspectorLoading = false;

	private get debuggerEnabled() {
		return !!this.project?.canDebug && !this.project.locked;
	}

	protected override willUpdate(changed: PropertyValues<this>) {
		super.willUpdate(changed);
		if (!changed.has('project')) return;
		if (!this.debuggerEnabled) {
			this.debug.reset();
			if (this.tab !== 'errors') this.tab = 'immediate';
			return;
		}
		if (this.debug.breakpoints.length) {
			for (const previous of changed.get('project')?.modules ?? []) {
				const current = this.module(previous.id);
				if (previous.name !== current?.name || previous.source !== current.source)
					this.debug.clearBreakpoints(previous.name);
			}
		}
	}

	/** Loads the Locals and Watches tabs with a run, before its first pause, or when one is shown. */
	private async loadInspector(): Promise<void> {
		if (this.inspector || this.inspectorLoading) return;
		this.inspectorLoading = true;
		try {
			this.inspector = await import('./debug-panel');
		} catch {
			// Offline: the tab says so until it is chosen again or a macro runs.
			this.inspector = false;
		}
		this.inspectorLoading = false;
		this.requestUpdate();
	}

	protected override updated(changed: PropertyValues<this>) {
		super.updated(changed);
		if (!this.debuggerEnabled) return;
		const shown = this.tab === 'locals' || this.tab === 'watches';
		// After a failure only a new choice of the tab or a new run asks again.
		if ((changed.has('running') && this.running) || (shown && this.inspector === null))
			void this.loadInspector();
	}

	override disconnectedCallback(): void {
		this.debug.end();
		super.disconnectedCallback();
	}

	protected override run(): void {
		if (this.debug.snapshot) this.debug.resume('continue');
		else super.run();
	}

	private debugAction(action: DebugAction): void {
		if (!this.debuggerEnabled) return;
		if (action === 'pause') {
			if (this.debug.running && !this.debug.snapshot) this.fire(VBA_EDITOR_EVENTS.pause, {});
		} else if (action === 'toggle' || action === 'condition' || action === 'clear') {
			if (this.running) return;
			const module = this.module(this.active);
			if (action === 'clear') this.debug.clearBreakpoints();
			else if (module && this.codePane) {
				const { line } = this.codePane.caret;
				if (action === 'toggle') this.debug.toggle(module.name, line);
				else this.editCondition(module.name, line);
			}
		} else if (this.debug.snapshot) this.debug.resume(action);
		else if (action === 'stepInto' && !this.running && this.active)
			this.fire(VBA_EDITOR_EVENTS.stepInto, {
				module: this.active,
				procedure: this.codePane?.currentProcedure?.name ?? null,
			});
	}

	/** Opens the condition of a line's breakpoint, setting the breakpoint when there is none. */
	private editCondition(module: string, line: number): void {
		const set = () => this.debug.breakpoints.some((p) => p.module === module && p.line === line);
		if (!set()) this.debug.toggle(module, line);
		if (!set()) return;
		this.selectTab('breakpoints');
		void this.updateComplete.then(() =>
			this.renderRoot
				.querySelector<HTMLInputElement>(`[data-point="${CSS.escape(`${module}:${line}`)}"]`)
				?.focus(),
		);
	}

	/** A paused macro holds the session, so the host could only answer after it ends. */
	private async printPaused(text: string): Promise<void> {
		const error = await this.debug.print(text).catch(() => undefined);
		if (error) this.appendImmediate(evaluationMessage(error, this.t));
	}

	protected override debugShortcut(event: KeyboardEvent): boolean {
		const action = debugKey(event);
		if (!action || !this.debuggerEnabled) return false;
		event.preventDefault();
		event.stopPropagation();
		if (!event.repeat) this.debugAction(action);
		return true;
	}

	protected override render() {
		const t = this.t;
		const project = this.project;
		const locked = !!project?.locked;
		const editable = this.editable && !this.running;
		const debug = this.debuggerEnabled ? this.debug : null;
		const selected = this.module(this.selected);
		const pane = this.codePane;
		const problems: Problem[] = this.modules.flatMap((module) =>
			(module.diagnostics ?? []).map((item) => ({ ...item, module })),
		);
		const toolbar = renderToolbar(
			{
				editable,
				running: this.running,
				canUndo: !!pane?.canUndo,
				canRedo: !!pane?.canRedo,
				hasCode: !!this.module(this.active),
				module: selected,
				explorerOpen: this.explorerOpen,
				debug,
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
				debugAction: (action) => this.debugAction(action),
				reset: () => this.fire(VBA_EDITOR_EVENTS.reset, {}),
				toggleExplorer: () => (this.explorerOpen = !this.explorerOpen),
			},
		);
		const side = renderSide(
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
		);
		const bottom = renderBottom(
			{
				tab: this.tab,
				debug,
				inspector: this.inspector,
				open: this.bottomOpen,
				problems,
				immediateReason: this.immediateDisabledReason,
			},
			t,
			{
				select: (tab) => {
					this.inspector ||= null;
					this.selectTab(tab);
					this.requestUpdate();
				},
				toggle: () => (this.bottomOpen = !this.bottomOpen),
				clear: () => this.clearImmediate(),
				open: (problem) => this.openModule(problem.module.id, problem.line, problem.column),
				openLine: (name, line) => {
					const id = this.modules.find((m) => m.name === name)?.id;
					if (id) this.openModule(id, line);
				},
				immediateKey: (event) =>
					this.immediateLog.onKey(event, (text) => {
						if (this.debug.snapshot) void this.printPaused(text);
						else this.fire(VBA_EDITOR_EVENTS.immediate, { text });
					}),
			},
		);
		return renderEditorView({
			t,
			modal: this.modal,
			title: project ? t('editorTitleProject', { project: project.name }) : t('editorTitle'),
			toolbar,
			banner: project?.readOnly && !locked ? (project.readOnlyReason ?? t('readOnly')) : this.note,
			side,
			explorerOpen: this.explorerOpen,
			sideWidth: this.sideWidth,
			bottomHeight: this.bottomHeight,
			bottomOpen: this.bottomOpen,
			panes: renderPanes({
				t,
				locked,
				debug,
				running: this.running,
				active: this.active,
				modules: this.opened.map((id) => this.module(id)).filter((m): m is VbaEditorModule => !!m),
				editable,
				locale: this.locale,
				strings: this.strings,
				highlighter: this.highlighter,
			}),
			bottom,
			close: () => this.fire(VBA_EDITOR_EVENTS.close, {}),
			resizeSide: (value) => (this.sideWidth = value),
			resizeBottom: (value) => (this.bottomHeight = value),
			codeChange: (event) => this.onCodeChange(event),
		});
	}
}

export const defineVbaEditor = definer('office-ui-vba-editor', () => OfficeUiVbaEditor, [
	defineVbaProjectTree,
	defineVbaCodePane,
]);
