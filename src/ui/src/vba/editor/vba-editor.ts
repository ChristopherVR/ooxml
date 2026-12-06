import type { VbaEditorModule } from '../types';
import { renderBottom } from './editor-bottom';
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
	protected override render() {
		const t = this.t;
		const project = this.project;
		const locked = !!project?.locked;
		const editable = this.editable;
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
				open: this.bottomOpen,
				problems,
				immediateReason: this.immediateDisabledReason,
			},
			t,
			{
				select: (tab) => this.selectTab(tab),
				toggle: () => (this.bottomOpen = !this.bottomOpen),
				clear: () => this.clearImmediate(),
				open: (problem) => this.openModule(problem.module.id, problem.line, problem.column),
				immediateKey: (event) =>
					this.immediateLog.onKey(event, (text) =>
						this.fire(VBA_EDITOR_EVENTS.immediate, { text }),
					),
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
