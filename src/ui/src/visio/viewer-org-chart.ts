import {
	loadModule,
	visioOrgAddPosition,
	visioOrgChangeType,
	visioOrgColumns,
	visioOrgDeletePosition,
	visioOrgHierarchy,
	visioOrgImportEdits,
	visioOrgPeople,
	visioOrgPosition,
	visioOrgReLayout,
	visioSelectionIsOnPage,
} from 'ooxml-core/visio/ui';
import { canEditDiagram, type ViewerController, type ViewerState } from './controller';
import type { VisioOrgChartAction } from './ribbon-action';
import type { RibbonCommand } from './ribbon-parts';
import type { OrgColumnsDialog } from './org-chart-columns-dialog';
import { DataFilePicker, readTable, readWorkbook } from './viewer-data-import';

/** How the core refuses another page size, or to work out what follows from it. */
const PAGE_REFUSAL = /PAGE_SIZE|^EDIT_(PROTECTED_CELL|UNSUPPORTED_DEPENDENCY)$/;

type Command = VisioOrgChartAction['command'];

/** The org chart position the first selected shape is, on the displayed page. */
export function orgChartSelection(state: ViewerState): { pageId: string; id: string } | undefined {
	const page = state.document?.pages[state.pageIndex];
	const first = state.selectedShapes[0];
	if (!page || !first || !visioSelectionIsOnPage(first, page.id)) return undefined;
	return visioOrgPosition(page, first.id) ? { pageId: page.id, id: first.id } : undefined;
}

/**
 * The edits that delete the selected shape when it is an org chart position: Delete Position,
 * which removes its connectors and joins its subordinates to its manager. The Delete key uses
 * it for a lone selected position, as Visio's org chart does.
 */
export function orgChartDeleteSelection(
	state: ViewerState,
): { edits: ReturnType<typeof visioOrgDeletePosition>; message: string } | undefined {
	if (state.selectedShapes.length !== 1) return undefined;
	const selection = orgChartSelection(state);
	const page = state.document?.pages[state.pageIndex];
	if (!selection || !page) return undefined;
	const edits = visioOrgDeletePosition(page, selection.id);
	return edits ? { edits, message: 'Deleted the position and its connectors.' } : undefined;
}

/** The Org Chart tab's controller: one edit batch per command, so undo steps back one command. */
export class ViewerOrgChart {
	#picker: DataFilePicker | undefined;
	#columns: OrgColumnsDialog | undefined;
	constructor(
		private readonly root: ShadowRoot,
		private readonly controller: ViewerController,
		private readonly edit: (run: () => Promise<void>, message: string) => void,
	) {}
	reason(state: ViewerState, command: Command): string | undefined {
		if (!canEditDiagram(state)) return 'Open a .vsdx file to edit the org chart.';
		if (state.loading || state.edit.busy) return 'Wait for the current operation to finish.';
		if (command === 'import') return undefined;
		const selection = orgChartSelection(state);
		if (!selection) return 'Select a position in an org chart.';
		const page = state.document!.pages[state.pageIndex]!;
		if (command === 'coworker' && !visioOrgHierarchy(page).parentOf(selection.id))
			return 'The top position has no manager to add a coworker under.';
		return undefined;
	}
	/**
	 * Org Chart > Import: a CSV or Excel sheet with Name, Title and Reports To columns. When their
	 * headings are not known, the user says which columns those are.
	 */
	#import(): void {
		this.#picker ??= (() => {
			const picker = new DataFilePicker(this.root);
			// The Data tab's own file input is found by this attribute; keep the two apart.
			delete picker.input.dataset.importData;
			picker.input.dataset.importOrg = '';
			return picker;
		})();
		const picker = this.#picker;
		this.edit(async () => {
			const picked = await picker.pick();
			if (!picked) return;
			const table = readTable(await readWorkbook(picked.file), {
				sheet: 0,
				range: '',
				header: true,
			});
			const { name, title, reportsTo } = visioOrgColumns(table);
			let people = [name, title, reportsTo].includes(-1) ? undefined : visioOrgPeople(table);
			let pageId: string | undefined;
			if (!people) {
				const { OrgColumnsDialog: Columns } = await loadModule(
					() => import('./org-chart-columns-dialog'),
				);
				if (this.controller.destroyed) return;
				pageId = this.#page()?.id;
				this.#columns?.close();
				this.#columns = new Columns(this.root, this.controller, table);
				people = await this.#columns.people;
				if (!people) return;
			}
			if (typeof people === 'string') throw new Error(people);
			const state = this.controller.state;
			const page = this.#page();
			// The columns were chosen for the page that was open then.
			if (pageId !== undefined && page?.id !== pageId) return;
			if (!page || this.reason(state, 'import') !== undefined) return;
			const plan = visioOrgImportEdits(page, people);
			if (typeof plan === 'string') throw new Error(plan);
			try {
				await this.controller.applyEdits(plan.edits);
			} catch (error) {
				// A page whose formulas keep it from growing takes the chart as it is.
				const refused =
					plan.grows && PAGE_REFUSAL.test(String((error as { code?: unknown } | null)?.code));
				const kept = refused && page.connectors.length && visioOrgImportEdits(page, people, false);
				if (!kept || typeof kept === 'string') throw error;
				await this.controller.applyEdits(kept.edits);
			}
			this.controller.selectShapes([{ id: plan.firstId, name: '', pageId: page.id }]);
		}, 'Imported the org chart.');
	}
	#page() {
		const { document, pageIndex } = this.controller.state;
		return document?.pages[pageIndex];
	}
	dispose(): void {
		this.#columns?.close();
	}
	run(action: VisioOrgChartAction): void {
		const state = this.controller.state;
		if (this.reason(state, action.command) !== undefined) return;
		if (action.command === 'import') return this.#import();
		const page = state.document?.pages[state.pageIndex];
		const selection = orgChartSelection(state);
		if (!page || !selection) return;
		const { id } = selection;
		if (action.command === 'delete') {
			const plan = orgChartDeleteSelection(state);
			if (!plan?.edits) return;
			const edits = plan.edits;
			this.edit(async () => {
				await this.controller.applyEdits(edits);
				this.controller.selectShapes([]);
			}, plan.message);
		} else if (action.command === 'layout') {
			const edits = visioOrgReLayout(page);
			if (!edits) return;
			this.edit(() => this.controller.applyEdits(edits), 'Laid out the org chart.');
		} else if (action.command === 'type') {
			const edits = action.master && visioOrgChangeType(page, id, action.master);
			if (!edits) return;
			this.edit(() => this.controller.applyEdits(edits), 'Changed the position type.');
		} else {
			const kind = { subordinate: 'subordinate', coworker: 'peer', assistant: 'assistant' }[
				action.command
			] as 'subordinate' | 'peer' | 'assistant';
			const plan = visioOrgAddPosition(page, id, kind);
			if (!plan) return;
			this.edit(async () => {
				await this.controller.applyEdits(plan.edits);
				this.controller.selectShapes([{ id: plan.newId, name: '', pageId: page.id }]);
			}, `Added a ${action.command}.`);
		}
	}
	render(state: ViewerState): void {
		this.#columns?.render();
		// The menu is found by its id: its own button carries no command.
		const types = this.root.querySelector<RibbonCommand>('[data-menu="org-type"]');
		if (types) {
			const reason = this.reason(state, 'type');
			types.disabled = reason !== undefined;
			types.title = reason ?? types.getAttribute('label') ?? '';
		}
		for (const [id, command] of [
			['org-subordinate', 'subordinate'],
			['org-coworker', 'coworker'],
			['org-assistant', 'assistant'],
			['org-delete', 'delete'],
			['org-layout', 'layout'],
			['org-import', 'import'],
			['org-import-data', 'import'],
		] as const) {
			// The Org Chart tab and the Data tab both hold an Import command.
			for (const item of this.root.querySelectorAll<RibbonCommand>(`[command="${id}"]`)) {
				const reason = this.reason(state, command);
				item.disabled = reason !== undefined;
				// Once available again the tooltip is the command's name, not the old reason.
				item.title = reason ?? item.getAttribute('label') ?? item.title;
			}
		}
	}
}
