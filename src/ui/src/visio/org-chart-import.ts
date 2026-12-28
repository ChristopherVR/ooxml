import {
	visioOrgColumns,
	visioOrgImportEdits,
	visioOrgPeople,
	type VisioDataTable,
} from 'ooxml-core/visio/ui';
import type { ViewerController } from './controller';
import { OrgColumnsDialog } from './org-chart-columns-dialog';

/** How the core refuses another page size, or to work out what follows from it. */
const PAGE_REFUSAL = /PAGE_SIZE|^EDIT_(PROTECTED_CELL|UNSUPPORTED_DEPENDENCY)$/;

/**
 * Draws the people of a sheet with Name, Title and Reports To columns as an org chart on the
 * displayed page. When their headings are not known, the user says which columns those are.
 */
export async function importOrgChart(
	table: VisioDataTable,
	root: ShadowRoot,
	controller: ViewerController,
	/** Whether the page can take a chart now. */
	allowed: () => boolean,
	/** Told of the dialog, which closes with the viewer. */
	opened: (dialog: OrgColumnsDialog) => unknown,
): Promise<void> {
	const displayed = () => {
		const { document, pageIndex } = controller.state;
		return document?.pages[pageIndex];
	};
	const { name, title, reportsTo } = visioOrgColumns(table);
	let people = [name, title, reportsTo].includes(-1) ? undefined : visioOrgPeople(table);
	let pageId: string | undefined;
	if (!people) {
		pageId = displayed()?.id;
		const dialog = new OrgColumnsDialog(root, controller, table);
		opened(dialog);
		people = await dialog.people;
		if (!people) return;
	}
	if (typeof people === 'string') throw new Error(people);
	const page = displayed();
	// The columns were chosen for the page that was open then.
	if (pageId !== undefined && page?.id !== pageId) return;
	if (!page || !allowed()) return;
	const plan = visioOrgImportEdits(page, people);
	if (typeof plan === 'string') throw new Error(plan);
	try {
		await controller.applyEdits(plan.edits);
	} catch (error) {
		// A page whose formulas keep it from growing takes the chart as it is.
		const refused =
			plan.grows && PAGE_REFUSAL.test(String((error as { code?: unknown } | null)?.code));
		const kept = refused && page.connectors.length && visioOrgImportEdits(page, people, false);
		if (!kept || typeof kept === 'string') throw error;
		await controller.applyEdits(kept.edits);
	}
	controller.selectShapes([{ id: plan.firstId, name: '', pageId: page.id }]);
}
