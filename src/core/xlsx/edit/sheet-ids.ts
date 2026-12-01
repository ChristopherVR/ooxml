// The id a new sheet gets. It lives in the edit layer rather than in `workbook.ts`, which every
// format's model helpers import, so reading the source package stays out of their bundles.
import type { Workbook } from '../model';
import { SourceIndex } from '../read/package';
import { parseWorkbookPart } from '../read/workbook-part';
import { nextSheetId } from '../workbook';

const sourceCeilings = new WeakMap<object, number>();

/** The highest `sheetId` in the source package's `workbook.xml` (0 without a source). */
function sourceSheetIdCeiling(workbook: Workbook): number {
	const source = workbook.source;
	if (!source) return 0;
	const cached = sourceCeilings.get(source);
	if (cached !== undefined) return cached;
	let ceiling = 0;
	try {
		const index = new SourceIndex(source.parts);
		const part = index.workbookPart();
		const xml = part ? index.text(part) : undefined;
		if (xml)
			for (const sheet of parseWorkbookPart(xml).sheets) ceiling = Math.max(ceiling, sheet.sheetId);
	} catch {
		// An unreadable source workbook part leaves the ceiling at what the sheets themselves hold.
	}
	sourceCeilings.set(source, ceiling);
	return ceiling;
}

/**
 * The `sheetId` for a sheet added by an edit: unused by the sheets now and by the sheets of the
 * source `workbook.xml`, so the id of a sheet deleted since load is never given to a new one (the
 * parts the save copies as they are still name the old sheet by it, and would read the new sheet
 * as a rename of it instead of a deleted reference). No edit changes the source, so undo needs no
 * extra state.
 */
export const newSheetId = (workbook: Workbook): number =>
	Math.max(nextSheetId(workbook), sourceSheetIdCeiling(workbook) + 1);
