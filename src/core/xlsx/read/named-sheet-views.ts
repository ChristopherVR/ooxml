// Named sheet views (the Sheet View group of Excel's View tab): a part per sheet listing
// each view's name and GUID with the filters and sorts it applies. The names are read for display;
// the part stays in the package and is written back verbatim through the sheet's relationship.
import { parseReadOnlyDataXml } from './limits';
import type { NamedSheetView } from '../model';
import type { SourceIndex } from './package';

export const NAMED_SHEET_VIEW_REL =
	'http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView';
const NAMED_SHEET_VIEWS_NS =
	'http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews';

/** The named sheet views of a sheet part, in file order; empty when it has none. */
export function readNamedSheetViews(
	source: SourceIndex,
	sheetPart: string,
	maxElements?: number,
): NamedSheetView[] {
	const views: NamedSheetView[] = [];
	for (const rel of source.rels(sheetPart).values()) {
		if (rel.type !== NAMED_SHEET_VIEW_REL) continue;
		const part = source.target(sheetPart, rel);
		const xml = part ? source.text(part) : undefined;
		if (!xml) continue;
		try {
			const root = parseReadOnlyDataXml(xml, 'XLSX named sheet views', maxElements).documentElement;
			for (const node of Array.from(
				root.getElementsByTagNameNS(NAMED_SHEET_VIEWS_NS, 'namedSheetView'),
			)) {
				const name = node.getAttribute('name');
				if (name) views.push({ id: node.getAttribute('id') ?? '', name });
			}
		} catch {
			// An unreadable part is still kept; it only goes unlisted.
		}
	}
	return views;
}
