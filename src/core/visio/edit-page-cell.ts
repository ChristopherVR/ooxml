import { assertOverridable } from './edit-instance-recalculate';
import { singleScope } from './edit-instance-scope';
import { instanceSheet, writeInstanceCell, type InstanceCell } from './edit-instance-sheet';
import { preparePageCellChange } from './edit-page-dependencies';
import { explicitPageSheet, pageById } from './edit-page-setup';
import type { VisioPageCellEdit } from './edit-sheet-cell';
import { assertNumberCell, numericSheetCell } from './edit-sheet-cell-number';
import { plainSheetCell, writePlainSheetCell } from './edit-sheet-cell-text';
import type { VisioPackage } from './package';
import { fail } from './package-common';
import { VISIO_CELL_PLACES } from './shape-sheet-names';

const SECTIONS = new Set(['User', 'Property', 'Actions', 'Hyperlink', 'Scratch']);
const PLACES = new Set(['Page Layout', 'Print Properties', 'Ruler & Grid']);
/** Page Properties that stand alone; the size and the scale hang together in Page Setup. */
const PROPERTIES =
	/^(ShdwType|ShdwObliqueAngle|ShdwScaleFactor|ShdwOffset[XY]|InhibitSnap|PageLockReplace|PageLockDuplicate|UIVisibility)$/;
/** Lengths of a page, for a cell saved without its unit. */
const LENGTHS =
	/^(Page(Left|Right|Top|Bottom)Margin|(Avenue|Block)Size[XY]|LineTo(Line|Node)[XY]|[XY](GridSpacing|GridOrigin|RulerOrigin)|ShdwOffset[XY])$/;

function assertPageCell(cell: InstanceCell): void {
	const section = cell.section?.name;
	if (/^(user|prop)\.msv/.test(cell.names[0]!))
		fail('EDIT_PROTECTED_CELL', 'This cell tells Visio what the page is and cannot be changed.');
	if (section === 'Layer')
		fail('UNSUPPORTED_SHEET_CELL', 'Layers are changed in Layer Properties.');
	const place = VISIO_CELL_PLACES.get(cell.name)?.[0] ?? '';
	if (
		section === undefined ? PLACES.has(place) || PROPERTIES.test(cell.name) : SECTIONS.has(section)
	)
		return;
	fail(
		'UNSUPPORTED_SHEET_CELL',
		section === undefined && place === 'Page Properties'
			? 'The size and the scale of a page are changed in Page Setup.'
			: 'This cell of the page cannot be changed here.',
	);
}

/**
 * Type a value into a cell of a page's own sheet, which the pages part holds. Numbers that read the
 * cell on the drawing are recalculated; a reader that cannot be (text, a formula of the page sheet
 * or of a master) refuses the edit with the reason, and nothing is written.
 */
export async function setVisioPageCell(
	pkg: VisioPackage,
	pagesPart: string,
	pages: Element,
	pagePaths: ReadonlyMap<string, string>,
	dirty: Map<string, Element>,
	command: VisioPageCellEdit,
	check: () => void,
): Promise<void> {
	const { sheet } = explicitPageSheet(pageById(pages, command.pageId));
	const scope = singleScope(
		instanceSheet(sheet, sheet.ownerDocument!.createElementNS(sheet.namespaceURI, 'PageSheet')),
	);
	const cell =
		scope.root.byName.get(command.cell.toLowerCase()) ??
		fail('EDIT_TARGET_NOT_FOUND', 'The page has no such ShapeSheet cell.');
	assertPageCell(cell);
	const what = cell.names[0]!;
	const prepare = (changed: readonly string[], fixed: readonly string[]) =>
		preparePageCellChange(
			pkg,
			pagesPart,
			pages,
			pagePaths,
			dirty,
			command.pageId,
			changed,
			check,
			fixed,
		);
	const plain = plainSheetCell(scope, cell, command.formula);
	if (plain) {
		assertOverridable(cell, what, plain.formula);
		await prepare([], cell.names);
		writePlainSheetCell(scope.root, cell, plain);
	} else {
		assertNumberCell(cell);
		const write = numericSheetCell(scope, cell, command.formula, {
			constant: true,
			...(LENGTHS.test(cell.name) ? { unit: 'length' } : {}),
		});
		assertOverridable(cell, what);
		// The index knows a cell by its first name only.
		const refresh = await prepare([what], cell.names.slice(1));
		const node = writeInstanceCell(scope.root, cell, String(write.value || 0));
		if (write.unit) node.setAttribute('U', write.unit);
		refresh();
	}
	dirty.set(pagesPart, pages);
}
