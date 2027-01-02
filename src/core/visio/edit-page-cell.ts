import { assertOverridable } from './edit-instance-recalculate';
import { singleScope } from './edit-instance-scope';
import { instanceSheet, writeInstanceCell, type InstanceCell } from './edit-instance-sheet';
import { preparePageCellChange } from './edit-page-dependencies';
import { explicitPageSheet, pageById } from './edit-page-setup';
import { DOCUMENT_PAGE } from './edit-recalculate-context';
import type { VisioPageCellEdit } from './edit-sheet-cell';
import { assertNumberCell, numericSheetCell } from './edit-sheet-cell-number';
import { plainSheetCell } from './edit-sheet-cell-text';
import { writePlainSheetCell } from './edit-sheet-commit';
import { deletableSheetRow, insertSheetRow, removeSheetRow } from './edit-sheet-row';
import type { VisioDocumentCellEdit, VisioSheetRowEdit } from './edit-sheet-row-commands';
import type { VisioPackage } from './package';
import { fail } from './package-common';
import { VISIO_CELL_PLACES } from './shape-sheet-names';
import { children } from './sheet';

const SECTIONS = new Set(['User', 'Property', 'Actions', 'Hyperlink', 'Scratch']);
const PLACES = new Set(['Page Layout', 'Print Properties', 'Ruler & Grid']);
/** Page Properties that stand alone; the size and the scale hang together in Page Setup. */
const PROPERTIES =
	/^(ShdwType|ShdwObliqueAngle|ShdwScaleFactor|ShdwOffset[XY]|InhibitSnap|PageLockReplace|PageLockDuplicate|UIVisibility)$/;
/** Settings of the drawing that nothing else follows; the lock cells are Protect Document's. */
const DOCUMENT = /^(OutputFormat|LockPreview|PreviewQuality|PreviewScope|AddMarkup|ViewMarkup)$/;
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

/** The parts of the drawing an edit of a page or document sheet works on. */
export interface StoredSheets {
	pkg: VisioPackage;
	pagesPart: string;
	pages: Element;
	pagePaths: ReadonlyMap<string, string>;
	dirty: Map<string, Element>;
	check: () => void;
}

const storedSheet = (sheet: Element) =>
	singleScope(
		instanceSheet(sheet, sheet.ownerDocument!.createElementNS(sheet.namespaceURI, sheet.localName)),
	);

/** The sections whose formulas are recalculated with the drawing (`isRecalculatedSheetCell`). */
const CALCULATED = new Set(['User', 'Property', 'Scratch']);

/**
 * Give a cell of a page or document sheet a value, or a formula where one is recalculated. Numbers
 * that read the cell on the drawing are worked out again; a reader that cannot be refuses the edit
 * with the reason, and nothing is written.
 */
async function setStoredCell(
	state: StoredSheets,
	owner: string,
	sheet: Element,
	command: { cell: string; formula: string },
	assertCell: (cell: InstanceCell) => void,
): Promise<void> {
	const scope = storedSheet(sheet);
	const cell =
		scope.root.byName.get(command.cell.toLowerCase()) ??
		fail(
			'EDIT_TARGET_NOT_FOUND',
			`The ${owner === DOCUMENT_PAGE ? 'drawing' : 'page'} has no such ShapeSheet cell.`,
		);
	assertCell(cell);
	const what = cell.names[0]!;
	const calculated = CALCULATED.has(cell.section?.name ?? '') && cell.name === 'Value';
	const prepare = (changed: readonly string[], fixed: readonly string[]) =>
		preparePageCellChange(
			state.pkg,
			state.pagesPart,
			state.pages,
			state.pagePaths,
			state.dirty,
			owner,
			changed,
			state.check,
			fixed,
		);
	const plain = plainSheetCell(scope, cell, command.formula);
	if (plain) {
		if (plain.formula && plain.kind === 'text' && !calculated)
			fail('UNSUPPORTED_FORMULA', 'Type a value: only a value can be stored in this cell here.');
		assertOverridable(cell, what, plain.formula);
		await prepare([], cell.names);
		writePlainSheetCell(scope.root, cell, plain);
	} else {
		assertNumberCell(cell);
		const write = numericSheetCell(scope, cell, command.formula, {
			constant: !calculated,
			...(LENGTHS.test(cell.name) ? { unit: 'length' } : {}),
		});
		assertOverridable(cell, what);
		// The index knows a cell by its first name only.
		const refresh = await prepare([what], cell.names.slice(1));
		const node = writeInstanceCell(scope.root, cell, String(write.value || 0));
		if (write.unit) node.setAttribute('U', write.unit);
		else if ('unit' in write) node.removeAttribute('U');
		if (write.formula) node.setAttribute('F', write.formula);
		refresh();
	}
}

/** Type a value into a cell of a page's own sheet, which the pages part holds. */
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
	const state = { pkg, pagesPart, pages, pagePaths, dirty, check };
	await setStoredCell(state, command.pageId, sheet, command, assertPageCell);
	dirty.set(pagesPart, pages);
}

const documentSheet = (document: Element): Element => {
	const sheets = children(document, 'DocumentSheet');
	return sheets.length === 1
		? sheets[0]!
		: fail('EDIT_TARGET_NOT_FOUND', 'The drawing has no ShapeSheet of its own.');
};

function assertDocumentCell(cell: InstanceCell): void {
	if (/^(user|prop)\.msv/.test(cell.names[0]!))
		fail('EDIT_PROTECTED_CELL', 'This cell tells Visio what the drawing is and cannot be changed.');
	const section = cell.section?.name;
	if (section === undefined ? !DOCUMENT.test(cell.name) : !SECTIONS.has(section))
		fail('UNSUPPORTED_SHEET_CELL', 'This cell of the drawing cannot be changed here.');
}

/** Type a value into a cell of the document sheet, which the document part holds. */
export async function setVisioDocumentCell(
	state: StoredSheets,
	documentPart: string,
	document: Element,
	command: VisioDocumentCellEdit,
): Promise<void> {
	// What reads the cell is looked for in the same tree that takes the value.
	state.dirty.set(documentPart, document);
	await setStoredCell(state, DOCUMENT_PAGE, documentSheet(document), command, assertDocumentCell);
}

/** Add or remove a row of a page's or the document's own sheet. */
export async function editVisioStoredRow(
	state: StoredSheets,
	documentPart: string,
	document: Element,
	command: VisioSheetRowEdit,
): Promise<void> {
	const { pageId } = command;
	const { root, cells } = storedSheet(
		pageId === undefined
			? documentSheet(document)
			: explicitPageSheet(pageById(state.pages, pageId)).sheet,
	);
	if (pageId === undefined) state.dirty.set(documentPart, document);
	else state.dirty.set(state.pagesPart, state.pages);
	if (command.type === 'insert-sheet-row') {
		// Handles and connection points belong to a shape: their cells start from its size.
		if (command.section === 'Controls' || command.section === 'Connections')
			fail('UNSUPPORTED_SHEET_CELL', 'Only a shape has controls and connection points.');
		return insertSheetRow(root, command);
	}
	const { row, names } = deletableSheetRow(root, cells, command.cell);
	await preparePageCellChange(
		state.pkg,
		state.pagesPart,
		state.pages,
		state.pagePaths,
		state.dirty,
		pageId ?? DOCUMENT_PAGE,
		[],
		state.check,
		names,
	);
	removeSheetRow(row);
}
