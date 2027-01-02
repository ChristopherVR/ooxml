import { executableCellFormula } from './cell-formula';
import {
	assertNoCrossPageReaders,
	assertNoPageDependents,
	refusePageDependent,
	storedSheetsOf,
} from './edit-instance-checks';
import { effectiveFormula, type InstanceCell, type InstanceSheet } from './edit-instance-sheet';
import { memberScope } from './edit-sheet-member';
import { lookedUp } from './edit-follow-members';
import type { VisioInsertSheetRowEdit, VisioShapeRowEdit } from './edit-sheet-row-commands';
import type { MasterTemplate } from './edit-text-instance';
import { fail } from './package-common';
import { attribute, children } from './sheet';

type Cells = readonly (readonly [name: string, value: string, formula?: string])[];

const TEXT = ['Prompt', ''] as const;
const BLANK = 'No Formula';
/** The cells Visio 16 gives a new row, in its order (`record-visio-sheet-values.ps1`). */
const ROWS: Record<VisioInsertSheetRowEdit['section'], { section: string; cells: Cells }> = {
	User: { section: 'User', cells: [['Value', '0'], TEXT] },
	Property: {
		section: 'Property',
		cells: [
			['Value', '0'],
			TEXT,
			['Label', ''],
			['Format', ''],
			['SortKey', ''],
			['Type', '0'],
			['Invisible', '0'],
			['Verify', '0'],
			['DataLinked', '0'],
			['Calendar', '0'],
		],
	},
	Scratch: {
		section: 'Scratch',
		cells: ['X', 'Y', 'A', 'B', 'C', 'D'].map((name) => [name, '0', BLANK] as const),
	},
	Actions: {
		section: 'Actions',
		cells: [
			['Menu', ''],
			['Action', '0', '""'],
			['Checked', '0'],
			['Disabled', '0'],
			['ReadOnly', '0'],
			['Invisible', '0'],
			['BeginGroup', '0'],
			['FlyoutChild', '0'],
			['TagName', ''],
			['ButtonFace', ''],
			['SortKey', ''],
		],
	},
	Hyperlink: {
		section: 'Hyperlink',
		cells: [
			['Description', ''],
			['Address', ''],
			['SubAddress', ''],
			['ExtraInfo', ''],
			['Frame', ''],
			['NewWindow', '0'],
			['Default', '0'],
			['Invisible', '0'],
			['SortKey', ''],
		],
	},
	Controls: {
		section: 'Control',
		cells: [
			['X', '0', 'Width*0'],
			['Y', '0', 'Height*0'],
			['XDyn', '0', 'Width*0'],
			['YDyn', '0', 'Height*0'],
			['XCon', '0'],
			['YCon', '0'],
			['CanGlue', '1'],
			TEXT,
		],
	},
	Connections: {
		section: 'Connection',
		cells: [
			['X', '0', 'Width*0'],
			['Y', '0', 'Height*0'],
			['DirX', '0'],
			['DirY', '0'],
			['Type', '0'],
			['AutoGen', '0'],
			['Prompt', '', BLANK],
		],
	},
};
const MAX_ROWS = 10_000;

/** Add a row to `sheet`, whose rows come from its master too. */
export function insertSheetRow(sheet: InstanceSheet, edit: VisioInsertSheetRowEdit): void {
	const { section: name, cells } = ROWS[edit.section];
	const { instance, template } = sheet;
	const sections = [instance, template].map((owner) =>
		children(owner, 'Section').find((section) => attribute(section, 'N') === name),
	);
	const rows = sections.flatMap((section) => children(section, 'Row'));
	const names = new Set(rows.map((row) => (attribute(row, 'N') ?? '').toLowerCase()));
	const count = new Set(rows.map((row) => attribute(row, 'N') ?? attribute(row, 'IX'))).size;
	if (count >= MAX_ROWS) fail('LIMIT_FORMULA_CELLS', 'This section has too many rows.');
	if (edit.name && names.has(edit.name.toLowerCase()))
		fail('INVALID_EDIT', 'The section already has a row of this name.');
	names.delete('');
	const create = (element: string) =>
		instance.ownerDocument!.createElementNS(instance.namespaceURI, element);
	const row = create('Row');
	// Scratch rows and connection points have numbers, unless the file names the points.
	if (name === 'Scratch' || (name === 'Connection' && !names.size)) {
		const last = Math.max(-1, ...rows.map((item) => Number(attribute(item, 'IX') ?? 0)));
		if (name === 'Connection') row.setAttribute('T', 'Connection');
		row.setAttribute('IX', String(last + 1));
	} else {
		let number = count + 1;
		while (names.has(`row_${number}`)) number++;
		if (name === 'Connection') row.setAttribute('T', 'Connection');
		row.setAttribute('N', edit.name ?? `Row_${number}`);
	}
	for (const [cell, value, formula] of cells) {
		const node = create('Cell');
		node.setAttribute('N', cell);
		node.setAttribute('V', value);
		if (formula) node.setAttribute('F', formula);
		row.appendChild(node);
	}
	let section = sections[0];
	if (!section) {
		section = create('Section');
		section.setAttribute('N', name);
		const after = ['Text', 'Data1', 'Data2', 'Data3', 'ForeignData', 'Shapes'];
		const tail = Array.from(instance.childNodes).find((node) =>
			after.includes((node as Element).localName),
		);
		instance.insertBefore(section, tail ?? null);
	}
	section.appendChild(row);
}

const mentions = (source: string, names: ReadonlySet<string>) =>
	(source.match(/[A-Za-z_][\w.]*/g) ?? []).some((word) => names.has(word.toLowerCase()));

/** The row of `sheet` that holds the cell, when it can go. Its cells are what may not be read. */
export function deletableSheetRow(
	sheet: InstanceSheet,
	cells: readonly InstanceCell[],
	name: string,
): { row: Element; names: string[] } {
	const cell = sheet.byName.get(name.toLowerCase());
	if (!cell?.row) return fail('EDIT_TARGET_NOT_FOUND', 'The ShapeSheet has no such row.');
	const { row, section } = cell;
	const kind = section!.name;
	if (!Object.values(ROWS).some((item) => item.section === kind))
		fail('UNSUPPORTED_SHEET_CELL', 'Rows of this section are removed on the drawing.');
	const local = cell.local?.parentNode as Element | undefined;
	const own = sheet.cells.filter((item) => item.row === row);
	if (!local || own.some((item) => item.inherited))
		return fail('UNSUPPORTED_SHEET_CELL', 'This row comes from the master of the shape.');
	if (/^msv/i.test(attribute(row, 'N') ?? ''))
		fail('EDIT_PROTECTED_CELL', 'This row tells Visio what the shape is and cannot be removed.');
	// Formulas and glue count these rows, so the numbers of the others have to stay.
	const last = children(local.parentNode as Element, 'Row').at(-1);
	if (['Scratch', 'Control', 'Connection'].includes(kind) && last !== local)
		fail('UNSUPPORTED_SHEET_CELL', 'Only the last row of this section can be removed here.');
	if (kind === 'Connection')
		fail('UNSUPPORTED_SHEET_CELL', 'Connection points are removed with the Connection Point tool.');
	const names = own.flatMap((item) => item.names);
	const row_ = attribute(row, 'N');
	// `User.Cost` may also be read as `User.Cost.Value`, and an action by the name of its row.
	if (row_)
		names.push(`${kind === 'Property' ? 'prop' : kind.toLowerCase()}.${row_.toLowerCase()}`);
	const read = new Set(names);
	for (const other of cells) {
		const source = other.row === row ? undefined : effectiveFormula(other);
		if (source && mentions(source, read))
			fail('EDIT_UNSUPPORTED_DEPENDENCY', 'A formula reads this row; change that formula first.');
	}
	return { row: local, names };
}

/** Take the row out, and its section with the last one. */
export function removeSheetRow(row: Element): void {
	const section = row.parentNode as Element;
	section.removeChild(row);
	if (!children(section, 'Row').length) section.parentNode!.removeChild(section);
}

/** Add or remove a row of a shape on a page, also one inside a group. */
export async function applySheetRowEdit(
	roots: ReadonlyMap<string, Element>,
	edit: VisioShapeRowEdit,
	template: MasterTemplate,
	check: () => void,
): Promise<void> {
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	const scope = await memberScope(root!, edit.shapeId, template, check);
	if (edit.type === 'insert-sheet-row') return insertSheetRow(scope.root, edit);
	const { row, names } = deletableSheetRow(scope.root, scope.cells, edit.cell);
	// A double-click or a menu may set the cell, which no recalculation follows.
	const read = new Set(names);
	for (const node of Array.from(scope.top.instance.getElementsByTagName('Cell'))) {
		check();
		const source = executableCellFormula(attribute(node, 'F'));
		if (source && node.parentNode !== row && mentions(source, read))
			fail('EDIT_UNSUPPORTED_DEPENDENCY', 'A formula reads this row; change that formula first.');
	}
	const changed = new Map([[edit.shapeId, read]]);
	assertNoPageDependents(
		root!,
		scope.top.instance,
		changed,
		check,
		storedSheetsOf(roots, edit.pageId),
	);
	assertNoCrossPageReaders(roots, edit.pageId, changed, check);
	if (await lookedUp(root!, changed, template, check)) refusePageDependent();
	removeSheetRow(row);
}
