import { importMarkup, userRow } from './data-graphic-masters';
import { DATA_GRAPHIC_DISPLAY_ROW, isDataGraphicCallout } from './edit-data-graphic-owner';
import { graphicCell, graphicRow } from './edit-data-graphic-sheets';
import { cells, setCell } from './edit-geometry-cells';
import { attribute, children } from './sheet';

/**
 * The group a shape becomes when it gets a data graphic, and the shape it is again without one.
 * Visio 16 keeps the shape where it is: an instance keeps its `Master` and every cell, text and
 * Shape Data row it had, only its type becomes `Group`, and the callouts are its members (recorded
 * in `__fixtures__/data-graphic-owners-native.md`). A group stays the group it was.
 */

/** The rows the graphic adds to its owner's User section. */
const OWNER_ROWS = [DATA_GRAPHIC_DISPLAY_ROW, 'msvLayoutIncludeSubshapes'];
/** Visio opens the text of such a group, not a member, with a double-click. */
const OPEN_TEXT = 'OPENTEXTWIN()';

const value = (node: Element | undefined) => node && attribute(node, 'V');

function insertCell(shape: Element, name: string, text: string, formula?: string): void {
	const node = shape.ownerDocument!.createElementNS(shape.namespaceURI, 'Cell');
	node.setAttribute('N', name);
	node.setAttribute('V', text);
	if (formula) node.setAttribute('F', formula);
	const anchor = Array.from(shape.childNodes).find(
		(child) => child.nodeType === 1 && (child as Element).localName !== 'Cell',
	);
	shape.insertBefore(node, anchor ?? null);
}

/** Take the graphic's callouts and its owner rows off a shape, as far as it was made by this. */
export function clearDataGraphic(owner: Element, master: Element | undefined): Element[] {
	const removed: Element[] = [];
	for (const container of children(owner, 'Shapes'))
		for (const member of children(container, 'Shape'))
			if (isDataGraphicCallout(member)) {
				removed.push(member);
				container.removeChild(member);
			}
	for (const container of children(owner, 'Shapes'))
		if (!children(container, 'Shape').length) owner.removeChild(container);
	for (const section of children(owner, 'Section').filter(
		(item) => attribute(item, 'N') === 'User',
	)) {
		for (const row of children(section, 'Row'))
			if (OWNER_ROWS.includes(attribute(row, 'N') ?? '')) section.removeChild(row);
		if (!children(section, 'Row').length) owner.removeChild(section);
	}
	// The members of a group are its own or its master's: it stays a group without a graphic.
	if (
		attribute(owner, 'Type') === 'Group' &&
		!children(owner, 'Shapes').length &&
		(!master || attribute(master, 'Type') !== 'Group')
	) {
		owner.setAttribute('Type', 'Shape');
		const own = cells(owner);
		const drop = (name: string) => {
			const node = own.get(name);
			if (node) owner.removeChild(node);
		};
		drop('DisplayMode');
		// These two are only ever written together, so a lock of the user's own is left alone.
		if (value(own.get('IsSnapTarget')) === '0' && value(own.get('LockGroup')) === '1') {
			drop('IsSnapTarget');
			drop('LockGroup');
			const click = own.get('EventDblClick');
			if (
				click &&
				attribute(click, 'F') === OPEN_TEXT &&
				!graphicCell(master, undefined, 'EventDblClick')
			)
				drop('EventDblClick');
		}
	}
	return removed;
}

/** Whether the graphic of a shape is one its master has, whose callouts are not the shape's own. */
export const inheritsDataGraphic = (master: Element | undefined): boolean =>
	master !== undefined &&
	graphicRow(master, undefined, 'User', DATA_GRAPHIC_DISPLAY_ROW) !== undefined;

function insertSection(shape: Element, section: Element): void {
	const anchor = Array.from(shape.childNodes).find(
		(child) =>
			child.nodeType === 1 &&
			['Text', 'Data1', 'Data2', 'Data3', 'ForeignData', 'Shapes'].includes(
				(child as Element).localName,
			),
	);
	shape.insertBefore(section, anchor ?? null);
}

/** Make a shape the group of its callouts and name its graphic. Returns the member container. */
export function makeDataGraphicGroup(
	owner: Element,
	master: Element | undefined,
	size: { width: number; height: number },
	graphicUid: string,
): Element {
	const own = cells(owner);
	const wasGroup = (attribute(owner, 'Type') ?? attribute(master ?? owner, 'Type')) === 'Group';
	owner.setAttribute('Type', 'Group');
	// A group's pose edits need the cells a Visio-saved shape always has; an instance has them
	// from its master.
	if (!master)
		for (const [name, cached, formula] of [
			['LocPinX', size.width / 2, 'Width*0.5'],
			['LocPinY', size.height / 2, 'Height*0.5'],
			['Angle', 0],
			['FlipX', 0],
			['FlipY', 0],
		] as const)
			if (!own.has(name)) setCell(owner, name, cached, formula);
	if (!wasGroup) {
		if (!own.has('DisplayMode')) insertCell(owner, 'DisplayMode', '1');
		const has = (name: string) => graphicCell(owner, master, name) !== undefined;
		if (!own.has('IsSnapTarget') && !own.has('LockGroup')) {
			if (!has('EventDblClick')) insertCell(owner, 'EventDblClick', '0', OPEN_TEXT);
			insertCell(owner, 'IsSnapTarget', '0');
			insertCell(owner, 'LockGroup', '1');
		}
	}
	const document = owner.ownerDocument!;
	const rows = importMarkup(
		document,
		owner.namespaceURI!,
		`<Section N='User'>${userRow('msvLayoutIncludeSubshapes', 1, 'TRUE', 'BOOL')}${userRow(DATA_GRAPHIC_DISPLAY_ROW, 254, `USE(${graphicUid})`)}</Section>`,
	);
	const user = children(owner, 'Section').find((section) => attribute(section, 'N') === 'User');
	if (user) for (const row of children(rows, 'Row')) user.appendChild(row);
	else insertSection(owner, rows);
	let container = children(owner, 'Shapes')[0];
	if (!container) {
		container = document.createElementNS(owner.namespaceURI, 'Shapes');
		owner.appendChild(container);
	}
	return container;
}
