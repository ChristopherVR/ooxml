import { pointOn } from '../geometry/curve-piece';
import type { PageOutlines } from './edit-connector-outline';
import { setCell } from './edit-geometry-cells';
import type { VisioOperation } from './edit-operation-commands';
import { lineFrameCells } from './edit-shape-create';
import { operationSections, outlineBox, type OperationOutline } from './operation-geometry';
import { attribute, type Cell, type Cells } from './sheet';
import { replacedByStyle } from './style-inheritance';

/** What a new shape takes from the shape it was made of: styles, formats and maybe the text. */
export interface OperationLook {
	styles: ReadonlyMap<string, string>;
	cells: Cells;
	sections: readonly { name: string; index: string; cells: Cells; rows: LookRow[] }[];
	text?: Element;
}
interface LookRow {
	index: string;
	name?: string;
	cells: Cells;
}

/** Only formulas of the theme stay; others may read cells that go with the old shape. */
const themed = /^THEMEVAL\((?:"[^"]*"(?:,\d+)?)?\)$/;
const formats = replacedByStyle(() => true) || undefined;

const kept = (cells: Cells): Cells =>
	new Map(
		[...cells].map(([name, cell]): [string, Cell] => {
			const own = cell.formula === 'Inh' ? cell.inheritedFormula : cell.formula;
			return [
				name,
				{
					value: cell.value ?? '0',
					...(own && themed.test(own) ? { formula: own } : {}),
					...(cell.unit === undefined ? {} : { unit: cell.unit }),
				},
			];
		}),
	);

/**
 * As Visio 16 does it: the line, the fill, the effects and the text formats go over, but not the name,
 * Shape Data, layers, connection points or behavior. The pieces of Fragment, Trim and Offset have no
 * text; Join and Offset make outlines without a fill.
 */
export function shapeLook(
	shape: Element,
	read: PageOutlines,
	operation: VisioOperation,
): OperationLook {
	const { sheet, styles, text } = read.effective(shape);
	const cells = kept(new Map([...sheet.cells].filter(([name]) => formats?.cell(name))));
	// The rounding of the corners is part of the new outline.
	cells.set('Rounding', { value: '0' });
	if (operation === 'join' || operation === 'offset') cells.set('FillPattern', { value: '0' });
	const sections = [...sheet.sections.values()]
		.filter(({ name }) => formats?.section(name))
		.map((section) => ({
			name: section.name,
			index: section.index,
			cells: kept(section.cells),
			rows: [...section.rows.values()].map(({ index, name, cells: own }) => ({
				index,
				...(name === undefined ? {} : { name }),
				cells: kept(own),
			})),
		}));
	const words = !['fragment', 'trim', 'offset'].includes(operation);
	return { styles, cells, sections, ...(text && words ? { text } : {}) };
}

/** Fill in the empty shape. An outline that is one straight line makes a line with two ends. */
export function writeOperationShape(
	shape: Element,
	look: OperationLook,
	outlines: readonly OperationOutline[],
): void {
	const doc = shape.ownerDocument!;
	const node = (name: string) => doc.createElementNS(shape.namespaceURI, name);
	for (const [name, id] of look.styles) shape.setAttribute(name, id);
	const only = outlines.length === 1 && outlines[0]!.pieces.length === 1 && outlines[0]!.pieces[0]!;
	const line = only && only.kind === 'line' && only;
	const box = outlineBox(outlines);
	const width = box.maxX - box.minX,
		height = box.maxY - box.minY;
	const frame = line
		? lineFrameCells(pointOn(line, 0), pointOn(line, 1))
		: ([
				['PinX', box.minX + width / 2],
				['PinY', box.minY + height / 2],
				['Width', width],
				['Height', height],
				['LocPinX', width / 2, 'Width*0.5'],
				['LocPinY', height / 2, 'Height*0.5'],
				['Angle', 0],
				['FlipX', 0],
				['FlipY', 0],
				['ResizeMode', 0],
			] as const);
	for (const [name, value, formula] of frame) setCell(shape, name, value, formula);
	const add = (parent: Element, cells: Cells) => {
		for (const [name, { value, formula, unit }] of cells) {
			const cell = node('Cell');
			cell.setAttribute('N', name);
			cell.setAttribute('V', value ?? '0');
			if (unit !== undefined) cell.setAttribute('U', unit);
			if (formula !== undefined) cell.setAttribute('F', formula);
			parent.appendChild(cell);
		}
	};
	add(shape, look.cells);
	for (const { name, index, cells, rows } of look.sections) {
		const section = node('Section');
		section.setAttribute('N', name);
		if (index !== '0') section.setAttribute('IX', index);
		add(section, cells);
		for (const own of rows) {
			const row = node('Row');
			if (own.name !== undefined) row.setAttribute('N', own.name);
			else row.setAttribute('IX', own.index);
			add(row, own.cells);
			section.appendChild(row);
		}
		shape.appendChild(section);
	}
	const sections = line
		? operationSections(
				shape,
				[
					{
						pieces: [
							{
								kind: 'line',
								points: [
									{ x: 0, y: 0 },
									{ x: Math.hypot(width, height), y: 0 },
								],
							},
						],
						fill: false,
					},
				],
				{ minX: 0, minY: 0, maxX: Math.hypot(width, height), maxY: 0 },
			)
		: operationSections(shape, outlines, box);
	for (const section of sections) shape.appendChild(section);
	if (look.text) shape.appendChild(plainFields(look.text.cloneNode(true) as Element));
}

/** The fields of a text as the words they show: what they read stayed with the old shape. */
function plainFields(text: Element): Element {
	for (const child of Array.from(text.childNodes)) {
		if (child.nodeType !== 1) continue;
		const element = child as Element;
		if (element.localName === 'fld')
			text.replaceChild(text.ownerDocument!.createTextNode(element.textContent ?? ''), element);
		else if (attribute(element, 'IX') === undefined) text.removeChild(element);
	}
	return text;
}
