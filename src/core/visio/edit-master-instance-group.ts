import { transform } from './geometry';
import { visioFormulaCachedValue } from './formula';
import { visioFormulaFunctions } from './formula-functions';
import { executableCellFormula } from './cell-formula';
import { fail } from './package-common';
import { attribute, children } from './sheet';

/** One cell of a top-level shape in the group's coordinates, with the formula it is saved with. */
export interface MasterGroupCell {
	name: string;
	value: number;
	formula: string;
}

/** One top-level shape of a master, placed in the group Visio makes when the master is dropped. */
export interface MasterGroupPart {
	shape: Element;
	cells: readonly MasterGroupCell[];
}

export interface MasterGroupLayout {
	width: number;
	height: number;
	parts: readonly MasterGroupPart[];
}

const REFUSAL = 'UNSUPPORTED_MASTER_INSTANCE';
const ENDS = ['BeginX', 'BeginY', 'EndX', 'EndY'] as const;

const cellOf = (shape: Element, name: string) =>
	children(shape, 'Cell').find((item) => attribute(item, 'N') === name);

/** A connector or line: it is placed by its two ends. */
export const isOneDimensional = (shape: Element): boolean =>
	!!cellOf(shape, 'BeginX') || !!cellOf(shape, 'EndX');

function number(shape: Element, name: string, fallback?: number): number {
	const cell = cellOf(shape, name);
	if (!cell) {
		if (fallback !== undefined) return fallback;
		return fail(REFUSAL, 'A shape of the master has no size or position.');
	}
	try {
		if (cell.hasAttribute('E')) throw new Error('error value');
		return visioFormulaCachedValue(attribute(cell, 'V') ?? '', attribute(cell, 'U')).value;
	} catch {
		return fail(REFUSAL, 'A shape of the master has a size or position that is not a number.');
	}
}

/** Where the shape's own box lies on the master page, turned and flipped as it is drawn. */
function box(shape: Element) {
	const line = isOneDimensional(shape);
	const width = number(shape, 'Width'),
		height = number(shape, 'Height');
	if (!line && (!(width > 0) || !(height > 0)))
		fail(REFUSAL, 'A shape of the master has no positive size.');
	const [a, b, c, d, e, f] = transform(
		number(shape, 'PinX'),
		number(shape, 'PinY'),
		number(shape, 'LocPinX', width / 2),
		number(shape, 'LocPinY', height / 2),
		number(shape, 'Angle', 0),
		number(shape, 'FlipX', 0) !== 0,
		number(shape, 'FlipY', 0) !== 0,
	);
	const corners = [
		[0, 0],
		[width, 0],
		[0, height],
		[width, height],
	].map(([x, y]) => [a * x! + c * y! + e, b * x! + d * y! + f] as const);
	const xs = corners.map(([x]) => x),
		ys = corners.map(([, y]) => y);
	return {
		shape,
		line,
		width,
		height,
		left: Math.min(...xs),
		right: Math.max(...xs),
		bottom: Math.min(...ys),
		top: Math.max(...ys),
	};
}

/**
 * A line's ends either are plain numbers or walk to the shapes the line is glued to, which are in
 * the group as well. Anything else would be read from the master page, which the group leaves.
 */
function endFormula(shape: Element, name: string, glued: boolean): string | undefined {
	const source = executableCellFormula(attribute(cellOf(shape, name), 'F'));
	if (!source) return undefined;
	if (!glued || !visioFormulaFunctions(source).some((item) => /^(_WALKGLUE|PAR)$/i.test(item)))
		fail(REFUSAL, 'A line of the master is placed by a formula that a drop cannot follow.');
	return 'Inh';
}

/**
 * A master with several top-level shapes has no shape of its own to instance. Visio drops it as a
 * group that names the master: the group is as large as the shapes together, and each shape
 * becomes a sub-shape whose pin and size follow the group's (`Sheet.N!Width*0.25`). Recorded with
 * `scripts/office/visio/record-visio-group-instance.ps1` (multiroot.vsdx). A turned shape is
 * measured by its turned box and sized by both sides of the group, as Visio saves a group it
 * makes of one (`__fixtures__/group-nested-rotated.vsdx`). A line takes its ends as fractions of
 * the group; one glued to shapes of the master keeps its glue, as Visio's groups do
 * (`__fixtures__/group-internal-connector.xml`). `glued` holds the IDs of those lines.
 */
export function masterGroupLayout(
	roots: readonly Element[],
	groupId: string,
	glued: ReadonlySet<string>,
): MasterGroupLayout {
	const boxes = roots.map(box);
	const left = Math.min(...boxes.map((item) => item.left)),
		bottom = Math.min(...boxes.map((item) => item.bottom));
	const width = Math.max(...boxes.map((item) => item.right)) - left,
		height = Math.max(...boxes.map((item) => item.top)) - bottom;
	if (!(width > 0) || !(height > 0) || !Number.isFinite(width + height))
		fail(REFUSAL, 'The shapes of the master have no usable bounds.');
	const across = (value: number) => groupFraction(groupId, 'Width', value / width),
		up = (value: number) => groupFraction(groupId, 'Height', value / height);
	const place = (name: string, value: number): MasterGroupCell => {
		const local = value - (name.endsWith('X') ? left : bottom);
		return { name, value: local, formula: name.endsWith('X') ? across(local) : up(local) };
	};
	return {
		width,
		height,
		parts: boxes.map((item) => {
			const { shape } = item;
			if (item.line) {
				const isGlued = glued.has(attribute(shape, 'ID') ?? '');
				const ends = ENDS.map((name) => {
					const cell = place(name, number(shape, name));
					return { ...cell, formula: endFormula(shape, name, isGlued) ?? cell.formula };
				});
				// The pin follows the ends in the master; only its cached place moves.
				const pins = ['PinX', 'PinY'].map((name) => {
					const cell = place(name, number(shape, name));
					return attribute(cellOf(shape, name), 'F') ? { ...cell, formula: 'Inh' } : cell;
				});
				return { shape, cells: [...pins, ...ends] };
			}
			const angle = number(shape, 'Angle', 0);
			const cos = Math.cos(angle) ** 2,
				sin = Math.sin(angle) ** 2;
			const sized = (size: number, x: number, y: number) =>
				[...(x > 1e-12 ? [across(size * x)] : []), ...(y > 1e-12 ? [up(size * y)] : [])].join('+');
			return {
				shape,
				cells: [
					place('PinX', number(shape, 'PinX')),
					place('PinY', number(shape, 'PinY')),
					{ name: 'Width', value: item.width, formula: sized(item.width, cos, sin) },
					{ name: 'Height', value: item.height, formula: sized(item.height, sin, cos) },
				],
			};
		}),
	};
}

/**
 * The master's own connections, for the shapes of one instance: the page lists them with the
 * sheets the instance gave the master's shapes. `ids` maps a master shape's ID to its sheet.
 */
export function instanceConnections(
	contents: Element,
	page: Element,
	ids: ReadonlyMap<string, string>,
): void {
	const rows = children(contents, 'Connects').flatMap((item) => children(item, 'Connect'));
	const doc = page.ownerDocument!;
	let container = children(page, 'Connects')[0];
	for (const row of rows) {
		const from = ids.get(attribute(row, 'FromSheet') ?? ''),
			to = ids.get(attribute(row, 'ToSheet') ?? '');
		if (!from || !to) continue;
		if (!container) {
			container = doc.createElementNS(page.namespaceURI, 'Connects');
			page.appendChild(container);
		}
		const copy = doc.importNode(row, true) as Element;
		copy.setAttribute('FromSheet', from);
		copy.setAttribute('ToSheet', to);
		container.appendChild(copy);
	}
}

/** The lines of a master whose recorded connections all join shapes of that master. */
export function gluedMasterLines(contents: Element): Set<string> {
	const ids = new Set(
		Array.from(contents.getElementsByTagNameNS(contents.namespaceURI, 'Shape'), (shape) =>
			attribute(shape, 'ID'),
		),
	);
	const result = new Set<string>();
	for (const row of children(contents, 'Connects').flatMap((item) => children(item, 'Connect'))) {
		const from = attribute(row, 'FromSheet');
		if (from && ids.has(from) && ids.has(attribute(row, 'ToSheet'))) result.add(from);
	}
	return result;
}

/** A fraction of the group's size, as Visio writes it: `Sheet.4!Width*0.8125`. */
export function groupFraction(groupId: string, cell: 'Width' | 'Height', ratio: number): string {
	return `Sheet.${groupId}!${cell}*${Number(ratio.toPrecision(15))}`;
}
