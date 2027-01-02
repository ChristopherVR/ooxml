import { executableCellFormula } from './cell-formula';
import { PAGE_ID } from './edit-follow-lookups';
import {
	addChanged,
	followPage,
	PAGE_SHEET,
	refuse,
	type ChangedCells,
	type Unit,
} from './edit-follow-page';
import { settleAffected } from './edit-follow-settle';
import { canonicalCell } from './edit-formatting-lookups';
import {
	assertNoCrossPageReaders,
	assertNoPageDependents,
	inchTagged,
	storedSheetsOf,
} from './edit-instance-checks';
import { internalConnectors } from './edit-instance-connectors';
import { followConnectors } from './edit-instance-geometry';
import {
	cacheText,
	recalculateInstanceCaches,
	type InstanceCacheWrite,
} from './edit-instance-recalculate';
import type { InstanceScope } from './edit-instance-scope';
import {
	effectiveFormula,
	effectiveNode,
	rowKey,
	writeInstanceCell,
	type InstanceCell,
	type InstanceSheet,
} from './edit-instance-sheet';
import type { MasterTemplate } from './edit-text-instance';
import { visioFormulaCachedValue } from './formula';
import { savedPlainValue, type VisioPlainValue } from './formula-plain';
import { attribute } from './sheet';

// What follows an edit by formula on the page it was made on, whatever shape it is on: a part of a
// stencil shape that copies another part's fill, a lane that takes the line weight of its chart, a
// shape placed beside another one. Each shape is worked out with the cells it reads on the others,
// until nothing changes. Recorded from Visio 16 in `__fixtures__/followed-formulas-native.json`
// (`scripts/office/visio/record-visio-followed-formulas.ps1`).

/** How often one shape may be worked out again. */
const MAX_VISITS = 8;
const TRANSFORM =
	/^(pin[xy]|width|height|locpin[xy]|angle|flip[xy]|begin[xy]|end[xy]|connections\.[xy]\d+|geometry.*)$/;
const PLACE = /^(pin[xy]|width|height|locpin[xy]|angle|flip[xy]|begin[xy]|end[xy])$/;

/** The cell of `sheet` an edit calls `name` (`LineWeight`, `user.target`, `character.0.size`). */
function cellNamed(sheet: InstanceSheet, name: string): InstanceCell | undefined {
	const [section, row, cell] = name.split('.');
	return (
		sheet.byName.get(name) ??
		sheet.cells.find(
			(item) =>
				item.names.some((own) => canonicalCell(own) === name) ||
				(!!cell &&
					item.section?.name.toLowerCase() === section &&
					!!item.row &&
					rowKey(item.row).toLowerCase() === row &&
					item.name.toLowerCase() === cell),
		)
	);
}

/**
 * Works out every cell of the page that follows `edited`, whose values are already in the drawing,
 * and writes them as Visio saves them. Refuses what it cannot work out. Returns the changed pages.
 */
export async function recalculateFollowers(
	roots: ReadonlyMap<string, Element>,
	pageId: string,
	edited: ChangedCells,
	template: MasterTemplate,
	check: () => void,
	options: {
		/** Cells that measure the text of the shape keep their value: they are measured afterwards. */
		keepTextSize?: boolean;
		/**
		 * The shape the edit changed, when it and the ordinary shapes that read it are worked out
		 * already and `edited` holds all that changed: only what reads another shape is left.
		 */
		settledShape?: string;
	} = {},
): Promise<ReadonlySet<string>> {
	const { settledShape } = options;
	const root = roots.get(pageId)!;
	const { tops, load, parse, sheetOf, pageSheet, readersOf, readBy } = await followPage(
		roots,
		pageId,
		edited,
		template,
		check,
	);
	const all: ChangedCells = new Map();
	for (const [id, names] of edited) addChanged(all, id, names);
	const recalculate = async (unit: Unit): Promise<ChangedCells> => {
		if (++unit.visits > MAX_VISITS)
			refuse('The shapes that follow this edit depend on each other in a circle.');
		const { scope } = unit;
		for (const shapeId of readBy(unit)) await load(shapeId);
		const resolve: InstanceScope['resolve'] = (from, name, shapeId, local) => {
			if (shapeId === PAGE_SHEET) return pageSheet?.byName.get(name.toLowerCase());
			if (shapeId === undefined || (!local && !shapeId.startsWith(PAGE_ID)))
				return scope.resolve(from, name, shapeId, local);
			return sheetOf(shapeId)?.byName.get(name.toLowerCase());
		};
		const view: InstanceScope = {
			...scope,
			resolve,
			follow: {
				parse: (cell, source) => parse(source, scope.owner(cell).instance),
				settle: (affected, seeds, formula) =>
					settleAffected(
						affected,
						seeds,
						formula,
						(from, { cell, shapeId }, local) => resolve(from, cell, shapeId, local),
						check,
					),
			},
		};
		// A cell the edit itself wrote, or one that changed on another shape, holds its value already.
		const numbers = new Map<InstanceCell, number>();
		const plains = new Map<InstanceCell, VisioPlainValue>();
		for (const [id, names] of all) {
			const own = tops.get(id) === unit.top;
			const sheet = sheetOf(id);
			for (const name of (own ? edited.get(id) : names) ?? []) {
				const cell = sheet && cellNamed(sheet, name);
				const node = cell && effectiveNode(cell);
				if (!cell || !node) continue;
				// It may have read a shape that had yet to follow.
				if (own && settledShape !== undefined && effectiveFormula(cell)) continue;
				const plain = savedPlainValue(node);
				if (plain) plains.set(cell, plain);
				else numbers.set(cell, cachedNumber(node));
			}
		}
		const { writes } = recalculateInstanceCaches(
			view,
			numbers,
			check,
			undefined,
			undefined,
			options.keepTextSize,
			plains,
		);
		const changed: ChangedCells = new Map();
		for (const write of writes) {
			check();
			writeFollower(write);
			addChanged(changed, attribute(write.sheet.instance, 'ID') ?? '', write.cell.names);
		}
		return changed;
	};

	const moved = new Set<Unit>();
	const queue: Unit[] = [];
	const enqueue = async (changed: ChangedCells) => {
		for (const source of readersOf(changed)) {
			const unit = (await load(source.unit))!;
			if (!unit.scope.sheets.some(({ instance }) => instance === source.shape))
				refuse('A shape inside a group follows this cell; it cannot be recalculated.');
			if (!queue.includes(unit)) queue.push(unit);
		}
	};
	if (settledShape === undefined)
		for (const id of edited.keys()) {
			const unit = (await load(id))!;
			if (!queue.includes(unit)) queue.push(unit);
		}
	await enqueue(edited);
	for (let unit = queue.shift(); unit; unit = queue.shift()) {
		if (unit.id === settledShape) refuse('The shapes that follow this edit place the edited one.');
		const changed = await recalculate(unit);
		const place = changed.get(unit.id);
		if (place && [...place].some((name) => TRANSFORM.test(name))) moved.add(unit);
		if (place && [...place].some((name) => PLACE.test(name))) assertPlaced(unit);
		for (const [id, names] of changed) addChanged(all, id, names);
		await enqueue(changed);
	}
	const stored = storedSheetsOf(roots, pageId);
	for (const sheet of stored) assertNoPageDependents(sheet, root, all, check);
	assertNoCrossPageReaders(roots, pageId, all, check);
	const pages = new Set([pageId]);
	for (const { id, scope } of moved) {
		const internal = internalConnectors(root, scope).ids;
		for (const page of followConnectors(roots, pageId, id, check, internal)) pages.add(page);
	}
	return pages;
}

/** A connector, a container or a shape in one is laid out by rules that no formula of it tells. */
function assertPlaced({ scope }: Unit): void {
	const cell = (name: string) => {
		const own = scope.root.byName.get(name);
		return own && effectiveNode(own);
	};
	if (Number(attribute(cell('oned'), 'V') ?? 0) !== 0 || cell('beginx') || cell('endx'))
		refuse('A connector follows this shape by a formula; it cannot be laid out again here.');
	if (attribute(cell('relationships'), 'F') || attribute(cell('user.msvstructuretype'), 'V'))
		refuse('A container or a shape in one follows this shape; it cannot be laid out again here.');
}

/** `NaN` for a value that cannot be read: whatever follows it is refused. */
function cachedNumber(node: Element): number {
	if (node.hasAttribute('E')) return NaN;
	try {
		return visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U')).value;
	} catch {
		return NaN;
	}
}

/** As Visio: a formula of the page stays with its new value, an inherited one gets a refreshed cache. */
function writeFollower(write: InstanceCacheWrite): void {
	const own = write.cell.local;
	if (own && executableCellFormula(attribute(own, 'F'))) {
		own.setAttribute('V', cacheText(write));
		own.removeAttribute('E');
		return;
	}
	const { cell } = write;
	const unit =
		cell.name === 'LineWeight' && !cell.section
			? 'PT'
			: inchTagged(write)
				? 'IN'
				: cell.section?.name === 'User' && write.plain?.startsWith('#')
					? 'COLOR'
					: undefined;
	writeInstanceCell(write.sheet, write.cell, cacheText(write), {
		formula: 'Inh',
		...(unit ? { unit } : {}),
	});
}
