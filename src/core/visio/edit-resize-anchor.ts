import type { VisioGeometryEdit } from './edit-commands';
import {
	admitted,
	cells,
	numeric,
	protectedShape,
	resizeGeometry,
	editableCell,
	guardedCell,
	replaceableCell,
	setCell,
	isLineSheet,
} from './edit-geometry-admission';
import { dependentCells, indexReachedCells, recalculateVisioCells } from './edit-recalculate';
import { referenceKey } from './edit-recalculate-context';
import {
	key,
	sameMeasure as close,
	type VisioRecalculationOptions,
} from './edit-recalculate-index';
import { createVisioCellEvaluator } from './edit-recalculate-values';
import { visioFormulaCachedValue } from './formula';
import { transform } from './geometry';
import { attribute, children, VISIO_NS, VISIO_LEGACY_NS } from './sheet';
import { visioAnchoredResizeGeometry } from './resize-anchor';
import { fail, type VisioPackageError } from './package-common';
import { localGroupResize, planGroupResize } from './edit-group-resize';
import type { VisioFormulaWriter } from './edit-formula-writer';
import { assertCanonicalResizeCells, type VisioResizeWrite as Write } from './edit-resize-plan';

type Resize = Extract<VisioGeometryEdit, { type: 'resize-shape' }>;
/**
 * A resize by a handle: the anchor point stays, so the pin moves. The saved drawing is read and
 * checked here; the cells that follow are computed and saved by the same recalculation as any other
 * geometry edit. A refusal puts back what was written.
 */
export function resizeVisioShapeAtAnchor(
	roots: ReadonlyMap<string, Element>,
	document: Element,
	edit: Resize,
	check: () => void,
	glueShapes: ReadonlySet<Element> = new Set(),
	diagnostics?: { code: string; message: string }[],
	/** Writes into formulas that take a new value; `asked` is the edit before their limits. */
	writer?: VisioFormulaWriter & { asked: Resize },
	/** Left for the caller: what a stencil shape takes from this one by formula. */
	followers?: ReadonlySet<Element>,
): readonly string[] {
	const asked = writer?.asked ?? edit;
	check();
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	const group = localGroupResize(root, edit.shapeId, document, check);
	const shape = admitted(root, edit.shapeId, new Set(), new Map(), undefined, group?.groups);
	const local = cells(shape);
	assertCanonicalResizeCells(shape);
	if (!edit.anchor || isLineSheet(cells(shape)) || edit.height <= 0)
		fail('UNSUPPORTED_GEOMETRY_EDIT', 'Anchored resizing requires an ordinary local 2D shape.');
	if (
		!group &&
		Array.from(shape.getElementsByTagName('*')).some(
			(node) =>
				node.localName === 'Shape' && [VISIO_NS, VISIO_LEGACY_NS].includes(node.namespaceURI ?? ''),
		)
	)
		fail('UNSUPPORTED_GEOMETRY_EDIT', 'Nested shape identities cannot be resized as a local leaf.');
	const resizeLocks = { width: false, height: false, aspect: false };
	protectedShape(shape, document, new Set(), [], false, resizeLocks);
	// Layer membership does not touch geometry; edit.ts refuses a shape on a locked layer.
	for (const container of children(root, 'Connects'))
		for (const connection of children(container, 'Connect'))
			if (
				!glueShapes.has(shape) &&
				['FromSheet', 'ToSheet'].some((name) => attribute(connection, name) === edit.shapeId)
			)
				fail('UNSUPPORTED_GEOMETRY_EDIT', 'Glued shapes require routing outside this subset.');
	const own = (cell: string) => ({ pageId: edit.pageId, shapeId: edit.shapeId, cell });
	const id = (cell: string) => key(own(cell));
	const options: VisioRecalculationOptions = {
		check,
		glueShapes,
		followers,
		...(diagnostics ? { diagnostics } : {}),
		...(group ? { groupResizeShapes: group.shapes } : {}),
	};
	const { cells: graph, context } = indexReachedCells(roots, [own('Width')], options);
	// The saved drawing: nothing is affected yet, so no cell is reported.
	const source = createVisioCellEvaluator(
		graph,
		{ check, follow: true, affected: new Set() },
		true,
	);
	// A size or pin whose formula reads what is not there counts as the value it was saved and
	// drawn with: where the edit changes it, the formula goes.
	for (const cellId of ['Width', 'Height', 'PinX', 'PinY'].map(id)) {
		const item = graph.get(cellId);
		if (!item?.formula) continue;
		try {
			source(cellId);
		} catch (error) {
			if (!/^EDIT_UNSUPPORTED_[DF]/.test((error as VisioPackageError).code)) throw error;
			const saved = { ...item, unsafe: false };
			delete saved.formula;
			graph.replace(cellId, saved);
		}
	}
	const read = (name: string, fallback?: number): number =>
		graph.has(id(name)) ? source(id(name)).value : numeric(local.get(name), fallback);
	const width = read('Width'),
		height = read('Height');
	const pinX = read('PinX', width / 2),
		pinY = read('PinY', height / 2);
	const locX = read('LocPinX', width / 2),
		locY = read('LocPinY', height / 2);
	const angle = read('Angle', 0),
		flipX = read('FlipX', 0),
		flipY = read('FlipY', 0);
	for (const name of ['Angle', 'FlipX', 'FlipY']) {
		const unit = attribute(local.get(name), 'U');
		if (unit && visioFormulaCachedValue('0', unit).unit !== (name === 'Angle' ? 'angle' : 'scalar'))
			fail('EDIT_FORMULA_UNIT', 'Rotation and flip cells require their declared dimensions.');
	}
	if (![0, 1].includes(flipX) || ![0, 1].includes(flipY))
		fail('EDIT_FORMULA_UNIT', 'Flip cells must be scalar booleans.');
	if (width === asked.width && height === asked.height) return [];
	if (
		!group ||
		children(shape, 'Section').some((section) => attribute(section, 'N') === 'Geometry')
	)
		resizeGeometry(shape, roots, edit, check, new Set(), glueShapes, group?.shapes);
	if (resizeLocks.aspect && !close(edit.width / width, edit.height / height))
		fail('EDIT_PROTECTED_CELL', 'LockAspect prevents changing the aspect ratio.');
	const { anchor } = edit;
	const current = {
		width,
		height,
		pinX,
		pinY,
		transform: transform(pinX, pinY, locX, locY, angle, flipX === 1, flipY === 1),
	};
	const kept = visioAnchoredResizeGeometry(current, edit, anchor);
	// A corner puts the pin where the size it was given would, whatever a limit leaves of that size, so
	// the opposite corner moves; a side goes by the size it gets (`edit-limits-native.json`).
	const corner = anchor.x !== 0.5 && anchor.y !== 0.5;
	const placed = corner ? visioAnchoredResizeGeometry(current, asked, anchor) : kept;
	const geometry = kept && placed && { ...kept, pinX: placed.pinX, pinY: placed.pinY };
	if (
		!geometry ||
		[geometry.pinX, geometry.pinY, geometry.locPinX, geometry.locPinY].some(
			(value) => Math.abs(value) > 1e6,
		)
	)
		fail('UNSUPPORTED_GEOMETRY_EDIT', 'Anchored geometry exceeds coordinate limits.');
	// Visio lets a pin whose limits the new place passes stop at them, so the anchor moves.
	const pins = {
		x: writer ? writer.settled('PinX', geometry.pinX) : geometry.pinX,
		y: writer ? writer.settled('PinY', geometry.pinY) : geometry.pinY,
	};
	const writes: Write[] = [];
	const unlocked = (name: string) => {
		if (numeric(local.get(name), 0) !== 0)
			fail('EDIT_PROTECTED_CELL', `${name} prevents this operation.`);
	};
	const replace = (name: string, value: number, given = value) => {
		const planned = writer?.plan(name, given);
		if (!planned) replaceableCell(local.get(name));
		writes.push({ name, value, planned });
	};
	for (const [name, value, old, locked, given] of [
		['Width', edit.width, width, resizeLocks.width, asked.width],
		['Height', edit.height, height, resizeLocks.height, asked.height],
	] as const)
		if (value !== old || given !== value) {
			if (locked) fail('EDIT_PROTECTED_CELL', `Lock${name} prevents this operation.`);
			replace(name, value, given);
		}
	const changedDimensions = writes.flatMap(
		(write) => write.planned?.cells.map(key) ?? id(write.name),
	);
	const follows = dependentCells(graph, changedDimensions, options);
	for (const [name, value, held, old] of [
		['PinX', geometry.pinX, pins.x, pinX],
		['PinY', geometry.pinY, pins.y, pinY],
	] as const)
		// A pin that follows the size is held by its value. One that may read more than it names stays,
		// and the recalculation refuses when it cannot prove that it still holds.
		if (
			!local.has(name) ||
			!close(value, old) ||
			(follows.has(id(name)) &&
				!graph.get(id(name))?.opaque &&
				!graph.get(id(name))?.keepCache &&
				!guardedCell(local.get(name)))
		) {
			if (!close(value, old)) unlocked(name === 'PinX' ? 'LockMoveX' : 'LockMoveY');
			replace(name, close(held, old) ? old : held, value);
		}
	for (const [name, dimension, old, oldDimension, next] of [
		['LocPinX', 'Width', locX, width, geometry.locPinX],
		['LocPinY', 'Height', locY, height, geometry.locPinY],
	] as const) {
		if ((dimension === 'Width' ? edit.width : edit.height) === oldDimension) continue;
		// A guarded local pin stays, and must scale with the size on its own.
		if (guardedCell(local.get(name))) continue;
		editableCell(local.get(name), (reference) =>
			source(referenceKey(reference, own(name), context)),
		);
		writes.push({ name, value: next, formula: `${dimension}*${old / oldDimension}` });
	}
	const members = group && planGroupResize(group, roots, edit, source, check);
	writes.push(...(members?.writes ?? []));
	const changed = writes.flatMap(
		(write) =>
			write.planned?.cells ?? [
				{ ...own(write.name), shapeId: attribute(write.shape ?? shape, 'ID')! },
			],
	);
	// What follows from the edit must agree with its formula first: a stale drawing is not resized.
	for (const cellId of dependentCells(graph, changed.map(key), options)) {
		const item = graph.get(cellId);
		if (item && !item.keepCache) source(cellId);
	}
	const undo: (() => void)[] = [];
	for (const { shape: owner = shape, name, value, formula, planned } of writes) {
		if (planned) {
			undo.push(planned.apply());
			continue;
		}
		const before = cells(owner).get(name)?.cloneNode(true);
		setCell(owner, name, value, formula);
		const written = cells(owner).get(name)!;
		undo.push(() => {
			if (before) owner.replaceChild(before, written);
			else owner.removeChild(written);
		});
	}
	let pages: readonly string[];
	try {
		pages = recalculateVisioCells(roots, changed, {
			...options,
			retainFields: true,
			expected: new Map([
				...Object.entries({
					Width: edit.width,
					Height: edit.height,
					PinX: pins.x,
					PinY: pins.y,
					LocPinX: geometry.locPinX,
					LocPinY: geometry.locPinY,
					Angle: angle,
					FlipX: flipX,
					FlipY: flipY,
				}).map(([name, value]) => [id(name), value] as const),
				...(members?.expected ?? []),
			]),
		});
	} catch (error) {
		for (const restore of undo.reverse()) restore();
		throw error;
	}
	for (const commit of members?.commits ?? []) commit();
	return [...new Set([edit.pageId, ...pages])];
}
