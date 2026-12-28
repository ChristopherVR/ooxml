import { assertNoCrossPageReaders, storedSheetsOf } from './edit-instance-checks';
import { attribute, children } from './sheet';
import { fail } from './package-common';
import {
	cells,
	numeric,
	editableCell,
	protectedShape,
	resizeGeometry,
	guardedCell,
} from './edit-geometry-admission';
import { assertResolvedLayerMember } from './edit-style-admission';
import {
	groupMemberInstance,
	instanceNumber,
	planInstanceMember,
} from './edit-group-resize-instances';
import { effectiveFormula } from './edit-instance-sheet';
import { proveLocalShapeTree, assertFollowedGlueTree, groupConnector } from './edit-group-rotation';
import { pagePoint, shapeChain, worldFrame } from './edit-connector-world';
import { rerouteConnector } from './edit-connector-reroute';
import { analyzeVisioFormula, visioFormulaCachedValue, type VisioFormulaValue } from './formula';
import { executableCellFormula } from './cell-formula';
import { key, sameMeasure } from './edit-recalculate-index';
import { assertCanonicalResizeCells, type VisioResizeWrite } from './edit-resize-plan';
import type { VisioGeometryEdit } from './edit-commands';

type Resize = Extract<VisioGeometryEdit, { type: 'resize-shape' }>;
type Evaluate = (id: string) => VisioFormulaValue;
export interface LocalGroupResize {
	group: Element;
	members: Element[];
	shapes: ReadonlySet<Element>;
	groups: ReadonlySet<Element>;
}

/** Coarse source proof only. Formula caches, dimensions and locks are checked by the plan. */
export function localGroupResize(
	root: Element,
	id: string,
	document: Element,
	check: () => void,
): LocalGroupResize | undefined {
	const candidates = children(children(root, 'Shapes')[0], 'Shape').filter(
		(shape) => attribute(shape, 'ID') === id,
	);
	if (candidates.length !== 1 || attribute(candidates[0], 'Type') !== 'Group') return undefined;
	const group = candidates[0]!;
	const members: Element[] = [],
		nested = new Set<Element>([group]);
	const pending = [group];
	while (pending.length) {
		check();
		const parent = pending.pop()!;
		const direct = children(children(parent, 'Shapes')[0], 'Shape');
		if (!direct.length || members.length + direct.length > 500 || nested.size > 64)
			fail('UNSUPPORTED_GEOMETRY_EDIT', 'Group resizing requires a bounded local group tree.');
		for (const shape of direct) {
			members.push(shape);
			const type = attribute(shape, 'Type');
			// The sub-shapes of a stencil member are its master's and follow it by formula.
			if (groupMemberInstance(shape)) continue;
			if (type === 'Group') {
				nested.add(shape);
				pending.push(shape);
			} else if (type !== 'Shape' || children(shape, 'Shapes').length)
				fail('UNSUPPORTED_GEOMETRY_EDIT', 'Group resizing requires groups and 2D shapes.');
		}
	}
	if (
		[group, ...members].some(
			(shape) =>
				(shape.hasAttribute('Master') && !groupMemberInstance(shape) && !groupConnector(shape)) ||
				shape.hasAttribute('MasterShape'),
		)
	)
		fail('UNSUPPORTED_GEOMETRY_EDIT', 'Group resizing requires a local group of 2D shapes.');
	const ids = proveLocalShapeTree(group, check);
	assertFollowedGlueTree(
		root,
		ids,
		group,
		'Group resizing cannot update glued members or group connections.',
	);
	const shapes = new Set([group, ...members]);
	for (const shape of shapes) {
		check();
		// A connector is routed between the resized members, not scaled as a 2D rectangle;
		// free ends scale proportionally with their parent group (measured in Visio 16.0).
		if (groupConnector(shape)) continue;
		assertCanonicalResizeCells(shape);
		// A stencil member's locks come from its master and are read where it is planned.
		if (!groupMemberInstance(shape)) protectedShape(shape, document);
		// Layer locks are checked by the caller (edit.ts), which reads the page's layers.
		assertResolvedLayerMember(shape, document);
		// Text-measured sizes are refreshed after a transaction, outside this resize proof.
		for (const node of Array.from(shape.childNodes).filter(
			(node): node is Element => node.nodeType === 1 && (node as Element).localName !== 'Shapes',
		)) {
			for (const cell of [node, ...Array.from(node.getElementsByTagName('*'))]) {
				const formula = executableCellFormula(attribute(cell, 'F'));
				// The size or pin of the group itself may redirect its value (`edit-formula-writer.ts`).
				const redirects = shape === group && node === cell;
				if (
					formula &&
					analyzeVisioFormula(formula).unsupportedFunctions.some(
						(name) => !redirects || !name.startsWith('SETATREF'),
					)
				)
					fail(
						'EDIT_UNSUPPORTED_FORMULA',
						'Group resize cannot refresh unsupported or text-measured formulas.',
					);
			}
		}
	}
	return { group, members, shapes, groups: nested };
}

/** Member scaling is saved as ordinary ShapeSheet dependencies on its parent. Existing guarded
 * formulas remain intact and must evaluate to the requested pose. ResizeMode 0 inherits the
 * group's mode; a top-level default group scales. Mode 1 keeps member size, mode 2 scales it.
 * https://learn.microsoft.com/en-us/office/client-developer/visio/resizemode-cell-shape-transform-section
 */
export function planGroupResize(
	scope: LocalGroupResize,
	roots: ReadonlyMap<string, Element>,
	edit: Resize,
	source: Evaluate,
	check: () => void,
) {
	const writes: VisioResizeWrite[] = [];
	const commits: (() => void)[] = [];
	const root = roots.get(edit.pageId)!;
	const expected = new Map<string, number>();
	const read = (shape: Element, name: string, fallback?: number) => {
		const inst = groupMemberInstance(shape);
		if (inst) return instanceNumber(inst, name, fallback);
		const local = cells(shape);
		return local.has(name) || ['LocPinX', 'LocPinY'].includes(name)
			? source(key({ pageId: edit.pageId, shapeId: attribute(shape, 'ID')!, cell: name })).value
			: numeric(local.get(name), fallback);
	};
	const mode = (shape: Element, fallback: number) => {
		const inst = groupMemberInstance(shape);
		if (inst) {
			const item = inst.sheet.byName.get('resizemode');
			if (!item) return fallback;
			const formula = effectiveFormula(item);
			if (formula && analyzeVisioFormula(formula).references.length)
				fail('UNSUPPORTED_GEOMETRY_EDIT', 'Group resize needs a constant ResizeMode.');
			const value = instanceNumber(inst, 'ResizeMode');
			if (![0, 1, 2].includes(value))
				fail('UNSUPPORTED_GEOMETRY_EDIT', 'Unsupported group ResizeMode.');
			return value || fallback;
		}
		const cell = cells(shape).get('ResizeMode');
		if (!cell) return fallback;
		const formula = executableCellFormula(attribute(cell, 'F'));
		if (
			attribute(cell, 'F') === 'Inh' ||
			(formula && analyzeVisioFormula(formula).references.length) ||
			visioFormulaCachedValue('0', attribute(cell, 'U')).unit !== 'scalar'
		)
			fail('UNSUPPORTED_GEOMETRY_EDIT', 'Group resize needs a constant local ResizeMode.');
		const value = read(shape, 'ResizeMode');
		if (![0, 1, 2].includes(value))
			fail('UNSUPPORTED_GEOMETRY_EDIT', 'Unsupported group ResizeMode.');
		return value || fallback;
	};
	/** Scale the direct members of `parent` for its resize to (newW, newH), then recurse into
	 * nested groups with their own resulting size. */
	const plan = (parent: Element, newW: number, newH: number, parentMode: number): void => {
		const parentId = attribute(parent, 'ID')!;
		const width = read(parent, 'Width'),
			height = read(parent, 'Height');
		const sx = newW / width,
			sy = newH / height;
		for (const shape of children(children(parent, 'Shapes')[0], 'Shape')) {
			check();
			const line = groupConnector(shape);
			if (line) {
				// Scale free ends proportionally with the parent group (Visio 16.0: Sheet.N!Width*frac).
				if (!line.ends.begin || !line.ends.end) {
					const local = cells(shape);
					const localFree: Partial<Record<'begin' | 'end', { x: number; y: number }>> = {};
					for (const [end, xCell, yCell, lock] of [
						['begin', 'BeginX', 'BeginY', 'LockBegin'],
						['end', 'EndX', 'EndY', 'LockEnd'],
					] as const) {
						if (line.ends[end]) continue;
						const oldX = read(shape, xCell),
							oldY = read(shape, yCell);
						const nextX = oldX * sx,
							nextY = oldY * sy;
						if (
							!Number.isFinite(nextX) ||
							!Number.isFinite(nextY) ||
							Math.abs(nextX) > 1e6 ||
							Math.abs(nextY) > 1e6
						)
							fail('UNSUPPORTED_GEOMETRY_EDIT', 'Resized group member exceeds coordinate limits.');
						if (
							(!sameMeasure(nextX, oldX) || !sameMeasure(nextY, oldY)) &&
							numeric(local.get(lock), 0) !== 0
						)
							fail('EDIT_PROTECTED_CELL', `A group member ${lock} prevents resizing.`);
						localFree[end] = { x: nextX, y: nextY };
					}
					commits.push(() => {
						const parents = shapeChain(root, attribute(shape, 'ID')!)!.slice(0, -1);
						const frame = worldFrame(parents).transform;
						const free: Partial<Record<'begin' | 'end', { x: number; y: number }>> = {};
						if (localFree.begin) free.begin = pagePoint(frame, localFree.begin);
						if (localFree.end) free.end = pagePoint(frame, localFree.end);
						rerouteConnector(roots, edit.pageId, line, check, { free });
					});
				}
				continue;
			}
			const inst = groupMemberInstance(shape);
			const id = attribute(shape, 'ID')!,
				local = cells(shape),
				pose: { name: string; value: number; formula: string }[] = [],
				scaling = mode(shape, parentMode) === 2;
			const childW = read(shape, 'Width'),
				childH = read(shape, 'Height');
			// Visio scales a rotated member's local size by the squared direction cosines of its
			// axes (verified against Visio 16): W' = W(cos^2 sx + sin^2 sy), H' = H(sin^2 sx + cos^2 sy).
			const angle = read(shape, 'Angle', 0);
			const c2 = Math.cos(angle) ** 2,
				s2 = Math.sin(angle) ** 2;
			const sizeX = scaling ? c2 * sx + s2 * sy : 1,
				sizeY = scaling ? s2 * sx + c2 * sy : 1;
			const lockAspect = inst
				? instanceNumber(inst, 'LockAspect', 0)
				: numeric(local.get('LockAspect'), 0);
			if (lockAspect !== 0 && !sameMeasure(sizeX, sizeY))
				fail('EDIT_PROTECTED_CELL', 'A group member LockAspect prevents resizing.');
			const isGroup = attribute(shape, 'Type') === 'Group';
			if (
				!inst &&
				scaling &&
				(!sameMeasure(sx, 1) || !sameMeasure(sy, 1)) &&
				(!isGroup || children(shape, 'Section').some((item) => attribute(item, 'N') === 'Geometry'))
			)
				resizeGeometry(
					shape,
					roots,
					{ ...edit, shapeId: id },
					check,
					new Set(),
					new Set(),
					scope.shapes,
				);
			const ref = `Sheet.${parentId}!`;
			const sized = (own: 'Width' | 'Height', size: number) => {
				const terms: string[] = [];
				const [fx, fy] = own === 'Width' ? [c2, s2] : [s2, c2];
				if (fx > 1e-12) terms.push(`${ref}Width*${(size * fx) / width}`);
				if (fy > 1e-12) terms.push(`${ref}Height*${(size * fy) / height}`);
				return terms.join('+');
			};
			for (const [name, factor, formula, lock] of [
				['PinX', sx, `${ref}Width*${read(shape, 'PinX') / width}`, 'LockMoveX'],
				['PinY', sy, `${ref}Height*${read(shape, 'PinY') / height}`, 'LockMoveY'],
				['Width', sizeX, sized('Width', childW), 'LockWidth'],
				['Height', sizeY, sized('Height', childH), 'LockHeight'],
				['LocPinX', sizeX, `Width*${read(shape, 'LocPinX') / childW}`, ''],
				['LocPinY', sizeY, `Height*${read(shape, 'LocPinY') / childH}`, ''],
			] as const) {
				const old = read(shape, name),
					value = old * factor;
				if (
					!Number.isFinite(value) ||
					Math.abs(value) > 1e6 ||
					(['Width', 'Height'].includes(name) && value <= 0)
				)
					fail('UNSUPPORTED_GEOMETRY_EDIT', 'Resized group member exceeds coordinate limits.');
				if (!inst) expected.set(key({ pageId: edit.pageId, shapeId: id, cell: name }), value);
				if (sameMeasure(value, old)) continue;
				if (lock && (inst ? instanceNumber(inst, lock, 0) : numeric(local.get(lock), 0)) !== 0)
					fail('EDIT_PROTECTED_CELL', `A group member ${lock} prevents resizing.`);
				if (inst) {
					pose.push({ name, value, formula });
					continue;
				}
				const node = local.get(name);
				const existing = executableCellFormula(attribute(node, 'F'));
				// Preserve authored relationships. The final projection must prove that they already
				// follow the requested member pose; otherwise refuse instead of severing a dependency.
				if (guardedCell(node) || (existing && analyzeVisioFormula(existing).references.length))
					continue;
				// What is left names no cell.
				editableCell(node);
				writes.push({ shape, name, value, formula });
			}
			if (inst && pose.length)
				commits.push(
					planInstanceMember(
						root,
						shape,
						inst,
						{ cells: pose, width: childW, height: childH },
						check,
						storedSheetsOf(roots, edit.pageId),
						(changed) => assertNoCrossPageReaders(roots, edit.pageId, changed, check),
					),
				);
			for (const name of ['Angle', 'FlipX', 'FlipY'])
				if (!inst)
					expected.set(key({ pageId: edit.pageId, shapeId: id, cell: name }), read(shape, name, 0));
			if (isGroup && !inst)
				plan(shape, childW * sizeX, childH * sizeY, scaling ? mode(shape, 2) : 1);
		}
	};
	plan(scope.group, edit.width, edit.height, mode(scope.group, 2));
	return { writes, expected, commits };
}
