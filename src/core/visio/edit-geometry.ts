import { proveLocalGroupRotation, groupConnector } from './edit-group-rotation';
import { resizeVisioShapeAtAnchor } from './edit-resize-anchor';
import { key } from './edit-recalculate-index';
import { executableCellFormula } from './cell-formula';
import { editableTransformCell } from './edit-transform-formula';
import { createRectangle, createEllipse, createLine } from './edit-shape-create';
import { createPath } from './edit-path-create';
import {
	glueNewConnector,
	glueParticipants,
	planConnector,
	proveConnector,
	releaseDeletedGlue,
	topShape,
	unglueConnector,
} from './edit-connector';
import {
	applyConnectorEdit,
	editRoutedConnector,
	isRoutedConnector,
	rerouteConnector,
	rerouteConnectors,
} from './edit-connector-reroute';
import { isVisioConnectorEdit } from './edit-connector-commands';
import { attribute, children } from './sheet';
import { fail } from './package-common';
import { visioFormulaCachedValue } from './formula';
import {
	assertVisioShapeUnreferenced,
	freezeVisioCells,
	recalculateVisioCells,
	type VisioCellKey,
} from './edit-recalculate';
import { geometryChangedCells, type VisioGeometryEdit } from './edit-commands';
import { emptyMasterMoveProof, type MasterMoveProof } from './edit-master-move';
import {
	moveLocalLine,
	moveLocalLineEndpoint,
	proveLocalLine,
	assertLineTranslation,
	sameLineCoordinate,
} from './edit-line-move';
import type { VisioFormulaWriter } from './edit-formula-writer';
import { settleDrawnLine } from './edit-line-settle';
import {
	numeric,
	guardedCell,
	replaceableCell,
	setCell,
	cells,
	isLineSheet,
	admitted,
	protectedShape,
	resizeGeometry,
	transformCells,
} from './edit-geometry-admission';

export function applyGeometryEdit(
	roots: ReadonlyMap<string, Element>,
	document: Element,
	edit: VisioGeometryEdit,
	check: () => void,
	masterMoveProof: MasterMoveProof = emptyMasterMoveProof(),
	diagnostics?: { code: string; message: string }[],
	/** Writes into the formulas of the shape that take a new value; without it they refuse. */
	writer?: VisioFormulaWriter,
): readonly string[] {
	const asked = edit;
	const masterMovePins = masterMoveProof.pins,
		masterDimensions = masterMoveProof.dimensions;
	check();
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	if (isVisioConnectorEdit(edit)) return applyConnectorEdit(roots, root, edit, check);
	const own = edit.type.startsWith('create-') ? undefined : topShape(root, edit.shapeId);
	if (own && edit.type !== 'delete-shape' && isRoutedConnector(own))
		return editRoutedConnector(roots, writer?.limited(edit).edit ?? edit, check);
	// Connectors glued to an edited 2D shape follow it; an edited connector is unglued first.
	const glue = edit.type.startsWith('create-')
		? { connectors: [] }
		: glueParticipants(
				root,
				edit.shapeId,
				edit.type === 'move-shape' || edit.type === 'resize-shape' || edit.type === 'rotate-shape',
			);
	const glueShapes = new Set<Element>(
		glue.connector
			? [glue.connector.shape]
			: glue.connectors.length
				? [glueTarget(root, edit.shapeId)]
				: [],
	);
	const limited = writer?.limited(edit, glueShapes);
	if (limited) edit = limited.edit;
	const reroute = (pages: readonly string[]): readonly string[] => {
		if (!pages.length) return pages;
		let movedSubtree: Set<string> | undefined;
		const inMovedGroup = (id: string | undefined): boolean => {
			if (!id) return false;
			if (!movedSubtree) {
				movedSubtree = new Set<string>();
				const pending = [topShape(root, edit.shapeId)];
				while (pending.length) {
					const node = pending.pop();
					if (!node) continue;
					const nodeId = attribute(node, 'ID');
					if (nodeId) movedSubtree.add(nodeId);
					for (const container of children(node, 'Shapes'))
						pending.push(...children(container, 'Shape'));
				}
			}
			return movedSubtree.has(id);
		};
		// A line in the group that is glued to nothing, or only to siblings on a move,
		// keeps its place in the group's frame.
		const followers = glue.connectors.filter(
			(connector) =>
				!groupConnector(connector.shape) ||
				((connector.ends.begin || connector.ends.end) &&
					(edit.type !== 'move-shape' ||
						!inMovedGroup(attribute(connector.shape, 'ID')) ||
						(connector.ends.begin && !inMovedGroup(connector.ends.begin.target)) ||
						(connector.ends.end && !inMovedGroup(connector.ends.end.target)))),
		);
		const changed = rerouteConnectors(roots, edit.pageId, followers, check);
		return [...new Set([...pages, ...changed])];
	};
	if (edit.type === 'resize-shape' && edit.anchor)
		return reroute(
			resizeVisioShapeAtAnchor(
				roots,
				document,
				edit,
				check,
				glueShapes,
				diagnostics,
				writer && { ...writer, asked: asked as typeof edit },
				masterMoveProof.followers,
			),
		);
	const groupRotation = proveLocalGroupRotation(root, edit, check);
	const changed: VisioCellKey[] = [];
	let expected: { width: number; height: number; x: number; y: number } | undefined;
	const lineEditShapes = new Set<Element>();
	let fixedLine: ReadonlyMap<string, number> | undefined;
	let expectedAngle: number | undefined;
	let expectedFlip: { cell: string; value: number } | undefined;
	const add = (cell: string) => changed.push({ pageId: edit.pageId, shapeId: edit.shapeId, cell });
	/** Writes `given` into the formula of the cell, or `value` in its place. */
	const replaceValue = (shape: Element, name: string, value: number, given: number) => {
		const planned = writer?.plan(name, given);
		if (planned) {
			planned.apply();
			changed.push(...planned.cells);
			// The cells that carry the place of a proven local group are recalculated like its pins.
			if (groupRotation.groups.has(shape))
				for (const node of [cells(shape).get(name)!, ...planned.nodes])
					groupRotation.angleCells.add(node);
			return true;
		}
		replaceableCell(cells(shape).get(name));
		setCell(shape, name, value);
		add(name);
		return false;
	};
	if (edit.type === 'create-line') {
		const line = planConnector(root, edit);
		const shape = createLine(root, document, line);
		glueNewConnector(root, shape, line);
		if (line.route && line.route !== 'straight')
			return rerouteConnector(roots, edit.pageId, proveConnector(root, edit.shapeId), check, {
				route: line.route,
			});
		if (line.connect) glueShapes.add(shape);
		lineEditShapes.add(shape);
		fixedLine = proveLocalLine(shape);
		expected = {
			width: Math.hypot(line.endX - line.beginX, line.endY - line.beginY),
			height: 0,
			x: (line.beginX + line.endX) / 2,
			y: (line.beginY + line.endY) / 2,
		};
		for (const name of geometryChangedCells(edit)) add(name);
	} else if (edit.type === 'create-path') {
		expected = createPath(root, document, edit);
		for (const name of ['Width', 'Height', 'PinX', 'PinY']) add(name);
	} else if (
		edit.type === 'create-rectangle' ||
		edit.type === 'create-ellipse' ||
		edit.type === 'create-text-box'
	) {
		if (edit.type === 'create-ellipse') createEllipse(root, document, edit);
		else createRectangle(root, document, edit);
		expected = { width: edit.width, height: edit.height, x: edit.x, y: edit.y };
		for (const name of ['Width', 'Height', 'PinX', 'PinY']) add(name);
		if (edit.type === 'create-text-box') {
			add('LinePattern');
			add('FillPattern');
		}
	} else {
		const shape = admitted(
			root,
			edit.shapeId,
			edit.type === 'move-shape' ? masterMovePins : new Set(),
			edit.type === 'move-shape' ? masterDimensions : new Map(),
			edit.type === 'move-shape' ? 'move' : edit.type === 'delete-shape' ? 'delete' : 'resize',
			groupRotation.groups,
		);
		if (edit.type !== 'delete-shape' && isLineSheet(cells(shape))) settleDrawnLine(shape);
		const local = cells(shape);
		const lineMove = edit.type === 'move-shape' && isLineSheet(local);
		const resizeLocks =
			edit.type === 'resize-shape' ? { width: false, height: false, aspect: false } : undefined;
		const rotationLocked = protectedShape(
			shape,
			document,
			edit.type === 'move-shape' ? masterMovePins : new Set(),
			lineMove
				? ['LockBegin', 'LockEnd']
				: edit.type === 'move-line-endpoint'
					? [edit.endpoint === 'begin' ? 'LockBegin' : 'LockEnd']
					: edit.type === 'flip-shape'
						? ['LockRotate']
						: edit.type === 'rotate-shape'
							? ['LockRotate']
							: [],
			edit.type === 'flip-shape',
			resizeLocks,
		);
		if (glue.connector && edit.type !== 'delete-shape')
			unglueConnector(
				root,
				glue.connector,
				edit.type === 'move-line-endpoint' ? [edit.endpoint] : ['begin', 'end'],
			);
		const unlocked = (
			name:
				| 'LockMoveX'
				| 'LockMoveY'
				| 'LockWidth'
				| 'LockHeight'
				| 'LockAspect'
				| 'LockDelete'
				| 'LockRotate',
		) => {
			if (numeric(local.get(name), 0) !== 0)
				fail('EDIT_PROTECTED_CELL', `${name} prevents this operation.`);
		};
		if (edit.type === 'delete-shape') {
			unlocked('LockDelete');
			releaseDeletedGlue(roots, new Map([[edit.pageId, new Set([edit.shapeId])]]));
			const frozen = assertVisioShapeUnreferenced(roots, edit.pageId, edit.shapeId, {
				check,
				freeze: true,
			});
			shape.parentNode!.removeChild(shape);
			freezeVisioCells(frozen);
			return [edit.pageId];
		}
		if (edit.type === 'rotate-shape' || edit.type === 'flip-shape') {
			if (isLineSheet(local))
				fail('UNSUPPORTED_GEOMETRY_EDIT', 'Line rotation requires endpoint proof.');
			const angle = local.get('Angle');
			if (angle?.hasAttribute('E'))
				fail('UNSUPPORTED_GEOMETRY_EDIT', 'Cannot transform an erroneous Angle cache.');
			if (
				angle?.hasAttribute('U') &&
				visioFormulaCachedValue('0', attribute(angle, 'U')).unit !== 'angle'
			)
				fail('EDIT_FORMULA_UNIT', 'Angle must use angular units.');
			const retainAngle = edit.type === 'flip-shape' && (rotationLocked || guardedCell(angle));
			if (!retainAngle) unlocked('LockRotate');
			// A flip turns what is saved around, so a formula has to agree with the value next to it.
			const agrees = (node: Element | undefined, name: string) => {
				if (!writer?.plan(name, numeric(node, 0))) editableTransformCell(roots, edit, node, check);
			};
			if (!retainAngle && edit.type === 'flip-shape') agrees(angle, 'Angle');
			const replaceAngleFormula =
				edit.type === 'rotate-shape' && !!executableCellFormula(attribute(angle, 'F'));
			const targetAngle =
				edit.type === 'flip-shape' ? numeric(angle, 0) * (retainAngle ? 1 : -1) : edit.angle;
			if (edit.type === 'flip-shape') {
				const name = edit.axis === 'horizontal' ? 'FlipX' : 'FlipY';
				const flag = local.get(name);
				if (flag?.hasAttribute('E'))
					fail('UNSUPPORTED_GEOMETRY_EDIT', 'Cannot transform an erroneous flip cache.');
				const retainFlag = guardedCell(flag);
				if (!retainFlag) agrees(flag, name);
				const value = numeric(flag, 0);
				if (
					(value !== 0 && value !== 1) ||
					(flag?.hasAttribute('U') &&
						visioFormulaCachedValue('0', attribute(flag, 'U')).unit !== 'scalar')
				)
					fail('EDIT_FORMULA_UNIT', 'Flip flags must be scalar booleans.');
				expectedFlip = { cell: name, value: retainFlag ? value : 1 - value };
				if (!retainFlag) {
					if (writer && writer.settled(name, 1 - value) !== 1 - value)
						fail('EDIT_PROTECTED_CELL', `The formula of ${name} does not let the shape flip.`);
					replaceValue(shape, name, 1 - value, 1 - value);
				}
			} else if (numeric(angle, 0) === targetAngle && !replaceAngleFormula) return [];
			expected = {
				width: numeric(local.get('Width')),
				height: numeric(local.get('Height')),
				x: numeric(local.get('PinX'), numeric(local.get('Width')) / 2),
				y: numeric(local.get('PinY'), numeric(local.get('Height')) / 2),
			};
			expectedAngle = targetAngle;
			if (!retainAngle && (numeric(angle, 0) !== targetAngle || replaceAngleFormula)) {
				if (edit.type === 'flip-shape' && writer)
					expectedAngle = writer.settled('Angle', targetAngle);
				const given = asked.type === 'rotate-shape' ? asked.angle : targetAngle;
				if (!replaceValue(shape, 'Angle', targetAngle, given))
					cells(shape).get('Angle')!.setAttribute('U', 'RAD');
			}
		} else if (edit.type === 'move-shape') {
			const proven = masterDimensions.get(shape);
			expected = {
				width: numeric(local.get('Width'), proven?.width),
				height: numeric(local.get('Height'), proven?.height),
				x: edit.x,
				y: edit.y,
			};
			if (lineMove) {
				const translation = moveLocalLine(shape, edit.pageId, edit.shapeId, edit.x, edit.y, writer);
				changed.push(...translation.changed);
				fixedLine = translation.fixed;
				lineEditShapes.add(shape);
			} else
				for (const [name, value, lock, given] of [
					['PinX', edit.x, 'LockMoveX', (asked as typeof edit).x],
					['PinY', edit.y, 'LockMoveY', (asked as typeof edit).y],
				] as const) {
					if (
						value === given &&
						numeric(local.get(name), name === 'PinX' ? expected.width / 2 : expected.height / 2) ===
							value
					)
						continue;
					unlocked(lock);
					if (name !== limited?.heldPin) replaceValue(shape, name, value, given);
				}
		} else if (edit.type === 'move-line-endpoint') {
			if (!isLineSheet(local))
				fail('UNSUPPORTED_GEOMETRY_EDIT', 'Endpoint editing requires a local line.');
			const endpoint = moveLocalLineEndpoint(shape, edit, asked as typeof edit, writer);
			changed.push(...endpoint.changed);
			expected = endpoint.expected;
			fixedLine = endpoint.fixed;
			lineEditShapes.add(shape);
			if (endpoint.expected.width !== numeric(local.get('Width')))
				resizeGeometry(shape, roots, edit, check, lineEditShapes, glueShapes);
		} else {
			const width = numeric(local.get('Width')),
				height = numeric(local.get('Height'));
			const lineResize = isLineSheet(local);
			if (lineResize) {
				if (edit.height !== 0)
					fail('UNSUPPORTED_GEOMETRY_EDIT', 'Line Width-cell resizing requires zero Height.');
				const proof = proveLocalLine(shape);
				fixedLine = new Map(
					[...proof].filter(([name]) => !['Width', 'LocPinX', 'LocPinY'].includes(name)),
				);
				lineEditShapes.add(shape);
			} else if (edit.height <= 0) fail('INVALID_EDIT', '2D resizing requires positive Height.');
			expected = {
				width: edit.width,
				height: edit.height,
				x: numeric(local.get('PinX'), width / 2),
				y: numeric(local.get('PinY'), height / 2),
			};
			const { width: givenWidth, height: givenHeight } = asked as typeof edit;
			if (width === givenWidth && height === givenHeight) return [];
			resizeGeometry(shape, roots, edit, check, lineEditShapes, glueShapes);
			if (resizeLocks?.aspect && Math.abs(edit.width / width - edit.height / height) > 1e-9)
				fail('EDIT_PROTECTED_CELL', 'LockAspect prevents changing the aspect ratio.');
			// Make implicit pins explicit before dimensions change. Resizing holds the rotation pin fixed.
			for (const [name, value] of [
				['PinX', width / 2],
				['PinY', height / 2],
			] as const)
				if (!local.has(name)) setCell(shape, name, value);
			for (const [name, value, lock, locked, given] of [
				['Width', edit.width, 'LockWidth', resizeLocks?.width, givenWidth],
				['Height', edit.height, 'LockHeight', resizeLocks?.height, givenHeight],
			] as const) {
				if (value === given && numeric(local.get(name)) === value) continue;
				if (locked) fail('EDIT_PROTECTED_CELL', `${lock} prevents this operation.`);
				if (lineResize && name === 'Width') {
					setCell(shape, name, value);
					add(name);
				} else replaceValue(shape, name, value, given);
			}
			for (const [name, dimension, value] of [
				['LocPinX', 'Width', edit.width / 2],
				['LocPinY', 'Height', edit.height / 2],
			] as const)
				if (!local.has(name)) setCell(shape, name, value, `${dimension}*0.5`);
		}
	}
	if (!changed.length) return [];
	const affectedPages = recalculateVisioCells(roots, changed, {
		check,
		...(diagnostics ? { diagnostics } : {}),
		masterMovePins,
		followers: masterMoveProof.followers,
		lineEditShapes,
		glueShapes,
		groupRotationCells: groupRotation.angleCells,
		// What stays of the resized shape's own size and pin must be known to still hold.
		...(edit.type === 'resize-shape'
			? {
					expected: new Map(
						transformCells.map((cell) => [
							key({ pageId: edit.pageId, shapeId: edit.shapeId, cell }),
							undefined,
						]),
					),
				}
			: {}),
	});
	const resultShape = admitted(
		root,
		edit.shapeId,
		edit.type === 'move-shape' ? masterMovePins : new Set(),
		edit.type === 'move-shape' ? masterDimensions : new Map(),
		fixedLine ? (edit.type === 'resize-shape' ? 'resize' : 'move') : undefined,
		groupRotation.groups,
	);
	if (fixedLine) assertLineTranslation(resultShape, fixedLine);
	if (edit.type === 'move-line-endpoint') proveLocalLine(resultShape);
	const result = cells(resultShape),
		provenResult = masterDimensions.get(resultShape);
	const equal = fixedLine || writer ? sameLineCoordinate : (a: number, b: number) => a === b;
	if (expectedAngle !== undefined && !equal(numeric(result.get('Angle')), expectedAngle))
		fail('EDIT_UNSUPPORTED_DEPENDENCY', 'Dependent formulas would violate the requested rotation.');
	if (expectedFlip && numeric(result.get(expectedFlip.cell), 0) !== expectedFlip.value)
		fail('EDIT_UNSUPPORTED_DEPENDENCY', 'Dependent formulas would violate the requested flip.');
	if (
		expected &&
		(!equal(numeric(result.get('Width'), provenResult?.width), expected.width) ||
			!equal(numeric(result.get('Height'), provenResult?.height), expected.height) ||
			!equal(numeric(result.get('PinX'), expected.width / 2), expected.x) ||
			!equal(numeric(result.get('PinY'), expected.height / 2), expected.y))
	)
		fail(
			'EDIT_UNSUPPORTED_DEPENDENCY',
			'Dependent formulas would violate the requested geometry or fixed rotation pin.',
		);
	return reroute([...new Set([edit.pageId, ...affectedPages])]);
}

const glueTarget = (root: Element, shapeId: string): Element =>
	topShape(root, shapeId) ??
	fail('EDIT_TARGET_NOT_FOUND', 'A unique top-level local shape is required.');
