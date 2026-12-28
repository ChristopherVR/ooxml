import { curveContours } from '../geometry/curve-piece';
import type { CurveContour, CurveShape } from '../geometry/curve-arrangement';
import { editVsdx, type EditVsdxOptions, type EditVsdxResult } from './edit';
import type { PageOutlines } from './edit-connector-outline';
import { outlineReaders } from './edit-connector-outline-read';
import { copy, shapesOf } from './edit-master-add';
import type { VisioOperationEdit } from './edit-operation-commands';
import { openEditablePackage } from './edit-package';
import { savePageParts } from './edit-page-save';
import { createShape } from './edit-shape-create';
import { masterTemplate } from './edit-text-scope';
import { operationStep } from './memory-budget';
import { operationOutlines, thinnestPiece } from './operation-outlines';
import { shapeLook, writeOperationShape } from './operation-shape';
import { DEFAULTS, fail } from './package-common';
import { visioXml } from './parts';
import { attribute } from './sheet';

/** New shapes one operation may make: a page of this many is still quick to work with. */
const MAX_RESULTS = 2000;

/**
 * The outlines of one selected shape, and of each member of a group apart. They are refused where they
 * cannot be read as Visio draws them.
 */
export function operationOperands(shape: Element, read: PageOutlines): CurveShape[] {
	const refuse = (code: string): never =>
		fail(
			'UNSUPPORTED_OPERATION',
			code === 'picture'
				? 'Pictures and embedded objects have no outline for this operation.'
				: code === 'unsupported-corner-rounding'
					? 'The rounded corners of one of the shapes cannot be worked out. Take the rounding off first.'
					: 'The outline of one of the shapes cannot be worked out exactly.',
		);
	const members = new Map<number, CurveContour[]>();
	for (const { path, transform, fill, owner } of read.every(shape, refuse)) {
		const own = members.get(owner!) ?? [];
		members.set(owner!, own);
		for (const pieces of curveContours(path, transform)) own.push({ pieces, fill: fill === true });
	}
	// A shape that shows nothing still takes part, with no area.
	return members.size ? [...members.values()] : [[]];
}

/**
 * An operation of the Developer tab as one transaction: the new shapes are drawn on top of the page
 * with the look of the first shape selected, and the shapes they were made of are deleted by the
 * ordinary edit, which refuses protected ones. A refusal leaves the drawing as it was.
 */
export async function editVsdxOperation(
	source: Uint8Array,
	edit: VisioOperationEdit,
	options: EditVsdxOptions,
): Promise<EditVsdxResult> {
	const limits = { ...DEFAULTS, ...options.limits };
	const maxOutput = options.maxOutputBytes ?? limits.maxInputBytes;
	const deadline = Date.now() + limits.maxRuntimeMs;
	const check = () => {
		if (Date.now() >= deadline) fail('LIMIT_RUNTIME', 'Visio edit deadline exceeded.');
	};
	const drawn = await operationStep(limits, async () => {
		const { pkg, parts, pages } = await openEditablePackage(source, limits, check);
		const path = pages.get(edit.pageId);
		if (!path) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
		const root = copy(await visioXml(pkg, path!, 'PageContents'));
		const top = new Map(shapesOf(root).map((shape) => [attribute(shape, 'ID') ?? '', shape]));
		const selected = edit.shapeIds.map((id) => {
			const shape = top.get(id);
			if (!shape)
				fail('EDIT_TARGET_NOT_FOUND', 'An operation works on whole shapes at the top of the page.');
			return shape!;
		});
		const read = (await outlineReaders(pkg, [[edit.pageId, root]], masterTemplate(pkg), check)).get(
			root,
		)!;
		const members = selected.map((shape) => operationOperands(shape, read));
		const operands = members.flatMap((shapes, source) =>
			shapes.map((contours) => ({ contours, source })),
		);
		const results = operationOutlines(
			edit.operation,
			operands.map(({ contours }) => contours),
			edit.distance ?? 0,
			check,
			thinnestPiece(members.map((shapes) => shapes.flat())),
		);
		if (!results.length)
			fail('EMPTY_OPERATION', 'Nothing would be left of these shapes, so they were not changed.');
		if (results.length > MAX_RESULTS)
			fail('LIMIT_OPERATION', `The operation would make more than ${MAX_RESULTS} shapes.`);
		if (Number(edit.newShapeId) + results.length > 0xffffffff)
			fail('INVALID_SHAPE_ID', 'The page has no sheet IDs left for the new shapes.');
		const looks = new Map<number, ReturnType<typeof shapeLook>>();
		let id = Number(edit.newShapeId);
		for (const { outlines, operand } of results) {
			check();
			const from = operands[operand]!.source;
			let look = looks.get(from);
			if (!look) looks.set(from, (look = shapeLook(selected[from]!, read, edit.operation)));
			writeOperationShape(createShape(root, String(id++)), look, outlines);
		}
		return savePageParts(
			path!,
			parts,
			new Map([[path!, root]]),
			limits,
			maxOutput,
			deadline,
			check,
		);
	});
	const changed = new Set(drawn.changedParts);
	if (edit.operation === 'offset') return { ...drawn, diagnostics: [] };
	const done = await editVsdx(
		drawn.bytes,
		edit.shapeIds.map((shapeId) => ({
			type: 'delete-shape' as const,
			pageId: edit.pageId,
			shapeId,
		})),
		{ ...options, limits: { ...options.limits, maxRuntimeMs: Math.max(1, deadline - Date.now()) } },
	);
	for (const part of done.changedParts) changed.add(part);
	return { bytes: done.bytes, changedParts: [...changed], diagnostics: done.diagnostics };
}
