import { isSelfContainedGlb } from '../../drawingml/glb-import';
import { MAX_LOCAL_OBJECT_BYTES, type EmbeddableOfficePackage } from '../../opc/index';
import type { CellAddress } from '../address';
import { anchorKind, anchorToPixelBox, pixelBoxToAnchor } from '../layout/anchors';
import { objectGridMetrics } from '../layout/metrics';
import { pointsToPixels } from '../layout/units';
import type { DrawingAnchor, Model3DObject, Worksheet } from '../model';
import { newAssetPart, newMediaPart } from '../media-part';
import { matchesOfficePackage } from '../read/local-object';
import { checkSharedObjectUpdate, sharedObjectAccepted } from '../share/object-share';
import { sharingWorkbook } from '../shared-view';
import { checkPictureCell, sheetAt, sheetDrawingAt, type EditContext } from './context';
import { checkAnchor } from './drawings';

type StoredParts = Pick<Model3DObject, 'partName' | 'previewPartName' | 'previewContentType'> & {
	anchor?: DrawingAnchor;
};

interface LocalObjectInputs {
	name: string;
	bytes: Uint8Array;
	preview: Uint8Array;
	anchor: DrawingAnchor;
}

export type LocalObjectInsertion = LocalObjectInputs &
	(
		| { kind: 'model3d'; metersPerModelUnit?: number }
		| {
				kind: 'object';
				format: EmbeddableOfficePackage;
				/** The preview shows the content of the document; without it, an icon. */
				showContent?: boolean;
		  }
	);

/** An embedded document after an edit: its new package and the picture of its new content. */
export interface EmbeddedObjectUpdate {
	bytes: Uint8Array;
	preview: Uint8Array;
	/** The new place, when the content has another size than before. */
	anchor?: DrawingAnchor;
}

/**
 * Stores a file and its picture under part names that nothing has yet, in one edit; `place` gives
 * them to a drawing.
 */
function store<T>(
	ctx: EditContext,
	s: number,
	label: string,
	base: 'embeddings/oleObject' | 'media/model3d',
	extension: string,
	input: { bytes: Uint8Array; preview: Uint8Array; anchor?: DrawingAnchor },
	place: (sheet: Worksheet, parts: StoredParts) => T,
	previewContentType = 'image/png',
): T {
	const { workbook } = ctx;
	const sheet = sheetAt(workbook, s);
	if (input.anchor) checkAnchor(input.anchor);
	if (!input.bytes.length || input.bytes.length > MAX_LOCAL_OBJECT_BYTES)
		throw new RangeError('The selected file is too large.');
	const [bytes, preview] = [input.bytes.slice(), input.preview.slice()];
	const parts: StoredParts = {
		partName: newAssetPart(workbook, base, extension),
		previewPartName: newMediaPart(workbook, previewContentType),
		previewContentType,
		...(input.anchor ? { anchor: structuredClone(input.anchor) } : {}),
	};
	return ctx.run(
		label,
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			workbook.source ??= { parts: new Map() };
			workbook.source.parts.set(parts.partName, bytes);
			workbook.source.parts.set(parts.previewPartName, preview);
			const result = place(sheet, parts);
			// Remember a refused insert or paste even while this editor is disconnected.
			const inserted = typeof result === 'number' ? sheet.drawings[result] : undefined;
			if (
				inserted?.kind === 'embeddedObject' &&
				sharingWorkbook(workbook) &&
				!sharedObjectAccepted(workbook, inserted)
			)
				inserted.localOnly = true;
			return result;
		},
		{ sheet: s },
	);
}

/**
 * Keep the package and preview in this session. Replacing an object writes fresh parts, so even
 * after an edit or deletion the captured bytes still belong to the version that was copied.
 */
export function copyEmbeddedObject(ctx: EditContext, s: number, index: number) {
	const sheet = sheetAt(ctx.workbook, s);
	const object = sheetDrawingAt(ctx.workbook, s, index);
	if (object?.kind !== 'embeddedObject') throw new RangeError('The drawing is not an object.');
	const { sourceXml: _source, anchor, ...base } = object;
	const { partName, previewPartName, previewContentType, contentType, progId } = base;
	const bytes = ctx.workbook.source?.parts.get(partName);
	const preview = ctx.workbook.source?.parts.get(previewPartName);
	if (
		!bytes?.length ||
		!preview?.length ||
		!matchesOfficePackage(partName, contentType, progId) ||
		!/^image\/[a-z0-9+-]+$/i.test(previewContentType)
	)
		throw new RangeError('This object cannot be copied.');
	if (bytes.length > MAX_LOCAL_OBJECT_BYTES || preview.length > MAX_LOCAL_OBJECT_BYTES)
		throw new RangeError('The selected file is too large.');
	const extension = partName.split('.').at(-1)!;
	const metrics = objectGridMetrics(sheet);
	const { w, h } = anchorToPixelBox(sheet, anchor, metrics, 0);
	const kind = anchorKind(anchor);
	const snapshot = structuredClone(base);
	return (target: number, at: CellAddress | { drawing: number }) => {
		const ws = sheetAt(ctx.workbook, target);
		// Stored anchors on either kind of sheet count from the leading edge of column A.
		const grid = objectGridMetrics(ws);
		let x: number, y: number;
		if ('drawing' in at) {
			const selected = sheetDrawingAt(ctx.workbook, target, at.drawing);
			if (!selected) throw new RangeError('This object cannot be copied.');
			// Excel 16 offsets a duplicate 12 points in each direction.
			const box = anchorToPixelBox(ws, selected.anchor, grid);
			x = box.x + pointsToPixels(12);
			y = box.y + pointsToPixels(12);
		} else {
			checkPictureCell(at);
			x = grid.colLeft(at.col);
			y = grid.rowTop(at.row);
		}
		const placed = pixelBoxToAnchor(ws, { x, y, w, h }, grid, kind);
		if (!('drawing' in at)) placed.from = { row: at.row, col: at.col, rowOffset: 0, colOffset: 0 };
		return store(
			ctx,
			target,
			'Paste',
			'embeddings/oleObject',
			extension,
			{ bytes, preview, anchor: placed },
			({ drawings }, parts) =>
				drawings.push({ ...structuredClone(snapshot), anchor: placed, ...parts }) - 1,
			previewContentType,
		);
	};
}

/** Inserts a fully local GLB or an embedded Office document as one undoable drawing edit. */
export function insertLocalObject(
	ctx: EditContext,
	s: number,
	input: LocalObjectInsertion,
): number {
	const { name } = input;
	const anchor = structuredClone(input.anchor);
	if (input.kind === 'object') {
		const { extension, progId, mime: contentType } = input.format;
		const showContent = input.showContent ? { showContent: true as const } : {};
		return store(
			ctx,
			s,
			'Insert Object',
			'embeddings/oleObject',
			extension,
			input,
			({ drawings }, parts) =>
				drawings.push({
					name,
					anchor,
					...parts,
					kind: 'embeddedObject',
					progId,
					contentType,
					...showContent,
				}) - 1,
		);
	}
	if (!isSelfContainedGlb(input.bytes)) throw new RangeError('Select a self-contained GLB model.');
	const { metersPerModelUnit } = input;
	return store(
		ctx,
		s,
		'Insert 3D model',
		'media/model3d',
		'glb',
		input,
		({ drawings }, parts) =>
			drawings.push({
				name,
				anchor,
				...parts,
				kind: 'model3d',
				...(metersPerModelUnit === undefined ? {} : { metersPerModelUnit }),
			}) - 1,
	);
}

/**
 * Stores an edited embedded document as one undoable edit. The new package and picture get parts of
 * their own: an undo, and a copy of the object, still show the old ones.
 */
export function replaceEmbeddedObject(
	ctx: EditContext,
	s: number,
	index: number,
	update: EmbeddedObjectUpdate,
): void {
	const object = sheetDrawingAt(ctx.workbook, s, index);
	if (object?.kind !== 'embeddedObject') throw new RangeError('The drawing is not an object.');
	if (sharingWorkbook(ctx.workbook)) checkSharedObjectUpdate(ctx.workbook, object, update);
	// The markup it was read with names the old parts.
	const { sourceXml: _source, ...rest } = object;
	const extension = object.partName.split('.').pop() ?? '';
	store(ctx, s, 'Edit Object', 'embeddings/oleObject', extension, update, ({ drawings }, parts) => {
		drawings[index] = { ...rest, ...parts };
	});
}
