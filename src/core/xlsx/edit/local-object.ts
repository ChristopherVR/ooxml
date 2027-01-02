import { glbProblem } from '../../drawingml/glb-import';
import { MAX_LOCAL_OBJECT_BYTES, type EmbeddableOfficePackage } from '../../opc/index';
import type { DrawingAnchor, Model3DObject, Worksheet } from '../model';
import { newAssetPart, newMediaPart } from '../media-part';
import {
	checkSharedObjectUpdate,
	isAssetDrawing,
	sharedObjectAccepted,
} from '../share/asset-limit';
import { sharingWorkbook } from '../shared-view';
import { sheetAt, sheetDrawingAt, type EditContext } from './context';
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
 * Stores a file and its picture under part names that nothing has yet, within an edit; `place`
 * gives them to a drawing.
 */
export function storeParts<T>(
	{ workbook }: EditContext,
	s: number,
	base: 'embeddings/oleObject' | 'media/model3d',
	extension: string,
	input: { bytes: Uint8Array; preview: Uint8Array; anchor?: DrawingAnchor },
	place: (sheet: Worksheet, parts: StoredParts) => T,
	previewContentType = 'image/png',
): T {
	const sheet = sheetAt(workbook, s);
	const [bytes, preview] = [input.bytes.slice(), input.preview.slice()];
	const parts: StoredParts = {
		partName: newAssetPart(workbook, base, extension),
		previewPartName: newMediaPart(workbook, previewContentType),
		previewContentType,
		...(input.anchor ? { anchor: structuredClone(input.anchor) } : {}),
	};
	workbook.source ??= { parts: new Map() };
	workbook.source.parts.set(parts.partName, bytes);
	workbook.source.parts.set(parts.previewPartName, preview);
	const result = place(sheet, parts);
	// Remember a refused insert or paste even while this editor is disconnected.
	const inserted = typeof result === 'number' ? sheet.drawings[result] : undefined;
	if (
		isAssetDrawing(inserted) &&
		sharingWorkbook(workbook) &&
		!sharedObjectAccepted(workbook, inserted)
	)
		inserted.localOnly = true;
	return result;
}

/** {@link storeParts} as one undoable edit. */
function store<T>(
	ctx: EditContext,
	s: number,
	label: string,
	base: 'embeddings/oleObject' | 'media/model3d',
	extension: string,
	input: { bytes: Uint8Array; preview: Uint8Array; anchor?: DrawingAnchor },
	place: (sheet: Worksheet, parts: StoredParts) => T,
): T {
	const { bytes, anchor } = input;
	sheetAt(ctx.workbook, s);
	if (anchor) checkAnchor(anchor);
	if (!bytes.length || bytes.length > MAX_LOCAL_OBJECT_BYTES)
		throw new RangeError('The selected file is too large.');
	return ctx.run(
		label,
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => storeParts(ctx, s, base, extension, input, place),
		{ sheet: s },
	);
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
	const problem = glbProblem(input.bytes);
	if (problem === 'too-large') throw new RangeError('The selected file is too large.');
	if (problem) throw new RangeError('Select a self-contained GLB model.');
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
