import { isSelfContainedGlb } from '../../drawingml/glb-import';
import { MAX_LOCAL_OBJECT_BYTES, type EmbeddableOfficePackage } from '../../opc/index';
import type { DrawingAnchor, Model3DObject, Worksheet } from '../model';
import { newMediaPart } from './images';
import { sheetAt, type EditContext } from './context';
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
	base: string,
	extension: string,
	input: { bytes: Uint8Array; preview: Uint8Array; anchor?: DrawingAnchor },
	place: (sheet: Worksheet, parts: StoredParts) => T,
): T {
	const { workbook } = ctx;
	const sheet = sheetAt(workbook, s);
	if (input.anchor) checkAnchor(input.anchor);
	if (!input.bytes.length || input.bytes.length > MAX_LOCAL_OBJECT_BYTES)
		throw new RangeError('The selected file is too large.');
	const [bytes, preview] = [input.bytes.slice(), input.preview.slice()];
	const taken = new Set(Array.from(workbook.source?.parts.keys() ?? [], (p) => p.toLowerCase()));
	let n = 1;
	while (taken.has(`xl/${base}${n}.${extension}`.toLowerCase())) n++;
	const parts: StoredParts = {
		partName: `xl/${base}${n}.${extension}`,
		previewPartName: newMediaPart(workbook, 'image/png'),
		previewContentType: 'image/png',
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
			return place(sheet, parts);
		},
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
	const object = sheetAt(ctx.workbook, s).drawings[index];
	if (object?.kind !== 'embeddedObject') throw new RangeError('The drawing is not an object.');
	// The markup it was read with names the old parts.
	const { sourceXml: _source, ...rest } = object;
	const extension = object.partName.split('.').pop() ?? '';
	store(ctx, s, 'Edit Object', 'embeddings/oleObject', extension, update, ({ drawings }, parts) => {
		drawings[index] = { ...rest, ...parts };
	});
}
