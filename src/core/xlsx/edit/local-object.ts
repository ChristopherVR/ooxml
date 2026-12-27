import { isSelfContainedGlb } from '../../drawingml/glb-import';
import { MAX_LOCAL_OBJECT_BYTES, type EmbeddableOfficePackage } from '../../opc/index';
import type { DrawingAnchor, EmbeddedDocumentObject, Model3DObject, Workbook } from '../model';
import { newMediaPart } from './images';
import { sheetAt, type EditContext } from './context';
import { checkAnchor } from './drawings';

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

/** An unused part name `xl/<base><n>.<extension>`. */
function newPart(workbook: Workbook, base: string, extension: string): string {
	const taken = new Set(Array.from(workbook.source?.parts.keys() ?? [], (p) => p.toLowerCase()));
	let n = 1;
	while (taken.has(`xl/${base}${n}.${extension}`.toLowerCase())) n++;
	return `xl/${base}${n}.${extension}`;
}

/** Inserts a fully local GLB or an embedded Office document as one undoable drawing edit. */
export function insertLocalObject(
	ctx: EditContext,
	s: number,
	input: LocalObjectInsertion,
): number {
	const { workbook } = ctx;
	const sheet = sheetAt(workbook, s);
	checkAnchor(input.anchor);
	if (input.bytes.length > MAX_LOCAL_OBJECT_BYTES)
		throw new RangeError('The selected file is too large.');
	const preview = input.preview.slice();
	const bytes = input.bytes.slice();
	const anchor = structuredClone(input.anchor);
	const format = input.kind === 'object' ? input.format : undefined;
	if (!format && !isSelfContainedGlb(bytes))
		throw new RangeError('Select a self-contained GLB model.');
	const kind = format ? 'embeddedObject' : 'model3d';
	const partName = format
		? newPart(workbook, 'embeddings/oleObject', format.extension)
		: newPart(workbook, 'media/model3d', 'glb');
	const previewPartName = newMediaPart(workbook, 'image/png');
	const common = {
		name: input.name,
		anchor,
		partName,
		previewPartName,
		previewContentType: 'image/png',
	};
	const object: Model3DObject | EmbeddedDocumentObject = format
		? {
				...common,
				kind: 'embeddedObject',
				progId: format.progId,
				contentType: format.mime,
				...(input.kind === 'object' && input.showContent ? { showContent: true } : {}),
			}
		: {
				...common,
				kind: 'model3d',
				...(input.kind === 'model3d' && input.metersPerModelUnit !== undefined
					? { metersPerModelUnit: input.metersPerModelUnit }
					: {}),
			};
	return ctx.run(
		kind === 'model3d' ? 'Insert 3D model' : 'Insert Object',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			workbook.source ??= { parts: new Map() };
			workbook.source.parts.set(partName, bytes);
			workbook.source.parts.set(previewPartName, preview);
			sheet.drawings.push(object);
			return sheet.drawings.length - 1;
		},
		{ sheet: s },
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
	{ bytes, preview, anchor }: EmbeddedObjectUpdate,
): void {
	const { workbook } = ctx;
	const sheet = sheetAt(workbook, s);
	const object = sheet.drawings[index];
	if (object?.kind !== 'embeddedObject') throw new RangeError('The drawing is not an object.');
	if (!bytes.length || bytes.length > MAX_LOCAL_OBJECT_BYTES)
		throw new RangeError('The selected file is too large.');
	if (anchor) checkAnchor(anchor);
	const extension = object.partName.split('.').pop() ?? 'bin';
	const partName = newPart(workbook, 'embeddings/oleObject', extension);
	const previewPartName = newMediaPart(workbook, 'image/png');
	// The markup it was read with names the old parts.
	const { sourceXml: _source, ...rest } = object;
	ctx.run(
		'Edit Object',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			workbook.source ??= { parts: new Map() };
			workbook.source.parts.set(partName, bytes.slice());
			workbook.source.parts.set(previewPartName, preview.slice());
			sheet.drawings[index] = {
				...rest,
				...(anchor ? { anchor: structuredClone(anchor) } : {}),
				partName,
				previewPartName,
				previewContentType: 'image/png',
			};
		},
		{ sheet: s },
	);
}
