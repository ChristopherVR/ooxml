import { NS, elements } from '../xml/index';
import { relativePartTarget } from '../opc/clone-part-graph';
import {
	appendRelationship,
	declareType,
	cloneRoot,
	editRelationships,
	partStems,
	reservePart,
} from './edit-part-metadata';
import { relationshipsPartFor, resolvePartPath } from '../opc/relationships';
import { RELATIONSHIP_TYPES } from '../opc/relationship-types';
import { VisioPackage } from './package';
import { fail, type VisioPackageLimits } from './package-common';
import { related, visioXml } from './parts';
import { assertShapeIdUnreferenced } from './edit-shape-references';
import { setCell } from './edit-geometry-cells';
import { applyShapeCreationStyles, createShape } from './edit-shape-create';
import { openEditablePackage, writeEditedPackage } from './edit-package';
import { svgRelationshipId } from './svg-original';
import { serializeEditedXml } from './edit-text';
import {
	inspectRasterImageStructure,
	RASTER_IMAGE_LIMITS,
	RasterImageError,
} from '../drawingml/raster-image';
import { svgPictureBytes } from '../drawingml/static-svg-picture';
import { inspectPictureInput, type VisioPictureMime } from './picture-inspection';
import type { VisioPictureInsertEdit } from './edit-metadata-commands';
import type { EditVsdxResult } from './edit';

const FORMATS: Record<
	VisioPictureMime,
	{ extension: string; compression?: string; type?: 'EnhMetaFile' }
> = {
	'image/png': { extension: 'png', compression: 'PNG' },
	'image/jpeg': { extension: 'jpeg', compression: 'JPEG' },
	'image/gif': { extension: 'gif', compression: 'GIF' },
	'image/bmp': { extension: 'bmp' },
	'image/tiff': { extension: 'tiff', compression: 'TIFF' },
	'image/svg+xml': { extension: 'svg' },
	'image/x-emf': { extension: 'emf', type: 'EnhMetaFile' },
};

export { cloneRoot } from './edit-part-metadata';

/**
 * The new Foreign shape: frame cells, an invisible frame geometry and a ForeignData that carries
 * `foreignAttributes` (a bitmap's compression, or an embedded object's type) and the reference.
 */
export function foreignFrameShape(
	root: Element,
	document: Element,
	edit: Pick<VisioPictureInsertEdit, 'shapeId' | 'x' | 'y' | 'width' | 'height'>,
	relId: string,
	foreignAttributes: Readonly<Record<string, string>>,
): void {
	const shape = createShape(root, edit.shapeId);
	shape.setAttribute('Type', 'Foreign');
	applyShapeCreationStyles(shape, document);
	const node = (name: string) => root.ownerDocument!.createElementNS(root.namespaceURI, name);
	const entries: [string, number, string?][] = [
		['PinX', edit.x],
		['PinY', edit.y],
		['Width', edit.width],
		['Height', edit.height],
		['LocPinX', edit.width / 2, 'Width*0.5'],
		['LocPinY', edit.height / 2, 'Height*0.5'],
		['Angle', 0],
		['FlipX', 0],
		['FlipY', 0],
		['ResizeMode', 0],
		['ImgOffsetX', 0, 'ImgWidth*0'],
		['ImgOffsetY', 0, 'ImgHeight*0'],
		['ImgWidth', edit.width, 'Width*1'],
		['ImgHeight', edit.height, 'Height*1'],
	];
	for (const [name, value, formula] of entries) setCell(shape, name, value, formula);
	const section = node('Section');
	section.setAttribute('N', 'Geometry');
	section.setAttribute('IX', '0');
	for (const [name, value] of [
		['NoFill', 1],
		['NoLine', 1],
		['NoShow', 0],
		['NoSnap', 0],
	] as const)
		setCell(section, name, value);
	for (const [index, [x, y]] of [
		[0, 0],
		[1, 0],
		[1, 1],
		[0, 1],
		[0, 0],
	].entries()) {
		const row = node('Row');
		row.setAttribute('T', index ? 'RelLineTo' : 'RelMoveTo');
		row.setAttribute('IX', String(index + 1));
		setCell(row, 'X', x!);
		setCell(row, 'Y', y!);
		section.appendChild(row);
	}
	shape.appendChild(section);
	const foreign = node('ForeignData');
	for (const [name, value] of Object.entries(foreignAttributes)) foreign.setAttribute(name, value);
	const rel = node('Rel');
	rel.setAttributeNS(NS.r, 'r:id', relId);
	foreign.appendChild(rel);
	shape.appendChild(foreign);
}

/** Allocate a private embedded media part and its package metadata. */
export function stagePicturePart(
	parts: ReadonlyMap<string, Uint8Array>,
	path: string,
	rels: Element,
	types: Element,
	mimeType: VisioPictureMime,
	check: () => void,
) {
	const extension = FORMATS[mimeType].extension;
	const directory = resolvePartPath(path, '../media/');
	const media = reservePart(partStems(parts, types), `${directory}/`, 'image', extension, 1, check);
	const relId = appendRelationship(rels, RELATIONSHIP_TYPES.image, relativePartTarget(path, media));
	declareType(types, extension, mimeType, media);
	return { media, relId };
}

const SVG_ONLY = {
	code: 'edit-picture-svg-only',
	message:
		'The SVG was stored without a PNG, so desktop Visio shows this picture blank. Pass the drawn PNG as `raster` to avoid that.',
};

/** What is stored for `edit`: the picture its shape refers to and, for a drawn SVG, the original. */
async function storedPicture(
	edit: VisioPictureInsertEdit,
): Promise<{ mimeType: VisioPictureMime; image: Uint8Array; svg?: Uint8Array }> {
	const info = inspectPictureInput(edit.image);
	if (info.mimeType !== 'image/svg+xml') {
		if (edit.raster) fail('INVALID_EDIT', 'Only an SVG picture takes a drawn PNG.');
		if (!('decode' in info && info.decode)) return { mimeType: info.mimeType, image: edit.image };
		const { decodedPicture } = await import('./picture-decode');
		const { mimeType, bytes } = await decodedPicture(edit.image, RASTER_IMAGE_LIMITS);
		return { mimeType, image: bytes };
	}
	const svg = svgPictureBytes(info.svg);
	if (!edit.raster) return { mimeType: info.mimeType, image: svg };
	const { mimeType } = inspectRasterImageStructure(edit.raster, RASTER_IMAGE_LIMITS);
	if (mimeType !== 'image/png') fail('INVALID_PICTURE', 'The drawn SVG picture must be a PNG.');
	return { mimeType, image: edit.raster, svg };
}

/** Embed one validated picture as visio/media part, page relationship and Foreign shape. */
export async function editVsdxPicture(
	pkg: VisioPackage,
	parts: Map<string, Uint8Array>,
	pages: ReadonlyMap<string, string>,
	edit: VisioPictureInsertEdit,
	limits: VisioPackageLimits,
	maxOutput: number,
	deadline: number,
	check: () => void,
): Promise<EditVsdxResult> {
	let picture: Awaited<ReturnType<typeof storedPicture>>;
	try {
		picture = await storedPicture(edit);
	} catch (error) {
		if (error instanceof RasterImageError) fail('INVALID_PICTURE', error.message);
		throw error;
	}
	const { mimeType, image, svg } = picture;
	const format = FORMATS[mimeType];
	const path = pages.get(edit.pageId);
	if (!path) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	await assertShapeIdUnreferenced(pkg, edit.pageId, edit.shapeId, check);
	const root = cloneRoot(await visioXml(pkg, path!, 'PageContents'));
	const document = await visioXml(pkg, (await related(pkg, '', 'document'))!, 'VisioDocument');
	const relsPart = relationshipsPartFor(path!);
	const rels = await editRelationships(pkg, parts, relsPart);
	const types = cloneRoot(await pkg.readXml('[Content_Types].xml', 'Types'));
	const { media, relId } = stagePicturePart(parts, path, rels, types, mimeType, check);
	foreignFrameShape(root, document, edit, relId, {
		ForeignType: format.type ?? 'Bitmap',
		...(format.compression ? { CompressionType: format.compression } : {}),
	});
	const added = new Map([[media, image]]);
	if (svg) {
		const taken = new Map([...parts, ...added]);
		const original = stagePicturePart(taken, path!, rels, types, 'image/svg+xml', check);
		for (const rel of elements(rels))
			if (rel.getAttribute('Id') === original.relId)
				rel.setAttribute('Id', svgRelationshipId(relId));
		added.set(original.media, svg);
	}
	const dirty = new Map<string, Element>([
		[path!, root],
		[relsPart, rels],
		['[Content_Types].xml', types],
	]);
	if (new Set([...parts.keys(), ...dirty.keys(), ...added.keys()]).size > limits.maxEntries)
		fail('LIMIT_ENTRIES', 'Picture insertion exceeds the package entry limit.');
	let total = [...parts.values(), ...added.values()].reduce((sum, bytes) => sum + bytes.length, 0);
	let nodes = 0;
	for (const [name, xml] of dirty) {
		const serialized = serializeEditedXml(xml, limits, check);
		nodes += serialized.nodes;
		if (nodes > limits.maxTotalXmlNodes)
			fail('LIMIT_XML_TOTAL', 'Edited XML node total exceeds limit.');
		total += serialized.bytes.length - (parts.get(name)?.length ?? 0);
		if (total > limits.maxTotalBytes) fail('LIMIT_TOTAL', 'Edited package total exceeds limit.');
		parts.set(name, serialized.bytes);
	}
	for (const [name, data] of added) parts.set(name, data);
	const bytes = await writeEditedPackage(parts, maxOutput, deadline, check);
	const verified = await openEditablePackage(
		bytes,
		{ ...limits, maxInputBytes: maxOutput, maxRuntimeMs: Math.max(1, deadline - Date.now()) },
		check,
	);
	await visioXml(verified.pkg, path!, 'PageContents');
	check();
	return {
		bytes,
		changedParts: [...dirty.keys(), ...added.keys()],
		diagnostics: [
			{
				code: 'edit-picture-experimental',
				message:
					'The picture was embedded as a Foreign shape with a media part. Native Visio reopen fidelity is limited to tested cases.',
			},
			...(mimeType === 'image/svg+xml' ? [SVG_ONLY] : []),
		],
	};
}
