import { MODEL3D_REL, MODEL3D_URI } from '../../drawingml/model3d';
import { embeddableOfficePackageFormat, RELATIONSHIP_TYPES } from '../../opc/index';
import { NS, elements, first, relAttr, type XmlElement } from '../../xml/index';
import type {
	DrawingAnchor,
	EmbeddedDocumentObject,
	FormControlObject,
	Model3DObject,
} from '../model';
import type { SourceIndex } from './package';
import { att, selfContainedXml } from './xml-util';

function relatedPart(source: SourceIndex, part: string, id: string | undefined, type: string) {
	const rel = id ? source.rels(part).get(id) : undefined;
	const target = rel?.type === type ? source.target(part, rel) : undefined;
	return target && source.has(target) ? target : undefined;
}

/** Recognizes the native choice and its raster fallback while retaining the whole anchor. */
export function readModel3D(
	source: SourceIndex,
	part: string,
	content: XmlElement,
	anchorNode: XmlElement,
	anchor: DrawingAnchor,
): Model3DObject | undefined {
	const frame = first(first(content, 'Choice', NS.mc), 'graphicFrame', NS.xdr);
	const data = first(first(frame, 'graphic', NS.a), 'graphicData', NS.a);
	if (att(data, 'uri') !== MODEL3D_URI) return undefined;
	const model = first(data, 'model3d', MODEL3D_URI);
	const partName = relatedPart(source, part, relAttr(model, 'embed'), MODEL3D_REL);
	const fallback = first(first(content, 'Fallback', NS.mc), 'pic', NS.xdr);
	const picture = first(first(fallback, 'blipFill', NS.xdr), 'blip', NS.a);
	const raster = first(first(model, 'raster', MODEL3D_URI), 'blip', MODEL3D_URI);
	const previewPartName =
		relatedPart(source, part, relAttr(picture, 'embed'), RELATIONSHIP_TYPES.image) ??
		relatedPart(source, part, relAttr(raster, 'embed'), RELATIONSHIP_TYPES.image);
	const previewContentType = previewPartName ? source.contentType(previewPartName) : undefined;
	if (!partName || !previewPartName || !previewContentType?.startsWith('image/')) return undefined;
	const name = att(first(first(frame, 'nvGraphicFramePr', NS.xdr), 'cNvPr', NS.xdr), 'name');
	return {
		kind: 'model3d',
		name: name ?? '',
		anchor,
		partName,
		previewPartName,
		previewContentType,
		sourceXml: selfContainedXml(anchorNode),
	};
}

interface EmbeddedDeclaration {
	/** What holds the declaration in the list of the worksheet. */
	node: XmlElement;
	shapeId: number;
	partName: string;
	contentType: string;
	progId: string;
	previewPartName: string;
	relationIds: string[];
	showContent?: true;
	properties?: Record<string, string>;
}

export function matchesOfficePackage(part: string, contentType: string, progId: string): boolean {
	const format = embeddableOfficePackageFormat(part.split('.').pop() ?? '');
	return (
		!!format &&
		format.mime === contentType &&
		(format.progId === progId || (format.type === 'excel' && progId === 'Worksheet'))
	);
}

export interface EmbeddedObjectDeclarations {
	found: ReadonlyMap<number, EmbeddedDeclaration>;
	read: Set<EmbeddedDeclaration>;
}

/** Finds editable, picture-backed Office packages. Other worksheet OLE entries remain intact. */
export function readEmbeddedDeclarations(
	source: SourceIndex,
	sheetPart: string,
	node: XmlElement,
): EmbeddedObjectDeclarations {
	const found = new Map<number, EmbeddedDeclaration>();
	for (const entry of elements(node)) {
		// Excel gives the object with its picture as the choice, and one without for old versions.
		const child =
			entry.namespaceURI === NS.mc
				? first(first(entry, 'Choice', NS.mc), 'oleObject', NS.x)
				: entry;
		if (child?.localName !== 'oleObject' || child.namespaceURI !== NS.x) continue;
		const id = relAttr(child, 'id');
		const objectPr = first(child, 'objectPr', NS.x);
		const previewId = relAttr(objectPr, 'id');
		const shapeId = Number(att(child, 'shapeId'));
		const progId = att(child, 'progId');
		const partName = relatedPart(source, sheetPart, id, RELATIONSHIP_TYPES.package);
		const previewPartName = relatedPart(source, sheetPart, previewId, RELATIONSHIP_TYPES.image);
		const contentType = partName ? source.contentType(partName) : undefined;
		const aspect = att(child, 'dvAspect') ?? 'DVASPECT_CONTENT';
		if (
			(aspect !== 'DVASPECT_ICON' && aspect !== 'DVASPECT_CONTENT') ||
			att(child, 'autoLoad') !== undefined ||
			att(child, 'link') !== undefined ||
			!Number.isSafeInteger(shapeId) ||
			shapeId < 1 ||
			!id ||
			!previewId ||
			!progId ||
			!contentType ||
			!partName ||
			!previewPartName
		)
			continue;
		if (!matchesOfficePackage(partName, contentType, progId)) continue;
		const properties = Array.from(objectPr?.attributes ?? []).flatMap(({ name, value }) =>
			/^(?:defaultSize$|xmlns|.*:)/.test(name) ? [] : [[name, value] as const],
		);
		found.set(shapeId, {
			node: entry,
			shapeId,
			...(properties.length ? { properties: Object.fromEntries(properties) } : {}),
			...(aspect === 'DVASPECT_CONTENT' ? { showContent: true } : {}),
			partName,
			contentType,
			progId,
			previewPartName,
			relationIds: [id, previewId],
		});
	}
	return { found, read: new Set() };
}

export function embeddedPicture(
	picture: import('../model').ImageObject,
	id: string | undefined,
	objects: EmbeddedObjectDeclarations | undefined,
): EmbeddedDocumentObject | undefined {
	const found = objects?.found.get(Number(id));
	if (!found || found.previewPartName !== picture.partName) return undefined;
	objects?.read.add(found);
	return {
		...embedded(found, picture),
		previewContentType: picture.contentType,
		...(picture.sourceXml ? { sourceXml: picture.sourceXml } : {}),
	};
}

const embedded = (
	found: EmbeddedDeclaration,
	{ name, anchor }: { name?: string; anchor: DrawingAnchor },
) => ({
	kind: 'embeddedObject' as const,
	...(found.showContent ? { showContent: true as const } : {}),
	...(found.properties ? { properties: found.properties } : {}),
	name: name ?? found.partName.split('/').pop() ?? '',
	anchor,
	partName: found.partName,
	progId: found.progId,
	contentType: found.contentType,
	previewPartName: found.previewPartName,
});

/**
 * An object as Excel saves it: the drawing has only a hidden frame for it, like that of a form
 * control, and its picture is the one of the declaration and of the legacy VML shape.
 */
export function embeddedFrame(
	source: SourceIndex,
	frame: FormControlObject,
	objects: EmbeddedObjectDeclarations | undefined,
): EmbeddedDocumentObject | undefined {
	const found = objects?.found.get(frame.shapeId);
	const contentType = found && source.contentType(found.previewPartName);
	if (!found || !contentType?.startsWith('image/')) return undefined;
	objects?.read.add(found);
	return { ...embedded(found, frame), previewContentType: contentType };
}
