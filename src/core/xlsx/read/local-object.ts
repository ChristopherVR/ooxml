import { MODEL3D_REL, MODEL3D_URI } from '../../drawingml/model3d';
import { embeddableOfficePackageFormat, RELATIONSHIP_TYPES } from '../../opc/index';
import { NS, elements, first, relAttr, type XmlElement } from '../../xml/index';
import type {
	DrawingAnchor,
	EmbeddedDocumentObject,
	FormControlObject,
	ImageObject,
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
	const scale = first(first(model, 'trans', MODEL3D_URI), 'meterPerModelUnit', MODEL3D_URI);
	const metersPerModelUnit = Number(att(scale, 'n')) / Number(att(scale, 'd'));
	return {
		kind: 'model3d',
		name: name ?? '',
		anchor,
		partName,
		previewPartName,
		previewContentType,
		...(metersPerModelUnit > 0 && metersPerModelUnit < Infinity ? { metersPerModelUnit } : {}),
		sourceXml: selfContainedXml(anchorNode),
	};
}

interface EmbeddedDeclaration {
	/** What holds the declaration in the list of the worksheet. */
	node: XmlElement;
	shapeId: number;
	relationIds: string[];
	object: Omit<EmbeddedDocumentObject, 'name' | 'anchor' | 'previewContentType'>;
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
			relationIds: [id, previewId],
			object: {
				kind: 'embeddedObject',
				...(properties.length ? { properties: Object.fromEntries(properties) } : {}),
				...(aspect === 'DVASPECT_CONTENT' ? { showContent: true } : {}),
				partName,
				contentType,
				progId,
				previewPartName,
			},
		});
	}
	return { found, read: new Set() };
}

/**
 * The declared object that a picture or a frame of the drawing stands for. Our own files show the
 * object with its picture. In those of Excel the drawing has only a hidden frame for it, like that
 * of a form control; its picture is the one of the declaration and of the legacy VML shape.
 */
export function embeddedObject(
	source: SourceIndex,
	{ name, anchor, ...shown }: ImageObject | FormControlObject,
	id: string | number | undefined,
	objects: EmbeddedObjectDeclarations | undefined,
): EmbeddedDocumentObject | undefined {
	const found = objects?.found.get(Number(id));
	if (!found) return undefined;
	const { object } = found;
	const previewContentType = source.contentType(object.previewPartName);
	if (
		!previewContentType?.startsWith('image/') ||
		(shown.kind === 'image' && shown.partName !== object.previewPartName)
	)
		return undefined;
	objects?.read.add(found);
	return {
		...object,
		name: name ?? object.partName.split('/').pop() ?? '',
		anchor,
		previewContentType,
		...(shown.kind === 'image' && shown.sourceXml ? { sourceXml: shown.sourceXml } : {}),
	};
}
