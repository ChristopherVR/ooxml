// A worksheet object is a checked Office package with a checked raster preview. Their hashes
// travel together, separately from the anchor. Paths and drawing XML belong to each local file.
import {
	embeddableOfficePackageFormat,
	isShareableOfficePackage,
} from '../../opc/embeddable-office-package';
import type { PartSpec } from '../collab/keyed';
import type { EmbeddedObjectUpdate } from '../edit/local-object';
import type { DrawingObject, EmbeddedDocumentObject, Workbook } from '../model';
import { matchesOfficePackage } from '../read/local-object';
import {
	acceptsFile,
	type AssetCodecs,
	type AssetDetails,
	type AssetKind,
	assetSpec,
	filesOf,
	isPlacedAnchor,
} from './asset-share';
import { hasOnly, isOneOf, isRecord } from './checks';
import { isXmlText } from './shape-grammar';

export const isObjectDrawing = (drawing: DrawingObject): drawing is EmbeddedDocumentObject =>
	drawing.kind === 'embeddedObject';

const flag = isOneOf('0', '1', 'true', 'false');
const PROPERTIES = {
	altText: (v: unknown) => isXmlText(v, 32_767),
	print: flag,
	locked: flag,
	disabled: flag,
	uiObject: flag,
	autoFill: flag,
	autoLine: flag,
	autoPict: flag,
};

/** A file may carry other attributes, even macros. They stay in that file. */
export function propertiesOf(
	object: Pick<EmbeddedDocumentObject, 'properties'>,
): Record<string, string> {
	const properties: Record<string, string> = {};
	for (const [key, check] of Object.entries(PROPERTIES)) {
		const value = object.properties?.[key];
		if (value !== undefined && check(value)) properties[key] = value;
	}
	return properties;
}

type ObjectInfo = Pick<
	EmbeddedDocumentObject,
	'name' | 'progId' | 'anchor' | 'showContent' | 'properties'
> & {
	extension: string;
};

const INFO_KEYS = ['anchor', 'name', 'properties', 'progId', 'extension', 'showContent'];

function isInfo(raw: unknown): raw is ObjectInfo {
	if (!isRecord(raw) || !Object.keys(raw).every((key) => INFO_KEYS.includes(key))) return false;
	const { anchor, name, properties, progId, extension } = raw;
	if (!isXmlText(name, 255) || !isXmlText(progId, 64) || !isXmlText(extension, 4)) return false;
	const format = embeddableOfficePackageFormat(extension);
	return (
		!!format &&
		format.extension === extension &&
		matchesOfficePackage(extension, format.mime, progId) &&
		(raw.showContent === undefined || raw.showContent === true) &&
		(properties === undefined || (isRecord(properties) && hasOnly(properties, PROPERTIES))) &&
		isPlacedAnchor(anchor)
	);
}

const accepts = (bytes: Uint8Array | undefined, extension: string): bytes is Uint8Array =>
	acceptsFile(bytes, extension, isShareableOfficePackage);

/** What a room can have of an embedded document, before or after `update`. */
export function objectDetails(
	workbook: Workbook,
	object: EmbeddedDocumentObject,
	update?: EmbeddedObjectUpdate,
): AssetDetails<ObjectInfo> | undefined {
	if (object.localOnly) return undefined;
	const { name, progId, showContent, partName, contentType } = object;
	const extension = partName.split('.').pop()?.toLowerCase() ?? '';
	const properties = propertiesOf(object);
	const info = {
		anchor: update?.anchor ?? object.anchor,
		name,
		progId,
		extension,
		...(showContent && { showContent }),
		...(Object.keys(properties).length && { properties }),
	};
	if (!isInfo(info) || !matchesOfficePackage(partName, contentType, progId)) return undefined;
	const bytes = filesOf(workbook, object, update);
	return accepts(bytes, extension) ? { info, bytes } : undefined;
}

const OBJECTS: AssetKind<EmbeddedDocumentObject, ObjectInfo> = {
	kind: 'embeddedObject',
	details: objectDetails,
	isInfo,
	accepts: (bytes, { extension }): bytes is Uint8Array => accepts(bytes, extension),
	part: ({ extension }) => ['embeddings/oleObject', extension],
	build: ({ extension, ...info }, files, local, same) => {
		const result: EmbeddedDocumentObject = {
			kind: 'embeddedObject',
			...info,
			...files,
			contentType: embeddableOfficePackageFormat(extension)!.mime,
		};
		const kept = Object.entries(local?.properties ?? {}).filter(
			([key]) => !Object.hasOwn(PROPERTIES, key),
		);
		if (kept.length) result.properties = { ...Object.fromEntries(kept), ...info.properties };
		if (same && local?.sourceXml) result.sourceXml = local.sourceXml;
		return result;
	},
};

export const objectSpec = (codecs: AssetCodecs): PartSpec<EmbeddedDocumentObject> =>
	assetSpec(codecs, OBJECTS);
