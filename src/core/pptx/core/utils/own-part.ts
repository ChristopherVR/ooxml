/**
 * Which package part a value of the model may write.
 *
 * Some model fields name the part their content is kept in (`customerData[].id`, `inkPartPath`,
 * `mediaPath`, for which `media-parts` decides). The model can come from a host or from another person in a shared session, so such
 * a name is only a wish: a writer uses it when the part is of the writer's own kind, and gives the
 * content a new part otherwise.
 */
import type JSZip from 'jszip';

import {
	isRelationshipsItem,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import { partNameKey } from '../../../opc/part-names';
import type { XmlObject } from '../types';

/** Where the parts of each kind are kept. Case matters: another spelling is another ZIP entry. */
const PLACES = {
	customerData: /^customXml\/(?!itemProps)[\w.-]+\.xml$/u,
	ink: /^ppt\/ink\/[\w.-]+\.xml$/u,
	modernComments: /^ppt\/comments\/[\w.-]+\.xml$/u,
	slideSync: /^ppt\/(?:slideSyncData|slideUpdateInfo)\/[\w.-]+\.xml$/u,
	diagram: /^ppt\/diagrams\/[\w.-]+\.xml$/u,
} as const;

export type OwnPartKind = keyof typeof PLACES;

/** Whether `path` is where parts of `kind` are kept, under a plain file name. */
export function isOwnPartPlace(kind: OwnPartKind, path: unknown): path is string {
	return typeof path === 'string' && PLACES[kind].test(path);
}

/** Whether a customer data item may have this content type: XML, but no part of Office's own. */
export const isCustomerDataType = (type: unknown): type is string =>
	typeof type === 'string' &&
	/^(?:application|text)\/(?:[\w.-]+\+)?xml$/iu.test(type) &&
	!/openxmlformats|vnd\.ms-|inkml/iu.test(type);

/** Whether a content type is that of a part with a job of its own: ink, a slide, item properties. */
export const isOtherPartType = (type: string): boolean => /openxmlformats|inkml/iu.test(type);

interface PartNames {
	files?: Record<string, unknown> | undefined;
}

/** Whether the package has the part, in any letter case. */
export function hasPart(zip: PartNames, path: string): boolean {
	const files = zip.files ?? {};
	if (Object.hasOwn(files, path)) return true;
	const key = partNameKey(path);
	return Object.keys(files).some((name) => partNameKey(name) === key);
}

/** The parts `source` names itself with an internal relationship whose type `ofKind` accepts. */
export function relatedParts(
	relationships: readonly XmlObject[],
	source: string,
	ofKind: (type: string) => boolean,
): Set<string> {
	const parts = new Set<string>();
	for (const relationship of relationships) {
		const target = relationship['@_Target'];
		if (
			typeof target === 'string' &&
			relationship['@_TargetMode'] !== 'External' &&
			ofKind(String(relationship['@_Type'] ?? ''))
		) {
			parts.add(resolvePartPath(source, target));
		}
	}
	return parts;
}

const isPackageItem = (path: string): boolean =>
	isRelationshipsItem(path) || partNameKey(path).endsWith('[content_types].xml');

/**
 * Whether an XML part of `kind` may be written at `path`: a part the source already relates to as
 * one of its own (`related`), or a free name where such parts are kept.
 */
export function canWriteXmlPart(
	kind: OwnPartKind,
	path: unknown,
	related: ReadonlySet<string>,
	zip: PartNames,
): path is string {
	if (typeof path !== 'string') return false;
	if (related.has(path)) {
		// Customer data keeps a name of its own choice; every other kind of part here is `.xml`.
		const named =
			/\.xml$/iu.test(path) || (kind === 'customerData' && path.startsWith('customXml/'));
		return named && !isPackageItem(path);
	}
	return isOwnPartPlace(kind, path) && !hasPart(zip, path);
}

/** Whether `source` names `path` in its own relationships in the package, as one of `ofKind`. */
export async function partRelatesTo(
	zip: JSZip,
	source: string,
	path: string,
	ofKind: RegExp,
): Promise<boolean> {
	const xml = await zip.file(relationshipsPartFor(source))?.async('string');
	const key = partNameKey(path);
	return [...parseRelationships(xml).values()].some(
		({ mode, target, type }) =>
			mode !== 'External' &&
			ofKind.test(type) &&
			partNameKey(resolvePartPath(source, target)) === key,
	);
}
