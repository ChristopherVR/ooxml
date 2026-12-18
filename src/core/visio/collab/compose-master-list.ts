// The document's reference to the list of masters. It sits in parts that are shared whole (the
// document's relationships and the content types), so undoing the edit that added the first master
// takes it out of them although a collaborator's masters are still in the list.
import {
	CONTENT_TYPES,
	MASTERS_CONTENT_TYPE,
	MASTERS_TYPE,
	decoder,
	dirName,
	encoder,
	fingerprint,
	parseRelationships,
	relativeTarget,
	relsPathOf,
	resolveTarget,
	withOverrides,
} from './package';
import type { ResolvedDrawing } from './read';
import { escapeAttr } from './scan';

/**
 * Makes the document name its list of masters when it has masters; returns whether the list is to
 * be written. A part changed here counts as what the room holds (`prints`), not as a local edit.
 */
export function referMasters(
	drawing: ResolvedDrawing,
	files: Map<string, Uint8Array | string>,
	prints: Map<string, string>,
): boolean {
	const path = drawing.mastersPath;
	if (path === undefined) return false;
	const read = (name: string): string => {
		const data = files.get(name);
		return data === undefined || typeof data === 'string' ? (data ?? '') : decoder.decode(data);
	};
	const root = parseRelationships(read('_rels/.rels')).find((r) => r.type.endsWith('/document'));
	if (!root) return true;
	const documentPath = resolveTarget('', root.target);
	const relsPath = relsPathOf(documentPath);
	const text = read(relsPath);
	const rels = parseRelationships(text);
	if (rels.some((r) => r.type.endsWith('/masters'))) return true;
	if (!drawing.masters.length) return false;
	const put = (name: string, value: string): void => {
		const data = encoder.encode(value);
		files.set(name, data);
		prints.set(name, fingerprint(data));
	};
	let id = 'rIdMasters';
	while (rels.some((r) => r.id === id)) id += '_';
	const target = escapeAttr(relativeTarget(dirName(documentPath), path));
	const close = text.lastIndexOf('</');
	if (close >= 0)
		put(
			relsPath,
			`${text.slice(0, close)}<Relationship Id="${id}" Type="${MASTERS_TYPE}" Target="${target}"/>${text.slice(close)}`,
		);
	const types = read(CONTENT_TYPES);
	if (types && !types.includes(`/${path}`))
		put(CONTENT_TYPES, withOverrides(types, MASTERS_CONTENT_TYPE, [path]));
	return true;
}
