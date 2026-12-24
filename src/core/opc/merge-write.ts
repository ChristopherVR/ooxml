// Writes the merged parts as a package, and reads what one version leads to.
import JSZip from 'jszip';
import { STATE } from '../xml/merge-overlap-content';
import { buildXml, elements, parseXml } from '../xml/xml';
import { relativePartTarget } from './clone-part-graph';
import { buildContentTypesXml, contentTypeForPart } from './content-types';
import type { MergePackage, PartLink } from './merge-package';
import { allElements, type PartGraph, type Version } from './merge-refs';
import { MEDIA_TYPES_ITEM } from './part-names';
import {
	buildRelationshipsXml,
	relationshipsPartFor,
	resolvePartPath,
	type RelationshipInput,
} from './relationships';
import { ATTACHED_TOOLBARS, RIBBONS, WORD_SHORTCUTS } from './ribbon-types';
import { VBA_RELATIONSHIP_TYPES } from './vba-content-types';

/** The place in the merge of a part that no other names, or of the package. */
export const PACKAGE = '';
export const MACRO_LINKS: ReadonlySet<string> = new Set([
	...RIBBONS.keys(),
	VBA_RELATIONSHIP_TYPES.vbaProject,
	WORD_SHORTCUTS,
	ATTACHED_TOOLBARS,
]);

export interface PartOut {
	path: string;
	type: string | undefined;
	/** The item it is a plain copy of, or its content. */
	from?: readonly [Version, string];
	bytes?: Uint8Array;
	links: Map<string, RelationshipInput>;
}

const renamed = (item: JSZip.JSZipObject, name: string): JSZip.JSZipObject =>
	Object.assign(Object.create(Object.getPrototypeOf(item) as object), item, { name });

const isSameLink = (a: RelationshipInput | undefined, b: RelationshipInput) =>
	a?.type === b.type && a.target === b.target && a.mode === b.mode;
/** Whether the list of content types of a version says the right thing about all parts. */
const hasTypes = ({ types }: MergePackage, parts: ReadonlyMap<string, string | undefined>) =>
	[...parts].every(([path, type]) => !path || contentTypeForPart(types, path) === type) &&
	[...types.overrides.keys()].every((name) => parts.has(name.replace(/^\//u, '')));

/** The package of `parts`; what was not merged keeps its compressed data. */
export function writeParts(
	parts: readonly PartOut[],
	versions: PartGraph['versions'],
): Promise<Uint8Array> {
	const zip = new JSZip();
	const [, mine, theirs] = versions;
	// The item keeps its compressed data, so a large picture is not packed again.
	const take = (pack: MergePackage, from: string, path = from) => {
		zip.files[path] = renamed(pack.zip.files[from]!, path);
	};
	const known = new Map(parts.map(({ path, type }) => [path, type]));
	const typed = [theirs, mine].find((pack) => hasTypes(pack, known));
	if (typed) take(typed, MEDIA_TYPES_ITEM);
	else {
		const types = {
			defaults: new Map([...mine.types.defaults, ...theirs.types.defaults]),
			overrides: new Map<string, string>(),
		};
		for (const [path, type] of known)
			if (path && type && contentTypeForPart(types, path) !== type)
				types.overrides.set(`/${path}`, type);
		zip.file(MEDIA_TYPES_ITEM, buildContentTypesXml(types));
	}
	for (const { path, from, bytes, links } of parts) {
		if (links.size) {
			const same = [theirs, mine].find((pack) => {
				const own = pack.links(path);
				return (
					own.length === links.size && own.every((link) => isSameLink(links.get(link.id), link))
				);
			});
			if (same) take(same, relationshipsPartFor(path));
			else zip.file(relationshipsPartFor(path), buildRelationshipsXml(links));
		}
		if (bytes) zip.file(path, bytes);
		else if (from) take(versions[from[0]], from[1], path);
	}
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export function copyOf(doc: Document): Document;
export function copyOf(doc: Document | undefined): Document | undefined;
export function copyOf(doc: Document | undefined): Document | undefined {
	return doc && parseXml(buildXml(doc));
}
/** The XML of a part without the marks of the merge. */
export function writeRoot(root: Element): Uint8Array {
	const doc = copyOf(root.ownerDocument);
	for (const element of allElements(doc.documentElement)) element.removeAttribute(STATE);
	return new TextEncoder().encode(buildXml(doc));
}
export function emptied(root: Element): string {
	const doc = copyOf(root.ownerDocument);
	for (const child of elements(doc.documentElement)) doc.documentElement.removeChild(child);
	return buildXml(doc);
}

/** A relationship to `target`, in its own words where they still lead there. */
export function linkTo(
	owner: string,
	{ type, mode, target: words }: { type: string; mode: PartLink['mode']; target?: string },
	target: string | undefined,
): RelationshipInput {
	const isSame =
		target === undefined || (words !== undefined && resolvePartPath(owner, words) === target);
	return { type, mode, target: isSame ? (words ?? '') : relativePartTarget(owner, target) };
}

/** The items that the package leads to; with `isMacros`, only its macros and ribbon. */
export function reachable(pack: MergePackage, isMacros = false): Set<string> {
	const found = new Set<string>();
	const visit = (path: string, isInside: boolean) => {
		for (const link of pack.links(path)) {
			const isOwn = isInside || !isMacros || MACRO_LINKS.has(link.type);
			if (link.path === undefined || found.has(link.path)) continue;
			if (isOwn) found.add(link.path);
			// Below the main part nothing else names macros.
			if (isOwn || path === PACKAGE) visit(link.path, isOwn);
		}
	};
	visit(PACKAGE, false);
	return found;
}
