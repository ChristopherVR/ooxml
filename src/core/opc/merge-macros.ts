// The macros and custom ribbon of three saved versions of a file, as one unit: a project, its
// signatures and the ribbon, shortcuts and toolbars that call it are never mixed from two versions.
// Works on packages of every format, so each merger combines the rest of its file and then puts in
// the unit of the version this decides on.
import { sha256 } from '../digest/sha256';
import {
	chosenSide,
	describeOverlap,
	type MergeChoices,
	type MergeOverlap,
	type OverlapContent,
} from '../text/merge-overlap';
import { decodeXmlPartText } from '../xml/decode';
import { parseXml } from '../xml/xml';
import { relativePartTarget } from './clone-part-graph';
import { buildContentTypesXml, contentTypeForPart, parseContentTypes } from './content-types';
import { sameBytes } from './diff-packages';
import { MEDIA_TYPES_ITEM } from './part-names';
import {
	buildRelationshipsXml,
	nextRelationshipId,
	parseRelationships,
	relationshipSource,
	relationshipsPartFor,
	resolvePartPath,
	type RelationshipInput,
} from './relationships';
import { ATTACHED_TOOLBARS, RIBBONS, WORD_SHORTCUTS } from './ribbon-types';
import { VBA_RELATIONSHIP_TYPES } from './vba-content-types';
import { bytesReader } from './vba-edit-apply';
import { macroSnapshot, type MacroSnapshot } from './vba-merge';
import { openZip } from './zip-limits';

type Versions = readonly [base: Uint8Array, mine: Uint8Array, theirs: Uint8Array];

/** What a merge does with the macros and the custom ribbon. */
export interface MacroDecision {
	/** Why the versions cannot be combined at all: a signed package or another file format. */
	issue?: string;
	/** The version whose macros and ribbon the merged file gets ({@link withMacrosOf}). */
	source?: Uint8Array;
	/** The change to choose a version for; `isOpen` while there is no choice. */
	overlap?: MergeOverlap;
	isOpen?: boolean;
}

/** The parts a version has in the unit; Excel 4.0 macro sheets are part of the workbook instead. */
const unitParts = ({ parts, sheets }: MacroSnapshot) => {
	const own = new Set(sheets);
	return [...parts].filter((name) => !own.has(name)).sort();
};
const isMacroLink = (type: string) =>
	RIBBONS.has(type) ||
	type === VBA_RELATIONSHIP_TYPES.vbaProject ||
	type === WORD_SHORTCUTS ||
	type === ATTACHED_TOOLBARS;

/** The labels of a ribbon, and every part of the unit with its size. */
async function contentOf(bytes: Uint8Array, version: MacroSnapshot): Promise<OverlapContent> {
	const { part } = await bytesReader(bytes, {});
	const labels: string[] = [];
	const properties: string[] = [];
	for (const name of unitParts(version)) {
		const data = await part(name);
		if (!data) continue;
		// Two projects of one size differ in the digest.
		const digest = Array.from(sha256(data).subarray(0, 4), (byte) =>
			byte.toString(16).padStart(2, '0'),
		).join('');
		properties.push(
			`${name.slice(name.lastIndexOf('/') + 1)}: ${data.length} bytes (SHA-256 ${digest}\u2026)`,
		);
		if (!version.customizationParts.has(name) || !name.endsWith('.xml')) continue;
		const root = parseXml(decodeXmlPartText(data, true)).documentElement;
		for (const node of [root, ...Array.from(root.getElementsByTagName('*'))]) {
			const label = node.getAttribute('label');
			if (label) labels.push(label);
		}
	}
	if (version.signed) properties.push('signed');
	return { text: labels.join('\n'), properties };
}

/** Whether `next` lacks a project, signature, ribbon or toolbar that `before` has. */
const isRemoval = (before: MacroSnapshot, next: MacroSnapshot) =>
	Boolean(before.project && !next.project) ||
	(before.signed && !next.signed) ||
	unitParts(before).some((name) => !next.parts.has(name)) ||
	[...before.customizationBindings].some((binding) => !next.customizationBindings.has(binding));

/**
 * Decides which version's macros and ribbon a merge takes: that of the only one that changed them,
 * or the chosen one. A version that only removed them asks too, since a program that does not know
 * them drops them silently. Throws when a version has ambiguous macro relationships.
 */
export async function mergeMacros(
	versions: Versions,
	choices?: MergeChoices,
): Promise<MacroDecision> {
	const [base, mine, theirs] = (await Promise.all(versions.map(macroSnapshot))) as [
		MacroSnapshot,
		MacroSnapshot,
		MacroSnapshot,
	];
	const all = [base, mine, theirs];
	if (all.some(({ packageSigned }) => packageSigned))
		return { issue: 'Signed packages require explicit signature handling before merging.' };
	if (all.some(({ extension }) => extension !== base.extension))
		return { issue: 'The Office file format changed during editing.' };
	if (!all.some((version) => version.parts.size)) return {};
	if (mine.content === theirs.content) return { source: versions[1] };
	const changed = [mine, theirs].filter(({ content }) => content !== base.content);
	if (changed.length === 1 && !isRemoval(base, changed[0]!))
		return { source: versions[changed[0] === mine ? 1 : 2] };
	if (all.some(({ sheets }) => sheets.length))
		return { issue: 'The macro sheets cannot be combined with the other macro changes.' };
	const hasProject = all.some(({ project }) => project);
	const isRibbonOnly =
		hasProject && new Set(all.map(({ projectDigest }) => projectDigest)).size === 1;
	const overlap = describeOverlap({
		part: base.project ?? mine.project ?? theirs.project ?? unitParts(changed[0]!)[0] ?? '',
		path: 'macros',
		place: [{ kind: hasProject && !isRibbonOnly ? 'macros' : 'ribbon' }],
		content: await Promise.all(
			all.map((version, at) =>
				unitParts(version).length ? contentOf(versions[at]!, version) : undefined,
			),
		),
		source: all.map(({ content }) => content),
	});
	const side = chosenSide(choices, overlap.id);
	return side
		? { overlap, source: versions[side === 'mine' ? 1 : 2] }
		: { overlap, isOpen: true, source: versions[1] };
}

/**
 * `merged` with the macros, signatures, ribbon, shortcuts and toolbars of `source` in place of its
 * own. The parts are copied as they are. Excel 4.0 macro sheets are left alone, and so is what the
 * main part says about being macro-enabled: a project never makes a file runnable by itself.
 */
export async function withMacrosOf(merged: Uint8Array, source: Uint8Array): Promise<Uint8Array> {
	const [before, wanted] = await Promise.all([macroSnapshot(merged), macroSnapshot(source)]);
	if (before.content === wanted.content) return merged;
	const [zip, from] = await Promise.all([
		openZip(merged, { label: 'Merge' }),
		openZip(source, { label: 'Merge' }),
	]);
	const text = async (archive: typeof zip, path: string) => {
		const bytes = await archive.file(path)?.async('uint8array');
		return bytes && decodeXmlPartText(bytes, true);
	};
	const types = parseContentTypes(await text(zip, MEDIA_TYPES_ITEM));
	const wantedTypes = parseContentTypes(await text(from, MEDIA_TYPES_ITEM));

	// The package names the ribbon, the main part the project, the shortcuts and the toolbars.
	const links = async (archive: typeof zip, owner: string) =>
		new Map<string, RelationshipInput>(
			parseRelationships(await text(archive, relationshipsPartFor(owner))),
		);
	for (const [owner, sourceOwner] of [
		['', ''],
		[before.main, wanted.main],
	] as const) {
		if (owner === undefined || sourceOwner === undefined)
			throw new Error('The package has no main part.');
		const own = await links(zip, owner);
		for (const [id, link] of [...own]) if (isMacroLink(link.type)) own.delete(id);
		for (const [id, link] of await links(from, sourceOwner)) {
			if (!isMacroLink(link.type)) continue;
			const target = relativePartTarget(owner, resolvePartPath(sourceOwner, link.target));
			const free = own.has(id) ? nextRelationshipId(new Set(own.keys())) : id;
			own.set(free, { ...link, target });
		}
		zip.file(relationshipsPartFor(owner), buildRelationshipsXml(own));
	}

	const old = unitParts(before);
	for (const name of old) zip.remove(relationshipsPartFor(name));
	// A picture of the ribbon can be one of the document too.
	const used = new Set<string>();
	for (const item of Object.keys(zip.files)) {
		const owner = item.endsWith('.rels') ? relationshipSource(item) : undefined;
		if (owner !== undefined)
			for (const link of parseRelationships(await text(zip, item)).values())
				if (link.mode === 'Internal') used.add(resolvePartPath(owner, link.target));
	}
	const kept = new Set(unitParts(wanted));
	for (const name of old)
		if (!used.has(name) && !kept.has(name)) {
			zip.remove(name);
			types.overrides.delete(`/${name}`);
		}
	for (const name of kept) {
		const data = await from.file(name)!.async('uint8array');
		const present = old.includes(name) ? undefined : await zip.file(name)?.async('uint8array');
		if (present && !sameBytes(present, data)) throw new Error('A macro part has a taken name.');
		zip.file(name, data);
		const rels = await from.file(relationshipsPartFor(name))?.async('uint8array');
		if (rels) zip.file(relationshipsPartFor(name), rels);
		const type = contentTypeForPart(wantedTypes, name);
		if (type && contentTypeForPart(types, name) !== type) types.overrides.set(`/${name}`, type);
	}
	zip.file(MEDIA_TYPES_ITEM, buildContentTypesXml(types));
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
