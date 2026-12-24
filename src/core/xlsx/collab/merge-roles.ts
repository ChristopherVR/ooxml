// What a sheet or the workbook holds in parts of its own (drawings, PivotTables, slicers, links
// and so on). The merge takes such a group from one version with everything it relates to, so a
// group is compared by a digest of all its parts.
import { sha256 } from '../../digest/sha256';
import { overlapId } from '../../text/merge-overlap';
import { xmlTagAttributes, xmlTagSpans } from '../../xml/tags';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import type { Relationship } from '../../opc/relationships';
import { ATTACHED_TOOLBARS, RIBBONS } from '../../opc/ribbon-types';
import { RICH_PARTS } from '../rich-values';
import type { Worksheet } from '../model';
import { SLICER_RELATIONSHIPS } from '../slicer/read';
import { stripNoteShapes } from '../write/vml-ids';
import { sourceVmlPart } from '../write/source-rel-ids';
import { type MergePackage, pivotCaches } from './merge-package';

/** A group of parts, and the relationships of its owner that lead to them. */
export interface Role {
	rels: Relationship[];
	/** Every part that those relationships reach. */
	parts: Set<string>;
}
const emptyRole = (): Role => ({ rels: [], parts: new Set() });

const PIVOT_CHART_SOURCE = 'pivotSource';

/** Adds a relationship of `owner` to a role with everything it reaches. */
function addToRole(own: MergePackage, role: Role, owner: string, rel: Relationship): void {
	role.rels.push(rel);
	const target = own.source.target(owner, rel);
	const queue = target && own.parts.has(target) ? [target] : [];
	for (const part of queue) {
		if (role.parts.has(part)) continue;
		role.parts.add(part);
		for (const next of own.targets(part)) queue.push(next.part);
	}
}

const digests = new WeakMap<Uint8Array, string>();

/** The saved values of a chart follow from its cells and are not an edit. */
function withoutCaches(xml: string): string {
	let out = '';
	let copied = 0;
	for (const { tag, start } of xmlTagSpans(xml)) {
		if (tag.local !== 'numCache' && tag.local !== 'strCache') continue;
		if (tag.closing) copied = start;
		else out += xml.slice(copied, start);
	}
	return out + xml.slice(copied);
}

const describeRelTarget = (
	own: MergePackage,
	owner: string,
	{ id, type, mode, target }: Relationship,
) => [type, mode ?? '', own.source.target(owner, { id, type, mode, target }) ?? target].join(' ');

const REL_ATTR =
	/\b((?:[A-Za-z_][\w.-]*:)?(?:id|embed|link|dm|lo|qs|cs|blip)\s*=\s*)(?:"([^"]*)"|'([^']*)')/gu;

/** Replaces relationship id references in `xml` with canonical target descriptions so renumbering rIds alone never triggers a conflict. */
function normalizeRelIds(own: MergePackage, part: string, xml: string): string {
	const rels = own.source.rels(part);
	if (rels.size === 0) return xml;
	let out = '';
	let copied = 0;
	for (const { tag, start, end } of xmlTagSpans(xml)) {
		if (tag.closing) continue;
		const slice = xml.slice(start, end);
		const replaced = slice.replace(
			REL_ATTR,
			(match, prefix: string, dq: string | undefined, sq: string | undefined) => {
				const rawId = dq ?? sq ?? '';
				const rel = rels.get(rawId);
				if (!rel) return match;
				const quote = dq !== undefined ? '"' : "'";
				return `${prefix}${quote}${describeRelTarget(own, part, rel)}${quote}`;
			},
		);
		if (replaced !== slice) {
			out += xml.slice(copied, start) + replaced;
			copied = end;
		}
	}
	return out + xml.slice(copied);
}

function digestOf(own: MergePackage, part: string): string {
	const bytes = own.parts.get(part)!;
	let digest = digests.get(bytes);
	if (digest === undefined) {
		const isChart = /drawingml\.chart\+xml$/u.test(own.source.contentType(part) ?? '');
		if (isChart) {
			digest = overlapId(normalizeRelIds(own, part, withoutCaches(own.raw(part)!)));
		} else if (/\.(?:xml|vml)$/iu.test(part) && own.source.rels(part).size > 0) {
			digest = overlapId(normalizeRelIds(own, part, own.raw(part)!));
		} else {
			digest = bytesDigest(bytes);
		}
		digests.set(bytes, digest);
	}
	return digest;
}
const bytesDigest = (bytes: Uint8Array) => overlapId(...sha256(bytes));

const describeRel = (own: MergePackage, owner: string, rel: Relationship) =>
	describeRelTarget(own, owner, rel);

/** The same for two versions when the group and all it relates to are the same. */
export function roleDigest(
	own: MergePackage,
	owner: string,
	role: Role,
	more: readonly unknown[] = [],
): string | undefined {
	if (!role.rels.length && !more.some((item) => item !== undefined)) return undefined;
	return overlapId(
		role.rels.map((rel) => describeRel(own, owner, rel)).sort(),
		[...role.parts]
			.sort()
			.map((part) => [
				part,
				digestOf(own, part),
				[...own.source.rels(part).values()].map((rel) => describeRel(own, part, rel)).sort(),
			]),
		...more,
	);
}

/** Whether any markup of the group mentions one of the words. */
export function roleMentions(own: MergePackage, role: Role, find: (xml: string) => boolean) {
	return [...role.parts].some((part) => /\.(?:xml|vml)$/iu.test(part) && find(own.raw(part) ?? ''));
}
export const isPivotChartRole = (own: MergePackage, role: Role): boolean =>
	roleMentions(own, role, (xml) => xml.includes(PIVOT_CHART_SOURCE));

/** How the relationships of a sheet part are divided. */
export interface SheetRoles {
	drawing: Role;
	/** Notes and threads, which the save writes anew. */
	notes: Role;
	print: Role;
	other: Role;
	/** Form controls, objects and other shapes that are in the drawing and outside it. */
	isJoined: boolean;
	hasPivots: boolean;
	hasSlicers: boolean;
}

export function sheetRoles(own: MergePackage, sheet: Worksheet): SheetRoles {
	const out: SheetRoles = {
		drawing: emptyRole(),
		notes: emptyRole(),
		print: emptyRole(),
		other: emptyRole(),
		isJoined: false,
		hasPivots: false,
		hasSlicers: false,
	};
	const part = sheet.partName;
	if (!part || !own.parts.has(part)) return out;
	const vml = sourceVmlPart(own.source, part);
	const hasShapes = !!vml && stripNoteShapes(own.source.text(vml) ?? '').kept > 0;
	for (const rel of own.source.rels(part).values()) {
		if (rel.type === RELATIONSHIP_TYPES.hyperlink || rel.type === RELATIONSHIP_TYPES.table)
			continue;
		const isNote =
			rel.type === RELATIONSHIP_TYPES.comments ||
			rel.type === RELATIONSHIP_TYPES.threadedComment ||
			(!!vml && !hasShapes && own.source.target(part, rel) === vml);
		const role = isNote
			? out.notes
			: rel.type === RELATIONSHIP_TYPES.drawing
				? out.drawing
				: rel.type === RELATIONSHIP_TYPES.printerSettings
					? out.print
					: out.other;
		addToRole(own, role, part, rel);
		if (rel.type === RELATIONSHIP_TYPES.pivotTable) out.hasPivots = true;
		if (rel.type === SLICER_RELATIONSHIPS.slicer || rel.type === SLICER_RELATIONSHIPS.timeline)
			out.hasSlicers = true;
	}
	out.isJoined = hasShapes || sheet.preserved.has('oleObjects') || sheet.preserved.has('controls');
	return out;
}

/** The groups of the workbook part by the key of their entry. */
export function bookRoles(own: MergePackage): Map<string, Role> {
	const roles = new Map<string, Role>();
	const add = (key: string, owner: string, rel: Relationship) => {
		const role = roles.get(key) ?? emptyRole();
		roles.set(key, role);
		addToRole(own, role, owner, rel);
	};
	const caches = new Set(pivotCaches(own).map(({ part }) => part));
	const rich = new Set<string>(Object.values(RICH_PARTS).map(({ rel }) => rel));
	const types = RELATIONSHIP_TYPES;
	const SKIP = new Set<string>([
		types.worksheet,
		types.chartsheet,
		types.dialogsheet,
		types.xlMacrosheet,
		'http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet',
		types.styles,
		types.sharedStrings,
		types.calcChain,
		types.person,
	]);
	const KEYS: Record<string, string> = {
		[types.theme]: 'theme',
		[types.externalLink]: 'links',
		[types.connections]: 'connections',
		[types.vbaProject]: 'macros',
		[ATTACHED_TOOLBARS]: 'macros',
		[SLICER_RELATIONSHIPS.slicerCache]: 'slicers',
		[SLICER_RELATIONSHIPS.timelineCache]: 'slicers',
	};
	for (const rel of own.source.rels(own.main).values()) {
		if (SKIP.has(rel.type)) continue;
		const target = own.source.target(own.main, rel) ?? rel.target;
		const isDynamicOnly =
			rel.type === types.sheetMetadata && !hasRichMetadata(own.source.text(target) ?? '');
		if (isDynamicOnly) continue;
		const key = caches.has(target)
			? `pivotCache:${target}`
			: rich.has(rel.type) || rel.type === types.sheetMetadata
				? 'rich'
				: Object.hasOwn(KEYS, rel.type)
					? KEYS[rel.type]!
					: `part:${target}`;
		add(key, own.main, rel);
	}
	const ROOT = new Set<string>([
		types.officeDocument,
		types.coreProperties,
		types.extendedProperties,
		types.customProperties,
	]);
	for (const rel of own.source.rels('').values())
		if (!ROOT.has(rel.type))
			add(
				RIBBONS.has(rel.type) ? 'ribbon' : `root:${own.source.target('', rel) ?? rel.target}`,
				'',
				rel,
			);
	return roles;
}

/** The metadata of dynamic arrays is the same in every file and written anew. */
const hasRichMetadata = (xml: string): boolean =>
	[...xmlTagSpans(xml)].some(
		({ tag }) =>
			tag.local === 'metadataType' &&
			!tag.closing &&
			xmlTagAttributes(tag.attributes)?.get('name') !== 'XLDAPR',
	);
