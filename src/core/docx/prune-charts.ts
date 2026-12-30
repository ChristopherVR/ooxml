// A chart's data can still be read from its embedded workbook after its drawing disappears.
// Follow just the chart relationships released by this save. A workbook or style can have
// other owners, even though Word normally gives each chart its own set.
import type JSZip from 'jszip';
import {
	buildRelationshipsXml,
	isPartName,
	isRelationshipsItem,
	parseRelationshipsPart,
	partNameKey,
	RELATIONSHIP_TYPES,
	relationshipsPartFor,
	relationshipSource,
	resolvePartPath,
	type Relationship,
} from '../opc/index';
import { removeMediaParts } from './prune-media';
import { getR, parseXml } from './xml';

const strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const chartLinks = new Set([
	RELATIONSHIP_TYPES.chart,
	strict + '/chart',
	'http://schemas.microsoft.com/office/2014/relationships/chartEx',
]);
const chartChildren = new Set([
	RELATIONSHIP_TYPES.package,
	strict + '/package',
	'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
	'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
]);

export const isChartLink = (rel: Relationship): boolean =>
	rel.mode === 'Internal' && chartLinks.has(rel.type);

/** A name or bookmark can have the same value as an unused chart relationship id. */
export function chartReferences(xml: string): Set<string> | undefined {
	const ids = new Set<string>();
	if (!xml) return ids;
	try {
		for (const chart of Array.from(parseXml(xml).getElementsByTagNameNS('*', 'chart'))) {
			const id = getR(chart, 'id') ?? chart.getAttributeNS(strict, 'id');
			if (id) ids.add(id);
		}
		return ids;
	} catch {
		return undefined;
	}
}

/** `released` records the old target of each id no longer cited, by relationships part. */
export async function pruneReleasedCharts(
	zip: JSZip,
	released: ReadonlyMap<string, ReadonlyMap<string, string>>,
): Promise<void> {
	const names = new Map<string, string>();
	const owners = new Map<string, Set<string>>();
	const children = new Map<string, string[]>();
	const changes = new Map<string, string>();
	for (const [name, file] of Object.entries(zip.files)) {
		if (file.dir) continue;
		const key = partNameKey(name);
		if (names.has(key)) return;
		names.set(key, name);
		if (!isRelationshipsItem(name)) continue;
		const owner = relationshipSource(name);
		if (owner === undefined) return;
		let links: Relationship[];
		try {
			links = parseRelationshipsPart(await file.async('string'));
		} catch {
			// An unreadable part could be another owner. Leave every link and part in place.
			return;
		}
		const source = partNameKey(owner);
		const kept = new Map<string, Relationship>();
		for (const rel of links) {
			if (rel.mode === 'Internal') {
				const target = partNameKey(resolvePartPath(owner, rel.target.split('#', 1)[0]!));
				if (isChartLink(rel) && released.get(name)?.get(rel.id) === target) continue;
				const incoming = owners.get(target) ?? new Set<string>();
				incoming.add(source);
				owners.set(target, incoming);
				if (chartChildren.has(rel.type)) {
					const parts = children.get(source) ?? [];
					parts.push(target);
					children.set(source, parts);
				}
			}
			kept.set(rel.id, rel);
		}
		if (kept.size !== links.length) changes.set(name, buildRelationshipsXml(kept));
	}

	const charts = new Set<string>();
	for (const links of released.values())
		for (const target of links.values())
			if (
				isPartName(target) &&
				!isRelationshipsItem(target) &&
				names.has(target) &&
				!owners.has(target)
			)
				charts.add(target);

	const remove = new Set<string>();
	for (const chart of charts) {
		remove.add(names.get(chart)!);
		const rels = names.get(relationshipsPartFor(chart));
		if (rels) remove.add(rels);
		for (const child of children.get(chart) ?? []) {
			const name = names.get(child);
			if (
				name &&
				isPartName(child) &&
				!isRelationshipsItem(child) &&
				!names.has(relationshipsPartFor(child)) &&
				[...owners.get(child)!].every((owner) => charts.has(owner))
			)
				remove.add(name);
		}
	}
	for (const [name, xml] of changes) zip.file(name, xml);
	await removeMediaParts(zip, remove);
}
