// Saving the external links edited in Data > Edit Links: removed links leave the package, a changed
// source rewrites the part's relationships and an updated link rewrites its cached values. Links
// the user did not touch are carried byte for byte.
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import type { Workbook, ExternalLink, CellValue } from '../model';
import { columnLabel } from '../address';
import type { SourceIndex } from '../read/source-index';
import { RelationshipSet, type PackageWriter } from '../write/package-writer';
import { escapeAttr, escapeText } from '../write/xml-out';

const EXTERNAL_LINK_TYPE =
	'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';

/** The workbook relationship ids of links that were removed (their `externalReference` goes too). */
export function removedLinkRelIds(
	workbook: Workbook,
	source: SourceIndex | undefined,
	bookPart: string | undefined,
): Set<string> {
	const removed = new Set(workbook.dataLinks?.removedParts ?? []);
	const ids = new Set<string>();
	if (!removed.size || !source || !bookPart) return ids;
	for (const [id, rel] of source.rels(bookPart))
		if (
			rel.type === RELATIONSHIP_TYPES.externalLink &&
			removed.has(source.target(bookPart, rel) ?? '')
		)
			ids.add(id);
	return ids;
}

/** A Windows path becomes the `file:///` address Excel writes; anything else is kept. */
export function linkAddress(target: string): string {
	const text = target.trim();
	return /^(?:[A-Za-z]:[\\/]|\\\\)/.test(text) ? `file:///${text}` : text;
}

const typeCode = (value: CellValue): { t?: string; v: string } => {
	if (typeof value === 'number') return { v: String(value) };
	if (typeof value === 'boolean') return { t: 'b', v: value ? '1' : '0' };
	if (typeof value === 'string') return { t: 'str', v: value };
	return value && 'error' in value ? { t: 'e', v: value.error } : { v: '' };
};

/** The `sheetNames` and `sheetDataSet` elements for a link's cached values. */
function cacheXml(link: ExternalLink, prefix: string): { names: string; data: string } {
	const names = `<${prefix}sheetNames>${link.sheetNames
		.map((n) => `<${prefix}sheetName val="${escapeAttr(n)}"/>`)
		.join('')}</${prefix}sheetNames>`;
	const sheets = link.sheets
		.map((sheet, id) => {
			if (sheet.refreshError) return `<${prefix}sheetData sheetId="${id}" refreshError="1"/>`;
			const rows = new Map<number, [number, CellValue][]>();
			for (const [key, value] of sheet.cells) {
				const [row, col] = key.split(':').map(Number) as [number, number];
				const list = rows.get(row) ?? [];
				list.push([col, value]);
				rows.set(row, list);
			}
			const body = [...rows]
				.sort((a, b) => a[0] - b[0])
				.map(([row, cells]) => {
					const items = cells
						.sort((a, b) => a[0] - b[0])
						.map(([col, value]) => {
							const { t, v } = typeCode(value);
							const ref = `${columnLabel(col)}${row + 1}`;
							return `<${prefix}cell r="${ref}"${t ? ` t="${t}"` : ''}><${prefix}v>${escapeText(v)}</${prefix}v></${prefix}cell>`;
						})
						.join('');
					return `<${prefix}row r="${row + 1}">${items}</${prefix}row>`;
				})
				.join('');
			return `<${prefix}sheetData sheetId="${id}">${body}</${prefix}sheetData>`;
		})
		.join('');
	return { names, data: `<${prefix}sheetDataSet>${sheets}</${prefix}sheetDataSet>` };
}

function patchCache(xml: string, link: ExternalLink): string {
	const prefix = /<((?:\w+:)?)externalBook\b/.exec(xml)?.[1] ?? '';
	const { names, data } = cacheXml(link, prefix);
	const block = (tag: string) =>
		new RegExp(`<${prefix}${tag}\\b[^>]*?(?:/>|>[\\s\\S]*?</${prefix}${tag}>)`);
	let out = xml;
	out = block('sheetNames').test(out)
		? out.replace(block('sheetNames'), () => names)
		: out.replace(new RegExp(`(<${prefix}externalBook\\b[^>]*[^/]>)`), (open) => `${open}${names}`);
	out = block('sheetDataSet').test(out)
		? out.replace(block('sheetDataSet'), () => data)
		: out.replace(new RegExp(`</${prefix}externalBook>`), () => `${data}</${prefix}externalBook>`);
	return out;
}

/** Rewrites the relationships and XML of a link whose source changed. */
function patchTarget(
	writer: PackageWriter,
	source: SourceIndex,
	link: ExternalLink,
	xml: string,
): string {
	const book = /<(?:\w+:)?externalBook\b[^>]*?\b\w+:id="([^"]+)"/.exec(xml);
	const primary = book?.[1];
	const alternates = new Set(
		[...xml.matchAll(/<(?:\w+:)?(?:absoluteUrl|relativeUrl)\b[^>]*?\b\w+:id="([^"]+)"/g)].map(
			(m) => m[1] as string,
		),
	);
	const set = new RelationshipSet();
	for (const [id, rel] of source.rels(link.part)) {
		if (alternates.has(id)) continue;
		if (id === primary)
			// A source that was missing (`xlPathMissing`) is a path now.
			set.keep(id, {
				type: /xlPathMissing$/.test(rel.type) ? RELATIONSHIP_TYPES.externalLinkPath : rel.type,
				target: linkAddress(link.target),
				mode: 'External',
			});
		else set.keep(id, rel);
	}
	writer.rels(link.part, set);
	return xml.replace(/<((?:\w+:)?)alternateUrls\b[\s\S]*?<\/\1alternateUrls>/, '');
}

/** Writes the links whose target or cached values were edited; call after the carry. */
export function writeEditedLinks(
	writer: PackageWriter,
	workbook: Workbook,
	source: SourceIndex | undefined,
): void {
	for (const link of workbook.dataLinks?.externalLinks ?? []) {
		if (!link.part || !(link.targetChanged || link.cacheChanged)) continue;
		let xml = source?.text(link.part);
		if (xml === undefined || !source) continue;
		if (link.targetChanged) xml = patchTarget(writer, source, link, xml);
		if (link.cacheChanged) xml = patchCache(xml, link);
		writer.add(link.part, xml, source.contentType(link.part) ?? EXTERNAL_LINK_TYPE);
	}
}
