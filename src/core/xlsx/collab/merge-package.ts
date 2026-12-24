// The packages of the three versions of a workbook as parts in memory, with the edits that make
// them comparable: names of parts, ids of relationships and indexes into the style part mean
// something in one file only, so each program that saves may number the same things differently.
import { buildContentTypesXml } from '../../opc/content-types';
import {
	buildRelationshipsXml,
	isRelationshipsItem,
	type Relationship,
} from '../../opc/relationships';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { decodeXmlPartText } from '../../xml/decode';
import { xmlTagAttributes, xmlTagSpans } from '../../xml/tags';
import { SourceIndex } from '../read/source-index';

export type Parts = Map<string, Uint8Array>;
export type Three<T> = readonly [base: T, mine: T, theirs: T];

const encoder = new TextEncoder();
export const encode = (text: string): Uint8Array => encoder.encode(text);

export const isPart = (name: string) =>
	!isRelationshipsItem(name) && name !== '[Content_Types].xml';

export const relationshipsXml = (rels: readonly Relationship[]): string =>
	buildRelationshipsXml(new Map(rels.map((rel) => [rel.id, rel])));

/** A package whose lookups follow its parts. */
export class MergePackage {
	private index: SourceIndex | undefined;
	constructor(readonly parts: Parts) {}

	get source(): SourceIndex {
		return (this.index ??= new SourceIndex(this.parts));
	}
	get main(): string {
		const part = this.source.workbookPart();
		if (!part) throw new Error('A version has no workbook part.');
		return part;
	}
	/** The markup of a part as it is stored, so that a Strict file stays one. */
	raw(name: string): string | undefined {
		const bytes = this.parts.get(name);
		return bytes && decodeXmlPartText(bytes, true).replace(/^\uFEFF/u, '');
	}
	set(name: string, content: string | Uint8Array): void {
		this.setAll([[name, content]]);
	}
	setAll(contents: Iterable<readonly [name: string, content: string | Uint8Array]>): void {
		for (const [name, content] of contents)
			this.parts.set(name, typeof content === 'string' ? encode(content) : content);
		this.index = undefined;
	}
	/** The parts that a part names, with their relationships. */
	*targets(owner: string): Generator<{ rel: Relationship; part: string }> {
		for (const rel of this.source.rels(owner).values()) {
			const part = this.source.target(owner, rel);
			if (part && this.parts.has(part)) yield { rel, part };
		}
	}
	/** The sheets by relationship id. */
	sheets(): { id: string; relId: string; name: string; part: string | undefined }[] {
		const found: ReturnType<MergePackage['sheets']> = [];
		const rels = this.source.rels(this.main);
		for (const { tag } of xmlTagSpans(this.source.text(this.main) ?? '')) {
			if (tag.local !== 'sheet' || tag.closing) continue;
			const attributes = xmlTagAttributes(tag.attributes) ?? new Map<string, string>();
			const relId = [...attributes].find(([name]) => name.endsWith(':id'))?.[1] ?? '';
			const rel = rels.get(relId);
			found.push({
				id: attributes.get('sheetId') ?? '',
				name: attributes.get('name') ?? '',
				relId,
				part: rel && this.source.target(this.main, rel),
			});
		}
		return found;
	}
	/** The table parts of all sheets with the id of each table. */
	tables(): { id: string; part: string }[] {
		return this.sheets().flatMap(({ part }) =>
			part
				? [...this.targets(part)]
						.filter(({ rel }) => rel.type === RELATIONSHIP_TYPES.table)
						.map((item) => ({ part: item.part, id: tableId(this, item.part) }))
				: [],
		);
	}
}

/** Edits attributes of the tags of a part; `edit` returns the new raw value, or none to keep it. */
export function patchAttributes(
	xml: string,
	edit: (tag: string, attribute: string, value: string) => string | undefined,
): string {
	let out = '';
	let copied = 0;
	for (const { tag, start } of xmlTagSpans(xml)) {
		if (tag.closing || !tag.attributes.includes('=')) continue;
		const offset = start + 1 + tag.name.length;
		xmlTagAttributes(tag.attributes, (name, from, to) => {
			const quoted = tag.attributes.slice(from, to);
			const quote = quoted.at(-1)!;
			const at = quoted.indexOf(quote) + 1;
			const value = quoted.slice(at, -1);
			const next = edit(tag.local, name, value);
			if (next === undefined || next === value) return;
			out += xml.slice(copied, offset + from + at) + next;
			copied = offset + to - 1;
		});
	}
	return copied ? out + xml.slice(copied) : xml;
}

export function patchPart(
	own: MergePackage,
	part: string,
	edit: Parameters<typeof patchAttributes>[1],
): void {
	const xml = own.raw(part);
	if (xml === undefined) return;
	const next = patchAttributes(xml, edit);
	if (next !== xml) own.set(part, next);
}

function tableId(own: MergePackage, part: string): string {
	for (const { tag } of xmlTagSpans(own.source.text(part) ?? ''))
		if (tag.local === 'table') return xmlTagAttributes(tag.attributes)?.get('id') ?? '';
	return '';
}

/** A content types part that names every part on its own. */
export function contentTypes(
	names: Iterable<string>,
	typeOfPart: (name: string) => string | undefined,
): Uint8Array {
	const defaults = new Map([
		['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
		['xml', 'application/xml'],
	]);
	const overrides = new Map<string, string>();
	for (const name of names) {
		const type = isPart(name) ? typeOfPart(name) : undefined;
		if (type) overrides.set(`/${name}`, type);
	}
	return encode(buildContentTypesXml({ defaults, overrides }));
}

/** The PivotTable caches that the workbook lists, with their parts. */
export function pivotCaches(own: MergePackage): { id: string; part: string }[] {
	const rels = own.source.rels(own.main);
	const found: { id: string; part: string }[] = [];
	for (const { tag } of xmlTagSpans(own.source.text(own.main) ?? '')) {
		if (tag.local !== 'pivotCache' || tag.closing) continue;
		const attributes = xmlTagAttributes(tag.attributes) ?? new Map<string, string>();
		const rel = rels.get([...attributes].find(([name]) => name.endsWith(':id'))?.[1] ?? '');
		const part = rel && own.source.target(own.main, rel);
		if (part) found.push({ id: attributes.get('cacheId') ?? '', part });
	}
	return found;
}
