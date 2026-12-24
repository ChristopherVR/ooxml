// The packages of the three versions of a workbook as parts in memory, with the edits that make
// them comparable: names of parts, ids of relationships and indexes into the style part mean
// something in one file only, so each program that saves may number the same things differently.
import { buildContentTypesXml, contentTypeForPart } from '../../opc/content-types';
import { partNameKey } from '../../opc/part-names';
import {
	buildRelationshipsXml,
	isRelationshipsItem,
	type Relationship,
	relationshipSource,
	relationshipsPartFor,
} from '../../opc/relationships';
import { allocatePartName, relativePartTarget } from '../../opc/clone-part-graph';
import { sameBytes } from '../../opc/diff-packages';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { decodeXmlPartText } from '../../xml/decode';
import { xmlTagAttributes, xmlTagSpans } from '../../xml/tags';
import { SourceIndex } from '../read/source-index';

export type Parts = Map<string, Uint8Array>;
export type Three<T> = readonly [base: T, mine: T, theirs: T];

const encoder = new TextEncoder();
export const encode = (text: string): Uint8Array => encoder.encode(text);

const isPart = (name: string) => !isRelationshipsItem(name) && name !== '[Content_Types].xml';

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

/** Parts that a workbook has once: added by both versions, they are the same thing. */
const SINGLE = new Set<string>([
	RELATIONSHIP_TYPES.styles,
	RELATIONSHIP_TYPES.sharedStrings,
	RELATIONSHIP_TYPES.theme,
	RELATIONSHIP_TYPES.person,
	RELATIONSHIP_TYPES.sheetMetadata,
	RELATIONSHIP_TYPES.connections,
	RELATIONSHIP_TYPES.vbaProject,
	RELATIONSHIP_TYPES.officeDocument,
	RELATIONSHIP_TYPES.coreProperties,
	RELATIONSHIP_TYPES.extendedProperties,
	RELATIONSHIP_TYPES.customProperties,
]);

/** The name that each part of `own` has in `known`, found along the relationships of both. */
function matchParts(known: MergePackage, own: MergePackage, isSingleOnly: boolean) {
	const names = new Map<string, string>();
	const claimed = new Set<string>();
	const identities = [known, own].map((version) => {
		const ids = new Map<string, string>();
		for (const { id, part } of version.sheets()) if (part) ids.set(part, `sheet ${id}`);
		for (const { id, part } of version.tables()) ids.set(part, `table ${id}`);
		return ids;
	});
	const queue: [string, string][] = [['', '']];
	for (const [there, here] of queue) {
		const [left, right] = [[...known.targets(there)], [...own.targets(here)]];
		const pair = (accept: (a: (typeof left)[number], b: (typeof left)[number]) => boolean) => {
			for (const b of right) {
				if (names.has(b.part)) continue;
				const a = left.find(
					(item) =>
						item.rel.type === b.rel.type &&
						!claimed.has(item.part) &&
						identities[0]!.get(item.part) === identities[1]!.get(b.part) &&
						accept(item, b),
				);
				if (!a) continue;
				names.set(b.part, a.part);
				claimed.add(a.part);
				queue.push([a.part, b.part]);
			}
		};
		const isSame = (a: { part: string }, b: { part: string }) =>
			sameBytes(known.parts.get(a.part)!, own.parts.get(b.part)!);
		// A picture with other bytes is another picture, whatever its name says.
		const isMarkup = ({ part }: { part: string }) => /\.(?:xml|vml)$/iu.test(part);
		if (isSingleOnly) {
			pair((a) => SINGLE.has(a.rel.type));
			continue;
		}
		pair((a, b) => a.part === b.part && isSame(a, b));
		pair(isSame);
		pair((a, b) => a.part === b.part && a.rel.type !== RELATIONSHIP_TYPES.image);
		pair((a, b) => (isMarkup(a) && isMarkup(b)) || SINGLE.has(a.rel.type));
	}
	return names;
}

/** `own` with other part names; every relationship and content type follows. */
function withNames(own: MergePackage, names: ReadonlyMap<string, string>): MergePackage {
	const nameOf = (part: string) => names.get(part) ?? part;
	const parts: Parts = new Map();
	for (const [name, bytes] of own.parts) {
		if (name === '[Content_Types].xml') continue;
		const owner = isRelationshipsItem(name) ? relationshipSource(name) : undefined;
		if (owner === undefined) {
			parts.set(nameOf(name), bytes);
			continue;
		}
		const actual = own.source.actual(owner);
		const rels = [...own.source.rels(actual).values()].map((rel) => {
			const target = own.source.target(actual, rel);
			if (!target || (nameOf(target) === target && nameOf(actual) === actual)) return rel;
			const hash = rel.target.indexOf('#');
			return {
				...rel,
				target:
					relativePartTarget(nameOf(actual), nameOf(target)) +
					(hash < 0 ? '' : rel.target.slice(hash)),
			};
		});
		const item = actual === '' ? '_rels/.rels' : relationshipsPartFor(nameOf(actual));
		parts.set(item, encode(relationshipsXml(rels)));
	}
	parts.set(
		'[Content_Types].xml',
		contentTypes(parts.keys(), (name) => typeOf(own, names, name)),
	);
	return new MergePackage(parts);
}

const reversed = new WeakMap<ReadonlyMap<string, string>, Map<string, string>>();
function typeOf(own: MergePackage, names: ReadonlyMap<string, string>, name: string) {
	let back = reversed.get(names);
	if (!back) reversed.set(names, (back = new Map([...names].map(([from, to]) => [to, from]))));
	return contentTypeForPart(own.source.contentTypes, back.get(name) ?? name);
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

/** Gives the parts of `mine` and `theirs` the names their counterparts have in `base`. */
export function alignParts([base, mine, theirs]: Three<MergePackage>): Three<MergePackage> {
	const align = (own: MergePackage, before: readonly MergePackage[]) => {
		const names = matchParts(base, own, false);
		for (const other of before)
			for (const [from, to] of matchParts(other, own, true))
				if (!names.has(from) && !base.parts.has(to)) names.set(from, to);
		const used = new Set([...names.values()].map(partNameKey));
		const known = [base, ...before].flatMap(({ parts }) => [...parts.keys()]).map(partNameKey);
		const reserved = new Set([...known, ...used, ...[...own.parts.keys()].map(partNameKey)]);
		const taken = new Set([...known, ...used]);
		for (const name of own.parts.keys())
			if (isPart(name) && !names.has(name) && taken.has(partNameKey(name)))
				names.set(name, allocatePartName(reserved, name, partNameKey));
		return [...names].every(([from, to]) => from === to) ? own : withNames(own, names);
	};
	const left = align(mine, []);
	return [base, left, align(theirs, [left])];
}

const RELATIONSHIPS =
	/\bxmlns:([\w.-]+)\s*=\s*["'][^"']*\/officeDocument(?:\/2006)?\/relationships["']/gu;

/** Replaces relationship ids in the markup of a part. */
function patchIds(own: MergePackage, part: string, ids: ReadonlyMap<string, string>): void {
	const xml = own.raw(part) ?? '';
	const prefixes = new Set([...xml.matchAll(RELATIONSHIPS)].map(([, prefix]) => prefix));
	patchPart(own, part, (_tag, name, value) => {
		const colon = name.indexOf(':');
		return colon > 0 && prefixes.has(name.slice(0, colon)) ? ids.get(value) : undefined;
	});
}

/**
 * Gives each relationship of the workbook and of its sheets the same id in every version that has
 * it, and another id to every other one, so that the relationships of several versions can be put
 * together in one part.
 */
export function alignIds(versions: Three<MergePackage>): void {
	const owners = new Set(
		versions.flatMap((own) => [own.main, ...own.sheets().flatMap(({ part }) => part ?? [])]),
	);
	for (const owner of ['', ...owners]) {
		const bySignature = new Map<string, string>();
		const used = new Set<string>();
		let next = 1;
		for (const own of versions) {
			if (owner && !own.parts.has(owner)) continue;
			const seen = new Map<string, number>();
			const ids = new Map<string, string>();
			const rels = [...own.source.rels(owner).values()].map((rel) => {
				const target = own.source.target(owner, rel) ?? rel.target;
				const place = JSON.stringify([rel.type, rel.mode ?? '', target]);
				const count = seen.get(place) ?? 0;
				seen.set(place, count + 1);
				const signature = `${count} ${place}`;
				let id = bySignature.get(signature);
				if (id === undefined) {
					id = rel.id;
					while (used.has(id)) id = `rId${next++}`;
					used.add(id);
					bySignature.set(signature, id);
				}
				if (id !== rel.id) ids.set(rel.id, id);
				return { ...rel, id };
			});
			if (!ids.size) continue;
			if (owner) patchIds(own, owner, ids);
			own.set(owner ? relationshipsPartFor(owner) : '_rels/.rels', relationshipsXml(rels));
		}
	}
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
