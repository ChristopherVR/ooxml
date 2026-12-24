// The same names for the parts, and the same ids for the relationships, that the three versions of a
// workbook share. Every program numbers both in its own way, so they are matched by what they are
// and by what uses them.
import { contentTypeForPart } from '../../opc/content-types';
import { allocatePartName, relativePartTarget } from '../../opc/clone-part-graph';
import { partNameKey } from '../../opc/part-names';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import {
	isRelationshipsItem,
	type Relationship,
	relationshipSource,
	relationshipsPartFor,
} from '../../opc/relationships';
import {
	contentTypes,
	encode,
	isPart,
	MergePackage,
	type Parts,
	patchAttributes,
	patchPart,
	relationshipsXml,
	type Three,
} from './merge-package';
import { gather } from '../../xml/merge-sequence';
import { bytesDigest, isChart, withoutCaches } from './merge-roles';

const DIAGRAM_DATA = /\/relationships\/diagramData$/u;
/** The parts of a drawing: itself, its charts and SmartArt, and the older form with notes. */
const DRAWING = /(?:\.drawing\+xml|\.drawingml\..+\+xml|\.chartex\+xml|\.vmlDrawing)$/u;
const isDrawing = (own: MergePackage, part: string): boolean =>
	DRAWING.test(own.source.contentType(part) ?? '');

const prefixesOf = (xml: string, declaration: RegExp) =>
	new Set([...xml.matchAll(declaration)].map(([, prefix]) => prefix));
const RELATIONSHIPS =
	/\bxmlns:([\w.-]+)\s*=\s*["'][^"']*\/officeDocument(?:\/2006)?\/relationships["']/gu;
const OFFICE = /\bxmlns:([\w.-]+)\s*=\s*["']urn:schemas-microsoft-com:office:office["']/gu;

/** Tells which attributes of the markup of a part name one of its relationships. */
function referencesIn(xml: string): (attribute: string) => boolean {
	const relationships = prefixesOf(xml, RELATIONSHIPS);
	const office = prefixesOf(xml, OFFICE);
	return (attribute) => {
		const colon = attribute.indexOf(':');
		if (colon <= 0) return false;
		const prefix = attribute.slice(0, colon);
		return relationships.has(prefix) || (attribute.endsWith(':relid') && office.has(prefix));
	};
}
/** SmartArt names its saved picture by a relationship of the drawing that it is in. */
const isPictureId = (tag: string, attribute: string) =>
	tag === 'dataModelExt' && attribute === 'relId';

interface Uses {
	/** The place of the first use of each relationship among all of them. */
	order: Map<string, number>;
	/** Whether nothing else in the markup may name a relationship too. */
	isCertain: boolean;
}
const usesOf = (own: MergePackage, part: string): Uses => {
	const xml = own.raw(part) ?? '';
	const isReference = referencesIn(xml);
	const rels = own.source.rels(part);
	const order = new Map<string, number>();
	let isCertain = true;
	patchAttributes(xml, (tag, name, value) => {
		if (isReference(name)) {
			if (value.includes('&')) isCertain = false;
			if (rels.has(value) && !order.has(value)) order.set(value, order.size);
		} else if (rels.has(value) && !isPictureId(tag, name)) isCertain = false;
		return undefined;
	});
	return { order, isCertain };
};

const contents = new WeakMap<Uint8Array, string>();
/** The same for parts that differ only in the ids of relationships and the saved values of charts. */
function contentOf(own: MergePackage, part: string): string {
	const bytes = own.parts.get(part)!;
	if (!isDrawing(own, part)) return bytesDigest(bytes);
	let content = contents.get(bytes);
	if (content === undefined) {
		const raw = own.raw(part)!;
		const isReference = referencesIn(raw);
		const xml = patchAttributes(raw, (tag, name) =>
			isReference(name) || isPictureId(tag, name) ? '' : undefined,
		);
		content = bytesDigest(encode(isChart(own, part) ? withoutCaches(xml) : xml));
		contents.set(bytes, content);
	}
	return content;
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

/** A part that another one names. */
interface Item {
	part: string;
	type: string;
	/** The sheet or table that it is. */
	id: string | undefined;
	/** Its place among what the markup of its owner names. */
	use: number | undefined;
	isSingle: boolean;
	content: () => string;
}
// A picture with other bytes is another picture, whatever its name says.
const isMarkup = (part: string) => /\.(?:xml|vml)$/iu.test(part);
/** What makes two parts one, the surest first. */
const STEPS: readonly ((item: Item) => readonly unknown[] | undefined)[] = [
	({ isSingle }) => (isSingle ? [] : undefined),
	({ id }) => (id === undefined ? undefined : []),
	({ use, content }) => (use === undefined ? undefined : [use, content()]),
	({ part, content }) => [part, content()],
	({ content }) => [content()],
	({ part, type }) => (type === RELATIONSHIP_TYPES.image ? undefined : [part]),
	({ part }) => (isMarkup(part) ? [] : undefined),
];

/** The name that each part of `own` has in `known`, found along the relationships of both. */
function matchParts(known: MergePackage, own: MergePackage, isSingleOnly: boolean) {
	const names = new Map<string, string>();
	const claimed = new Set<string>();
	const [there, here] = [known, own].map((version) => {
		const ids = new Map<string, string>();
		for (const { id, part } of version.sheets()) if (part) ids.set(part, `sheet ${id}`);
		for (const { id, part } of version.tables()) ids.set(part, `table ${id}`);
		return (owner: string) => {
			const order = isDrawing(version, owner) ? usesOf(version, owner).order : undefined;
			return [...version.targets(owner)].map(({ rel, part }) => ({
				part,
				type: rel.type,
				id: ids.get(part),
				use: order?.get(rel.id),
				isSingle: SINGLE.has(rel.type),
				content: () => contentOf(version, part),
			}));
		};
	}) as [(owner: string) => Item[], (owner: string) => Item[]];
	const queue: [string, string][] = [['', '']];
	for (const [owner, ownOwner] of queue) {
		const [left, right] = [there(owner), here(ownOwner)];
		for (const keyOf of isSingleOnly ? STEPS.slice(0, 1) : STEPS) {
			const byKey = new Map<string, Item[]>();
			const keyIn = (item: Item) => {
				const key = keyOf(item);
				return key && JSON.stringify([item.type, item.id, ...key]);
			};
			const seen = new Set<string>();
			for (const item of left) {
				const key = claimed.has(item.part) || seen.has(item.part) ? undefined : keyIn(item);
				if (!key) continue;
				seen.add(item.part);
				gather(byKey, key, item);
			}
			for (const list of byKey.values()) list.reverse();
			for (const item of right) {
				const key = names.has(item.part) ? undefined : keyIn(item);
				const found = key ? byKey.get(key)?.pop() : undefined;
				if (!found) continue;
				names.set(item.part, found.part);
				claimed.add(found.part);
				queue.push([found.part, item.part]);
			}
		}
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

/**
 * Gives each relationship of the workbook and of its sheets the same id in every version that has
 * it, and another id to every other one, so that the relationships of several versions can be put
 * together in one part. Those inside a drawing get the same ids too, so that a drawing whose
 * relationships a program only numbered anew is no other drawing.
 */
export function alignIds(versions: Three<MergePackage>): void {
	const owners = new Set(
		versions.flatMap((own) => [own.main, ...own.sheets().flatMap(({ part }) => part ?? [])]),
	);
	for (const owner of ['', ...owners]) {
		const idOf = sharedIds();
		for (const own of versions) {
			if (owner && !own.parts.has(owner)) continue;
			const seen = new Map<string, number>();
			const ids = new Map<string, string>();
			const rels = [...own.source.rels(owner).values()].map((rel) => {
				const place = placeOf(own, owner, rel);
				const count = seen.get(place) ?? 0;
				seen.set(place, count + 1);
				const id = idOf(`${count} ${place}`, rel.id);
				if (id !== rel.id) ids.set(rel.id, id);
				return { ...rel, id };
			});
			if (!ids.size) continue;
			if (owner) patchIds(own, owner, ids);
			own.set(owner ? relationshipsPartFor(owner) : '_rels/.rels', relationshipsXml(rels));
		}
	}
	alignDrawingIds(versions, owners);
}

/** What a relationship leads to, whatever its id. */
function placeOf(own: MergePackage, owner: string, rel: Relationship, target?: string): string {
	const part = target ?? own.source.target(owner, rel);
	const hash = rel.target.indexOf('#');
	return JSON.stringify(
		part === undefined
			? [rel.type, rel.mode ?? '', rel.target]
			: [rel.type, rel.mode ?? '', part, hash < 0 ? '' : rel.target.slice(hash)],
	);
}
/** Gives out one id for each place: the first one that a version has for it, if it is free. */
function sharedIds(): (place: string, id: string) => string {
	const known = new Map<string, string>();
	const used = new Set<string>();
	let next = 1;
	return (place, wanted) => {
		let id = known.get(place);
		if (id === undefined) {
			id = wanted;
			while (used.has(id)) id = `rId${next++}`;
			used.add(id);
			known.set(place, id);
		}
		return id;
	};
}

const withIds = (xml: string, ids: ReadonlyMap<string, string>): string => {
	const isReference = referencesIn(xml);
	return patchAttributes(xml, (_tag, name, value) =>
		isReference(name) ? ids.get(value) : undefined,
	);
};
/** Replaces relationship ids in the markup of a part. */
function patchIds(own: MergePackage, part: string, ids: ReadonlyMap<string, string>): void {
	const isReference = referencesIn(own.raw(part) ?? '');
	patchPart(own, part, (_tag, name, value) => (isReference(name) ? ids.get(value) : undefined));
}

/** The first of several equal pictures of a version for each of them, in the order of `names`. */
function equalPictures(own: MergePackage, names: Iterable<string>): Map<string, string> {
	const first = new Map<string, string>();
	const found = new Map<string, string>();
	for (const name of names) {
		const bytes = own.parts.get(name);
		const type = bytes && own.source.contentType(name);
		if (!type?.startsWith('image/')) continue;
		const content = `${type} ${bytesDigest(bytes!)}`;
		const known = first.get(content);
		if (known === undefined) first.set(content, name);
		else found.set(name, known);
	}
	return found;
}

/**
 * Some programs give each use of a picture or link a relationship, or a part, of its own, and others
 * one to all of them: here there is one. A part where an id may be named in a way that is not known
 * keeps its ids.
 */
function alignDrawingIds(versions: Three<MergePackage>, others: ReadonlySet<string>): void {
	const names = new Set(versions.flatMap(({ parts }) => [...parts.keys()]));
	const edits = versions.map(() => new Map<string, string>());
	const pictures = versions.map((own) => equalPictures(own, names));
	const linked = versions.map(() => new Set<string>());
	for (const owner of names) {
		if (others.has(owner) || !isPart(owner)) continue;
		const present = versions.filter(({ parts }) => parts.has(owner));
		if (!present.some((own) => own.source.rels(owner).size)) continue;
		if (!present.every((own) => isDrawing(own, owner) && usesOf(own, owner).isCertain)) continue;
		const idOf = sharedIds();
		versions.forEach((own, at) => {
			if (!own.parts.has(owner)) return;
			const text = (part: string) => edits[at]!.get(part) ?? own.raw(part)!;
			const ids = new Map<string, string>();
			const rels = new Map<string, Relationship>();
			let isChanged = false;
			for (const rel of own.source.rels(owner).values()) {
				const target = own.source.target(owner, rel);
				const picture = rel.type === RELATIONSHIP_TYPES.image && pictures[at]!.get(target ?? '');
				const id = idOf(placeOf(own, owner, rel, picture || target), rel.id);
				if (id !== rel.id) ids.set(rel.id, id);
				if (picture) isChanged = true;
				if (rels.has(id)) continue;
				rels.set(id, {
					...rel,
					id,
					...(picture && { target: relativePartTarget(owner, picture) }),
				});
			}
			if (!ids.size && !isChanged) return;
			edits[at]!.set(owner, withIds(text(owner), ids));
			edits[at]!.set(relationshipsPartFor(owner), relationshipsXml([...rels.values()]));
			for (const { rel, part } of own.targets(owner)) {
				if (!DIAGRAM_DATA.test(rel.type) || linked[at]!.has(part)) continue;
				linked[at]!.add(part);
				edits[at]!.set(
					part,
					patchAttributes(text(part), (tag, name, value) =>
						isPictureId(tag, name) ? ids.get(value) : undefined,
					),
				);
			}
		});
	}
	versions.forEach((own, at) => own.setAll(edits[at]!));
}
