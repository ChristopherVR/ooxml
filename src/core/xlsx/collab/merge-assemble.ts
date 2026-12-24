// Builds the package that the merged workbook is saved from. Each group of parts comes from the
// version whose entry the merge took, so a chart or a cache is never put together from two.
import { snapshotEqual } from '../../collab/merge-values';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import { type Relationship, relationshipsPartFor } from '../../opc/relationships';
import { sameBytes } from '../../opc/diff-packages';
import { NS, elements, parseXml } from '../../xml/index';
import { selfContainedXml } from '../read/xml-util';
import {
	BOOK_ATTRIBUTES,
	BOOK_CHILDREN,
	type Entries,
	parseKey,
	sheetKey,
	type VersionEntries,
} from './merge-entries';
import { contentTypes, encode, MergePackage, type Parts, relationshipsXml } from './merge-package';
import type { Role } from './merge-roles';
import { joinTopLevel, setChild, stylesPart, topLevel } from './merge-styles';
import { isRecord } from './schema';
import { attrs, escapeAttr } from '../write/xml-out';

export type VersionList = readonly [VersionEntries, VersionEntries, VersionEntries];

/** The newest version for which something holds, the stored one first. */
const latestWith = (versions: VersionList, test: (version: VersionEntries) => boolean) =>
	[versions[2], versions[1], versions[0]].find(test);

/** The version that has what the merge took at a key; the stored one first. */
export function versionOf(
	versions: VersionList,
	merged: Entries,
	key: string,
): VersionEntries | undefined {
	const value = merged.get(key);
	return latestWith(versions, ({ entries }) => snapshotEqual(entries.get(key), value));
}

/** The version with exactly the notes that the merge took in a sheet, if there is one. */
function versionOfNotes(versions: VersionList, merged: Entries, id: string) {
	const notesOf = (entries: Entries) =>
		new Map(
			[...entries].filter(([key]) => {
				const { id: own, kind, name } = parseKey(key);
				return (
					own === id && (kind === 'notes' || (kind === 'props' && name === 'threadedCommentsXml'))
				);
			}),
		);
	const wanted = notesOf(merged);
	return latestWith(
		versions,
		({ entries, sheets }) => sheets.has(id) && snapshotEqual(notesOf(entries), wanted),
	);
}

export class PackageAssembly {
	private readonly parts: Parts = new Map();
	private readonly types = new Map<string, string>();
	/** Parts that two groups need in different versions. */
	readonly clashes: string[] = [];

	constructor(
		private readonly versions: VersionList,
		private readonly merged: Entries,
	) {}

	private put(version: VersionEntries, part: string, bytes = version.own.parts.get(part)): void {
		if (!bytes) return;
		const known = this.parts.get(part);
		if (known && !sameBytes(known, bytes)) {
			this.clashes.push(`${part}: two versions of the part are needed`);
			return;
		}
		this.parts.set(part, bytes);
		const type = version.own.source.contentType(part);
		if (type) this.types.set(part, type);
	}

	/** Copies everything that a group reaches. */
	private role(version: VersionEntries, role: Role): readonly Relationship[] {
		for (const part of role.parts) {
			this.put(version, part);
			const rels = version.own.source.actual(relationshipsPartFor(part));
			if (version.own.parts.has(rels)) this.put(version, rels);
		}
		return role.rels;
	}

	private relationships(owner: string, rels: readonly Relationship[]): void {
		const byId = new Map(rels.map((rel) => [rel.id, rel]));
		if (byId.size)
			this.parts.set(
				owner ? relationshipsPartFor(owner) : '_rels/.rels',
				encode(relationshipsXml([...byId.values()])),
			);
	}

	private sheet(id: string): void {
		const { versions, merged } = this;
		const from = (name: string) => {
			const version = versionOf(versions, merged, sheetKey(id, 'role', name));
			return version?.sheets.has(id) ? version : undefined;
		};
		const self = merged.get(sheetKey(id, 'self', ''));
		const part = isRecord(self) && typeof self.part === 'string' ? self.part : undefined;
		const other = from('other');
		if (!part || !other?.own.parts.has(part)) return;
		const drawing = from('drawing');
		const print = from('print');
		const notes = versionOfNotes(versions, merged, id);
		const rolesOf = (version: VersionEntries) => version.sheets.get(id)!.roles;
		const rels = [
			...this.role(other, rolesOf(other).other),
			...(drawing ? this.role(drawing, rolesOf(drawing).drawing) : []),
			...(print ? this.role(print, rolesOf(print).print) : []),
			...(notes ? this.role(notes, rolesOf(notes).notes) : []),
		];
		for (const key of merged.keys()) {
			if (!key.startsWith(sheetKey(id, 'tables', ''))) continue;
			const version =
				versionOf(versions, merged, key) ??
				latestWith(versions, ({ entries }) => entries.has(key))!;
			const table = version.entries.get(key);
			const tablePart = isRecord(table) ? table.partName : undefined;
			if (typeof tablePart !== 'string' || !version.own.parts.has(tablePart)) continue;
			this.role(version, {
				rels: [],
				parts: new Set([
					tablePart,
					...[...version.own.targets(tablePart)].map((item) => item.part),
				]),
			});
		}
		const isSame = [drawing, notes].every((version) => !version || version === other);
		let bytes: Uint8Array | undefined;
		if (!isSame) {
			const root = topLevel(other.own.raw(part)!);
			const point = (local: string, type: string, own: readonly Relationship[] | undefined) => {
				const rel = own?.find((item) => item.type === type);
				if (rel)
					setChild(root, local, `<${local} xmlns:r="${NS.r}" r:id="${escapeAttr(rel.id)}"/>`, []);
				else setChild(root, local, undefined);
			};
			point('drawing', RELATIONSHIP_TYPES.drawing, drawing && rolesOf(drawing).drawing.rels);
			// Shapes that are no notes are in the group of the other parts, with their own drawing.
			if (!rolesOf(other).isJoined)
				point('legacyDrawing', RELATIONSHIP_TYPES.vmlDrawing, notes && rolesOf(notes).notes.rels);
			bytes = encode(joinTopLevel(root));
		}
		this.put(other, part, bytes);
		this.relationships(part, rels);
	}

	/** Everybody whom a comment of any version names. */
	private persons(): Relationship | undefined {
		const type = RELATIONSHIP_TYPES.person;
		const found = [...this.versions].reverse().flatMap((version) => {
			const { source, main } = version.own;
			const rel = [...source.rels(main).values()].find((item) => item.type === type);
			const part = rel && source.target(main, rel);
			const xml = part && source.text(part);
			return rel && part && xml ? [{ version, rel, part, xml }] : [];
		});
		const [first, ...others] = found;
		if (!first) return undefined;
		const root = topLevel(first.xml);
		const idOf = (xml: string) => parseXml(xml).documentElement.getAttribute('id');
		const peopleOf = (xml: string) => elements(parseXml(xml).documentElement).map(selfContainedXml);
		root.children = peopleOf(first.xml).map((xml) => ({ local: 'person', xml }));
		const known = new Set(root.children.map(({ xml }) => idOf(xml)));
		for (const xml of others.flatMap((other) => peopleOf(other.xml))) {
			if (known.has(idOf(xml))) continue;
			known.add(idOf(xml));
			root.children.push({ local: 'person', xml });
		}
		this.put(first.version, first.part, encode(joinTopLevel(root)));
		return first.rel;
	}

	private styles(): Relationship | undefined {
		const version = latestWith(this.versions, ({ own }) => !!stylesPart(own));
		const part = version && stylesPart(version.own);
		if (!version || !part) return undefined;
		const root = topLevel(version.own.raw(part)!);
		const all = (prefix: string) =>
			[...this.merged].flatMap(([key, value]) =>
				key.startsWith(prefix) && typeof value === 'string' ? [value] : [],
			);
		const named = (name: string) =>
			this.merged.get(`book/tableStyles:${name}`) as string | undefined;
		const tableStyles = all('book/tableStyle:');
		setChild(
			root,
			'tableStyles',
			`<tableStyles xmlns="${NS.x}"${attrs({
				count: tableStyles.length,
				defaultTableStyle: named('defaultTableStyle'),
				defaultPivotStyle: named('defaultPivotStyle'),
			})}>${tableStyles.join('')}</tableStyles>`,
		);
		setChild(root, 'colors', this.merged.get('book/styles:colors') as string | undefined);
		const extensions = all('book/styles:ext:');
		setChild(
			root,
			'extLst',
			extensions.length ? `<extLst xmlns="${NS.x}">${extensions.join('')}</extLst>` : undefined,
		);
		this.put(version, part, encode(joinTopLevel(root)));
		const { source, main } = version.own;
		return [...source.rels(main).values()].find((rel) => rel.type === RELATIONSHIP_TYPES.styles);
	}

	/** The workbook part as the template of the save, which writes sheets and names anew. */
	private workbook(names: readonly { id: string; name: string }[]): void {
		const { versions, merged } = this;
		const latest = versions[2];
		const root = topLevel(latest.own.raw(latest.own.main)!);
		root.children = [];
		const add = (local: string, xml: string | undefined) =>
			xml && root.children.push({ local, xml });
		const childOf = (version: VersionEntries | undefined, local: string) => {
			const xml = version?.own.source.text(version.own.main);
			const node =
				xml && elements(parseXml(xml).documentElement).find((item) => item.localName === local);
			return node ? selfContainedXml(node) : undefined;
		};
		const tag = (local: string, attributes: string, content = '') =>
			`<${local} xmlns="${NS.x}" xmlns:r="${NS.r}"${attributes}>${content}</${local}>`;
		for (const local of BOOK_CHILDREN) add(local, merged.get(`book/xml:${local}`) as string);
		for (const local of Object.keys(BOOK_ATTRIBUTES)) {
			const value = merged.get(`book/xml:${local}`);
			if (isRecord(value)) add(local, tag(local, attrs(value as Record<string, string>)));
		}
		// The writer reads from the previous list of sheets what was renamed or removed since.
		add(
			'sheets',
			tag(
				'sheets',
				'',
				names
					.map(({ id, name }, at) => `<sheet${attrs({ name, sheetId: id })} r:id="sheet${at}"/>`)
					.join(''),
			),
		);
		add(
			'externalReferences',
			childOf(versionOf(versions, merged, 'book/links'), 'externalReferences'),
		);
		const caches = [...merged.keys()].flatMap((key) => {
			if (!key.startsWith('book/pivotCache:')) return [];
			const version = versionOf(versions, merged, key)!;
			const rel = version.bookRoles.get(key.slice('book/'.length))!.rels[0]!;
			const list = childOf(version, 'pivotCaches');
			const own = elements(parseXml(list!).documentElement).find(
				(node) => node.getAttributeNS(NS.r, 'id') === rel.id,
			);
			return own ? [selfContainedXml(own)] : [];
		});
		if (caches.length) add('pivotCaches', tag('pivotCaches', '', caches.join('')));
		const extensions = [...merged].flatMap(([key, value]) =>
			key.startsWith('book/ext:') ? [value as string] : [],
		);
		const slicers = versionOf(versions, merged, 'book/slicers');
		const lists = merged.has('book/slicers') ? childOf(slicers, 'extLst') : undefined;
		for (const node of lists ? elements(parseXml(lists).documentElement) : []) {
			const xml = selfContainedXml(node);
			if (!slicers!.entries.has(`book/ext:${node.getAttribute('uri') ?? ''}`)) extensions.push(xml);
		}
		if (extensions.length) add('extLst', tag('extLst', '', extensions.join('')));
		this.put(latest, latest.own.main, encode(joinTopLevel(root)));
	}

	/** The package for the sheets in `names`, in this order. */
	build(names: readonly { id: string; name: string }[]): MergePackage {
		const { versions, merged } = this;
		const latest = versions[2];
		const { main } = latest.own;
		for (const { id } of names) this.sheet(id);
		const book: Relationship[] = [];
		const package_: Relationship[] = [];
		for (const key of merged.keys()) {
			if (!key.startsWith('book/')) continue;
			const name = key.slice('book/'.length);
			const role = versionOf(versions, merged, key)?.bookRoles.get(name);
			if (!role) continue;
			const isRoot = name === 'ribbon' || name.startsWith('root:');
			(isRoot ? package_ : book).push(...this.role(versionOf(versions, merged, key)!, role));
		}
		for (const rel of [this.styles(), this.persons()]) if (rel) book.push(rel);
		this.workbook(names);
		const sheetRels = names.flatMap(({ id }, at): Relationship[] => {
			const version = latestWith(versions, ({ sheets }) => sheets.has(id))!;
			const own = version.own.sheets().find((sheet) => sheet.id === id);
			const rel = own && version.own.source.rels(version.own.main).get(own.relId);
			return rel ? [{ ...rel, id: `sheet${at}` }] : [];
		});
		this.relationships(main, [...sheetRels, ...book]);
		for (const rel of latest.own.source.rels('').values()) {
			const isOwn = (
				[
					RELATIONSHIP_TYPES.officeDocument,
					RELATIONSHIP_TYPES.coreProperties,
					RELATIONSHIP_TYPES.extendedProperties,
					RELATIONSHIP_TYPES.customProperties,
				] as string[]
			).includes(rel.type);
			const target = isOwn ? latest.own.source.target('', rel) : undefined;
			if (!target) continue;
			package_.unshift(rel);
			if (target !== main) this.put(latest, target);
		}
		this.relationships('', package_);
		this.parts.set(
			'[Content_Types].xml',
			contentTypes(this.parts.keys(), (part) => this.types.get(part)),
		);
		return new MergePackage(this.parts);
	}
}
