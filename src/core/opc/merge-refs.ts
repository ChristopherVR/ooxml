// What the parts of three versions of a package name by relationship id. Every program numbers the
// relationships and names the parts of a file in its own way when it saves, so one id can mean two
// things. Here equal things get one id in all versions, different ones never share an id, and each
// element that names something carries a digest of it (`STATE`): a merge of the XML then sees that a
// chart changed, or that a slide one version removed was edited in the other.
import { MERGED, OPAQUE, STATE } from '../xml/merge-overlap-content';
import { decodeXmlPartText } from '../xml/decode';
import { NS } from '../xml/namespaces';
import { normalizeNamespaceUri } from '../xml/strict-namespace-map';
import { parseXml } from '../xml/xml';
import { digestText, linkKind, type MergePackage, type PartLink } from './merge-package';

export type Version = 0 | 1 | 2;
export const VERSIONS = [0, 1, 2] as const;

/** What a relationship id stands for in all versions. */
export interface PartRef {
	type: string;
	/** The target of an external relationship, or of one whose part is missing in the file. */
	target?: string;
	mode: PartLink['mode'];
	/** The merged part it names, by its name in the merge. */
	logical?: string;
	/** The part that is taken as it is, in one of the versions. */
	source?: { version: Version; path: string };
	/** The id of the drawing of a SmartArt, which only its data part names. */
	drawing?: string;
}

export interface GraphRules {
	/** Whether a part is merged by its content; the others are taken from one version as they are. */
	isMerged: (path: string) => boolean;
	/** Whether a merged part belongs to the part that names it, as a slide to the presentation. */
	owns: (kind: string, owner: string) => boolean;
	/** Whether an element only refers to such a part, as a custom show does to a slide. */
	isLink?: (element: Element) => boolean;
	/** Whether two versions that add a part of this name mean two parts, as with two new slides. */
	isMany: (path: string) => boolean;
	/** Whether `pair` finds every part of this name that the base has: another one is new. */
	isIdentified?: (path: string) => boolean;
	/** Pairs parts that a version saved under another name: its names to those in the base. */
	pair?: (graph: PartGraph, version: 1 | 2) => ReadonlyMap<string, string>;
}

const isRelationId = (attribute: Attr) => {
	const namespace = normalizeNamespaceUri(attribute.namespaceURI ?? '');
	return namespace === NS.r || (namespace === NS.o && attribute.localName === 'relid');
};
export const allElements = (root: Element): Element[] => [
	root,
	...Array.from(root.getElementsByTagName('*')),
];
const stateOf = (element: Element, state: string) => {
	const known = element.getAttribute(STATE);
	element.setAttribute(STATE, known ? `${known} ${state}` : state);
};

/** The attributes of an element that name relationships of its part. */
export const relationIds = (element: Element): Attr[] =>
	Array.from(element.attributes).filter((attribute) => isRelationId(attribute) && attribute.value);

export class PartGraph {
	readonly versions: readonly [MergePackage, MergePackage, MergePackage];
	readonly #rules: GraphRules;
	readonly #logicals = VERSIONS.map(() => new Map<string, string>());
	readonly #paths = VERSIONS.map(() => new Map<string, string>());
	readonly #refs = new Map<string, Map<string, PartRef>>();
	readonly #cited = VERSIONS.map(() => new Map<string, Set<string>>());
	readonly #presence = VERSIONS.map(() => new Map<string, string>());
	/** Which parts name a merged part that is not theirs, such as the slides with a link to one. */
	readonly #linked = VERSIONS.map(() => new Map<string, string[]>());
	/** What stands behind a digest, for a preview. */
	readonly #sources = new Map<string, readonly [Version, string]>();

	constructor(versions: PartGraph['versions'], rules: GraphRules) {
		this.versions = versions;
		this.#rules = rules;
		const [base, mine, theirs] = versions;
		for (const path of base.names) this.#name(0, path, path);
		for (const version of [1, 2] as const) {
			const pairs = rules.pair?.(this, version);
			for (const [path, logical] of pairs ?? []) this.#name(version, path, logical);
			for (const path of versions[version].names) {
				if (this.#logicals[version]!.has(path)) continue;
				const isTaken =
					this.#paths[version]!.has(path) || (base.has(path) && rules.isIdentified?.(path));
				// Two new parts under one name are two parts, unless they are the same.
				const isOther =
					version === 2 &&
					!base.has(path) &&
					mine.has(path) &&
					rules.isMany(path) &&
					mine.digest(path, rules.isMerged) !== theirs.digest(path, rules.isMerged);
				this.#name(version, path, isTaken || isOther ? `${path} (${version})` : path);
			}
		}
	}
	#name(version: Version, path: string, logical: string): void {
		this.#logicals[version]!.set(path, logical);
		this.#paths[version]!.set(logical, path);
	}
	/** The item that holds a merged part in a version. */
	path(version: Version, logical: string): string | undefined {
		return logical ? this.#paths[version]!.get(logical) : '';
	}
	logical(version: Version, path: string): string {
		return this.#logicals[version]!.get(path) ?? path;
	}
	/** All merged parts of the versions. */
	merged(): string[] {
		return [...new Set(this.#paths.flatMap((paths) => [...paths.keys()]))].filter((logical) =>
			this.isMerged(logical),
		);
	}
	isMerged(logical: string): boolean {
		return this.#rules.isMerged(logical.replace(/ \(\d\)$/u, ''));
	}
	readonly isMergedPath = (path: string): boolean => this.#rules.isMerged(path);
	refs(logical: string): ReadonlyMap<string, PartRef> {
		return this.#refs.get(logical) ?? new Map();
	}
	/** The relationships of a part that no id in its XML names, such as a slide's layout. */
	uncited(version: Version, logical: string): PartLink[] {
		const path = this.path(version, logical);
		if (path === undefined) return [];
		const cited = this.#cited[version]!.get(logical);
		return this.versions[version].links(path).filter(({ id }) => !cited?.has(id));
	}
	/** Remembers what a digest is of, and returns it. */
	digest(version: Version, path: string): string {
		const digest = this.#isDiagramData(version, path)
			? digestText(this.#withoutDrawing(version, path))
			: this.versions[version].digest(path, this.isMergedPath);
		if (!this.#sources.has(digest)) this.#sources.set(digest, [version, path]);
		return digest;
	}
	source(digest: string): readonly [Version, string] | undefined {
		return this.#sources.get(digest);
	}
	/** A digest of a merged part with all that belongs to it, after its ids were settled. */
	presence(version: Version, logical: string): string {
		const known = this.#presence[version]!.get(logical);
		if (known !== undefined) return known;
		const path = this.path(version, logical)!;
		this.#presence[version]!.set(logical, '');
		this.settleIds(logical);
		const own = this.uncited(version, logical).flatMap((link) =>
			link.path === undefined || !this.#rules.owns(linkKind(link.type), logical)
				? []
				: this.isMergedPath(link.path)
					? [this.presence(version, this.logical(version, link.path))]
					: [this.digest(version, link.path)],
		);
		const digest = digestText(
			JSON.stringify([
				this.versions[version].xml(path),
				own,
				(this.#linked[version]!.get(logical) ?? []).sort(),
			]),
		);
		this.#presence[version]!.set(logical, digest);
		if (!this.#sources.has(digest)) this.#sources.set(digest, [version, path]);
		return digest;
	}
	/**
	 * Settles the ids of every part; the main part is last, since what it says about the others
	 * depends on theirs.
	 */
	settle(main: string | undefined, annotate: () => void): void {
		for (const logical of this.merged()) if (logical !== main) this.settleIds(logical);
		annotate();
		if (main !== undefined) this.settleIds(main);
	}

	/** Gives the relationships of a merged part one id for each thing in all versions. */
	settleIds(logical: string): void {
		if (this.#refs.has(logical)) return;
		const ids = new Map<string, string>();
		const refs = new Map<string, PartRef>();
		this.#refs.set(logical, refs);
		for (const version of VERSIONS) {
			const path = this.path(version, logical);
			if (!path) continue;
			const pack = this.versions[version];
			const links = new Map(pack.links(path).map((link) => [link.id, link]));
			if (!links.size) {
				this.#cited[version]!.set(logical, new Set());
				continue;
			}
			const cites = allElements(pack.doc(path).documentElement).flatMap((element) =>
				relationIds(element).flatMap((attribute) => {
					const link = links.get(attribute.value);
					return link ? [{ element, attribute, link }] : [];
				}),
			);
			const drawings = new Map<string, PartLink>();
			for (const { link } of cites) {
				const drawing = links.get(this.#drawingOf(version, link) ?? '');
				if (drawing) drawings.set(link.id, drawing);
			}
			const cited = new Set([
				...cites.map(({ link }) => link.id),
				...[...drawings.values()].map(({ id }) => id),
			]);
			this.#cited[version]!.set(logical, cited);
			const names = new Map<string, string>();
			const counts = new Map<string, number>();
			for (const link of links.values()) {
				if (!cited.has(link.id)) continue;
				const ref = this.#refOf(version, link);
				const what = JSON.stringify([
					normalizeNamespaceUri(link.type),
					link.mode,
					ref.logical ?? ref.target ?? this.digest(version, link.path!),
				]);
				// A copy of a chart is a second one, although its bytes are the same.
				const count = (counts.get(what) ?? 0) + 1;
				counts.set(what, count);
				const key = `${what} ${count}`;
				let id = ids.get(key);
				if (id === undefined) {
					id = refs.has(link.id) ? freeId(refs, links) : link.id;
					ids.set(key, id);
					refs.set(id, ref);
				}
				names.set(link.id, id);
			}
			for (const [from, drawing] of drawings) {
				const ref = refs.get(names.get(from)!)!;
				ref.drawing ??= names.get(drawing.id)!;
			}
			for (const { element, attribute, link } of cites) {
				const id = names.get(link.id)!;
				if (id !== attribute.value) {
					attribute.value = id;
					pack.changed.add(path);
				}
				if (link.mode === 'External') continue;
				const states = [link, drawings.get(link.id)].flatMap((own) =>
					own?.path === undefined ? [] : [this.#state(version, logical, own, element)],
				);
				for (const state of states) stateOf(element, state);
			}
			for (const link of links.values())
				if (!cited.has(link.id) && link.path !== undefined && this.isMergedPath(link.path))
					if (!this.#rules.owns(linkKind(link.type), logical))
						this.#link(version, logical, link.path);
		}
	}
	/** Whether what an element of `owner` names belongs to that part. */
	isOwned(owner: string, link: { type: string }, element: Element): boolean {
		return this.#rules.owns(linkKind(link.type), owner) && !this.#rules.isLink?.(element);
	}
	#state(version: Version, owner: string, link: PartLink, element: Element): string {
		if (!this.isMergedPath(link.path!)) return `${OPAQUE}${this.digest(version, link.path!)}`;
		if (this.isOwned(owner, link, element))
			return `${MERGED}${this.presence(version, this.logical(version, link.path!))}`;
		this.#link(version, owner, link.path!);
		return MERGED;
	}
	#link(version: Version, owner: string, path: string): void {
		const linked = this.#linked[version]!;
		const target = this.logical(version, path);
		linked.set(target, [...(linked.get(target) ?? []), owner]);
	}
	#refOf(version: Version, link: PartLink): PartRef {
		const { type, mode, path, target } = link;
		if (path === undefined) return { type, mode, target };
		return this.isMergedPath(path)
			? { type, mode, logical: this.logical(version, path) }
			: { type, mode, source: { version, path } };
	}

	#isDiagramData(version: Version, path: string): boolean {
		return this.versions[version].type(path)?.endsWith('.diagramData+xml') ?? false;
	}
	/** The id of the drawing that Office keeps with a SmartArt, in the relationships of its slide. */
	#drawingOf(version: Version, link: PartLink): string | undefined {
		if (linkKind(link.type) !== 'diagramData' || link.path === undefined) return undefined;
		return drawingMark(this.#read(version, link.path))?.getAttribute('relId') ?? undefined;
	}
	#read(version: Version, path: string): Element {
		return parseXml(decodeXmlPartText(this.versions[version].bytes(path), true)).documentElement;
	}
	#withoutDrawing(version: Version, path: string): string {
		const text = decodeXmlPartText(this.versions[version].bytes(path), true);
		const id = drawingMark(parseXml(text).documentElement)?.getAttribute('relId');
		return id ? text.replace(`relId="${id}"`, 'relId=""') : text;
	}
}

/** Where the data of a SmartArt names its drawing. */
export const drawingMark = (root: Element): Element | undefined =>
	allElements(root).find((element) => element.localName === 'dataModelExt');

function freeId(refs: ReadonlyMap<string, unknown>, links: ReadonlyMap<string, unknown>): string {
	let next = refs.size + links.size + 1;
	while (refs.has(`rId${next}`) || links.has(`rId${next}`)) next++;
	return `rId${next}`;
}
