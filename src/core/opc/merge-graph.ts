// Merges three versions of a Word or PowerPoint package part by part, from the package's own
// relationships down: parts with known XML are merged by content, all others (a chart with its
// workbook, a picture, a theme) are taken from one version with everything they lead to. The merged
// file gets relationships and part names of its own, so nothing in it leads nowhere.
import {
	chosenSide,
	describeOverlap,
	type MergeChoices,
	type MergeOverlap,
	type MergeOverlapStep,
	type MergeSide,
} from '../text/merge-overlap';
import { decodeXmlPartText } from '../xml/decode';
import { STATE } from '../xml/merge-overlap-content';
import { overlapNamer } from '../xml/merge-overlaps';
import { mergeXmlThreeWay } from '../xml/merge-three-way';
import { buildXml, parseXml } from '../xml/xml';
import { allocatePartName } from './clone-part-graph';
import { partNameKey } from './part-names';
import { sameBytes } from './diff-packages';
import { describePart, type MergeFormat } from './merge-formats';
import { linkKind, type PartLink } from './merge-package';
import {
	VERSIONS,
	allElements,
	drawingMark,
	relationIds,
	type PartGraph,
	type PartRef,
	type Version,
} from './merge-refs';
import {
	MACRO_LINKS,
	PACKAGE,
	copyOf,
	emptied,
	linkTo,
	reachable,
	writeParts,
	writeRoot,
	type PartOut,
} from './merge-write';

/** A part that one version has at a place. */
type Entry = { version: Version; path: string; logical?: string } | undefined;

/** One attempt to merge the packages, with the choices made so far. */
export class MergeRun {
	readonly graph: PartGraph;
	readonly choices: MergeChoices | undefined;
	readonly overlaps: MergeOverlap[] = [];
	readonly issues: string[] = [];
	/** Merged parts with a fault that no version has. */
	readonly faulty = new Set<string>();
	/** The XML of the merged parts so far, by their names in the merge. */
	readonly roots = new Map<string, Element>();
	readonly #format: MergeFormat;
	readonly #coarse: ReadonlySet<string>;
	readonly #out = new Map<string, PartOut>();
	/** The items of the merged file by their part names, with what each is for. */
	readonly #taken = new Map<string, string>();
	readonly #names = new Map<string, string>();
	readonly #combined = new Set<string>();
	readonly #kept = new Set<string>();
	/** Some text still waits for a choice, so what the merged file will name is not known. */
	hasOpenText = false;

	constructor(
		graph: PartGraph,
		format: MergeFormat,
		choices: MergeChoices | undefined,
		coarse: ReadonlySet<string>,
	) {
		this.graph = graph;
		this.#format = format;
		this.choices = choices;
		this.#coarse = coarse;
	}

	get isOpen(): boolean {
		return this.issues.length > 0;
	}

	run(): void {
		const { graph } = this;
		const reached = graph.versions.map((pack) => reachable(pack));
		for (const macros of graph.versions.map((pack) => reachable(pack, true)))
			for (const path of macros) this.#taken.set(partNameKey(path), 'macros');
		for (const version of [2, 1, 0] as const)
			for (const logical of graph.merged()) {
				const path = graph.path(version, logical);
				if (path && !this.#names.has(logical))
					this.#names.set(logical, this.#allocate(path, logical));
			}
		this.#mergePart(PACKAGE);
		const loose = new Set(
			graph.versions.flatMap((pack, version) =>
				pack.names
					.filter((path) => !reached[version]!.has(path))
					.map((path) => graph.logical(version as Version, path)),
			),
		);
		for (const logical of loose) this.#kept.add(logical);
		for (const logical of [...loose].sort()) {
			if (graph.versions.some((_, v) => reached[v]!.has(graph.path(v as Version, logical) ?? '')))
				continue;
			const entries = VERSIONS.map((version) => this.#entry(version, graph.path(version, logical)));
			this.#emit(this.#decide(entries, () => this.#format.place(logical, PACKAGE, this)));
		}
		if (this.isOpen) return;
		for (const logical of this.#combined) {
			const known = new Set(
				VERSIONS.flatMap((version) => {
					const path = graph.path(version, logical);
					return path
						? (this.#format.faults?.(logical, graph.versions[version].doc(path).documentElement) ??
								[])
						: [];
				}),
			);
			for (const fault of this.#format.faults?.(logical, this.roots.get(logical)!) ?? [])
				if (!known.has(fault)) this.#fail(logical, fault);
		}
	}

	/** The item to show for a merged part: that of this device, if there is one. */
	shownPath(logical: string): string {
		return ([1, 0, 2] as const).map((at) => this.graph.path(at, logical)).find((path) => path)!;
	}
	/** What an attribute names: the content of a part, in place of a relationship id. */
	describe(logical: string, attribute: Attr): string | undefined {
		const element = attribute.ownerElement!;
		const refs = this.graph.refs(logical);
		const states = element.getAttribute(STATE)?.split(' ') ?? [];
		let at = 0;
		for (const { name, value } of relationIds(element)) {
			const ref = refs.get(value);
			if (ref?.target !== undefined) {
				if (name === attribute.name) return ref.target;
				continue;
			}
			const digest = states[at]?.slice(2);
			at += ref?.drawing === undefined ? 1 : 2;
			if (name !== attribute.name || !digest) continue;
			const source = this.graph.source(digest);
			if (!source) return undefined;
			const [version, path] = source;
			const { text, properties } = describePart(this.graph.versions[version], path, digest);
			return [properties[0], text].filter(Boolean).join(': ');
		}
		return undefined;
	}

	#fail(logical: string, fault: string): void {
		this.issues.push(`${logical}: the versions do not fit together, ${fault}`);
		this.faulty.add(logical);
	}
	#allocate(path: string, use: string): string {
		const key = partNameKey(path);
		const known = this.#taken.get(key);
		if (known === undefined || known === use) {
			this.#taken.set(key, use);
			return path;
		}
		const names = new Set(this.#taken.keys());
		const free = allocatePartName(names, path, partNameKey);
		this.#taken.set(partNameKey(free), use);
		return free;
	}

	/** Takes the change of one version, or asks: whose part it is, or that there is none. */
	#decide(entries: readonly Entry[], place: () => MergeOverlapStep[], isReference = false): Entry {
		const { graph } = this;
		const [base, mine, theirs] = entries;
		const digests = entries.map(
			(entry) =>
				entry &&
				(entry.logical === undefined
					? graph.digest(entry.version, entry.path)
					: isReference
						? entry.logical
						: graph.presence(entry.version, entry.logical)),
		);
		const some = mine ?? theirs ?? base;
		if (some && this.#format.isKept?.(some.path)) return some;
		const isOne = mine?.logical !== undefined && mine.logical === theirs?.logical;
		if (isOne || digests[1] === digests[2] || digests[0] === digests[2]) return mine;
		if (digests[0] === digests[1]) return theirs;
		if (!base && !(mine && theirs)) return mine ?? theirs;
		const settled = this.#format.settled?.(
			(mine ?? theirs)!.path,
			entries.map((entry) => entry && graph.versions[entry.version].bytes(entry.path)),
		);
		if (settled !== undefined) return entries[settled];
		const part = (mine ?? base ?? theirs)!;
		const overlap = describeOverlap({
			part: part.path,
			path: 'part',
			place: place(),
			content: entries.map(
				(entry, at) =>
					entry && describePart(graph.versions[entry.version], entry.path, digests[at]!),
			),
			source: digests,
		});
		this.#ask([overlap]);
		const side = chosenSide(this.choices, overlap.id);
		if (!side) this.issues.push(`${part.path}: both versions changed the same part`);
		return side ? entries[side === 'mine' ? 1 : 2] : (mine ?? theirs);
	}
	#ask(overlaps: readonly MergeOverlap[]): void {
		// A theme that two parts name is one choice.
		for (const overlap of overlaps)
			if (!this.overlaps.some(({ id }) => id === overlap.id)) this.overlaps.push(overlap);
	}

	/** Asks about something that `finish` cannot settle; undefined until there is a choice for it. */
	choose(overlap: MergeOverlap, issue: string): MergeSide | undefined {
		this.#ask([overlap]);
		const side = chosenSide(this.choices, overlap.id);
		if (!side) this.issues.push(issue);
		return side;
	}

	#entry(version: Version, path: string | undefined): Entry {
		if (path === undefined) return undefined;
		return this.graph.isMergedPath(path)
			? { version, path, logical: this.graph.logical(version, path) }
			: { version, path };
	}
	/** Puts a part in the merged file and returns its name there. */
	#emit(entry: Entry): string | undefined {
		if (!entry) return undefined;
		return entry.logical === undefined
			? this.#copy(entry.version, entry.path)
			: this.#mergePart(entry.logical);
	}

	/** Takes a part as it is, with everything it names. */
	#copy(version: Version, path: string, drawing?: string): string {
		const pack = this.graph.versions[version];
		const use = `${path} ${this.graph.digest(version, path)} ${drawing ?? ''}`;
		const known = this.#names.get(use);
		if (known) return known;
		const name = this.#allocate(path, use);
		this.#names.set(use, name);
		const part: PartOut = {
			path: name,
			type: pack.type(path),
			from: [version, path],
			links: new Map(),
		};
		this.#out.set(name, part);
		if (drawing !== undefined) {
			const doc = parseXml(decodeXmlPartText(pack.bytes(path), true));
			const mark = drawingMark(doc.documentElement);
			if (mark && mark.getAttribute('relId') !== drawing) {
				mark.setAttribute('relId', drawing);
				part.bytes = new TextEncoder().encode(buildXml(doc));
			}
		}
		for (const link of pack.links(path)) {
			const target =
				link.path === undefined
					? undefined
					: this.graph.isMergedPath(link.path)
						? this.#names.get(this.graph.logical(version, link.path))
						: this.#copy(version, link.path);
			part.links.set(link.id, linkTo(name, link, target));
		}
		return name;
	}

	/** Merges a part by its content and then the parts it names. */
	#mergePart(logical: string): string {
		const { graph } = this;
		const name = logical ? this.#names.get(logical)! : '';
		if (this.#out.has(name)) return name;
		const paths = VERSIONS.map((version) => graph.path(version, logical));
		const type = [2, 1, 0]
			.map((at) => paths[at] && graph.versions[at as Version].type(paths[at]!))
			.find((found) => found);
		const part: PartOut = { path: name, type: type || undefined, links: new Map() };
		this.#out.set(name, part);
		if (logical) this.#mergeContent(logical, part, paths);
		const refs = graph.refs(logical);
		const root = this.roots.get(logical);
		const citesOf = (from: Element | undefined) =>
			(from ? allElements(from) : []).flatMap((element) =>
				relationIds(element).flatMap(({ value }) => {
					const ref = refs.get(value);
					return ref ? [{ element, id: value, ref }] : [];
				}),
			);
		let cites = citesOf(root);
		const owned = cites.flatMap(({ element, ref }) =>
			ref.logical !== undefined && graph.isOwned(logical, ref, element) ? [ref.logical] : [],
		);
		for (const child of owned) this.#kept.add(child);
		const isThere = (ref: PartRef) => ref.logical === undefined || this.#kept.has(ref.logical);
		if (!cites.every(({ ref }) => isThere(ref))) {
			const copy = copyOf(root!.ownerDocument).documentElement;
			for (const { element, id, ref } of citesOf(copy))
				if (!isThere(ref) && !this.#format.unlink?.(element))
					this.#fail(logical, `relationship ${id} leads to a part that is gone`);
			this.roots.set(logical, copy);
			part.bytes = writeRoot(copy);
			cites = citesOf(copy).filter(({ ref }) => isThere(ref));
		}
		for (const { id } of cites) this.#cite(part, id, refs);
		for (const child of owned) this.#mergePart(child);
		this.#mergeLinks(logical, part);
		return name;
	}
	#cite(part: PartOut, id: string, refs: ReadonlyMap<string, PartRef>): void {
		const ref = refs.get(id);
		if (!ref || part.links.has(id)) return;
		const { source, drawing } = ref;
		const target =
			ref.logical === undefined
				? source && this.#copy(source.version, source.path, drawing)
				: this.#names.get(ref.logical);
		part.links.set(id, linkTo(part.path, ref, target));
		if (drawing !== undefined) this.#cite(part, drawing, refs);
	}

	/** Merges the XML of a part, or takes that of the version that changed it. */
	#mergeContent(logical: string, part: PartOut, paths: readonly (string | undefined)[]): void {
		const { graph } = this;
		const packs = graph.versions;
		const sources = VERSIONS.map((at) => (paths[at] ? packs[at].doc(paths[at]) : undefined));
		const hasInputs = this.#format.hasInputs?.(logical) === true;
		const roots = sources.map((doc) => (hasInputs ? copyOf(doc) : doc)?.documentElement);
		if (hasInputs) this.#format.inputs?.(logical, roots, this);
		const own = VERSIONS.map((at) => (paths[at] ? packs[at].xml(paths[at]) : undefined));
		const texts = hasInputs ? roots.map((root) => root && buildXml(root.ownerDocument)) : own;
		const [base, mine, theirs] = texts;
		const only =
			mine === undefined || theirs === undefined
				? mine === undefined
					? theirs === undefined
						? 0
						: 2
					: 1
				: mine === theirs || base === theirs
					? 1
					: base === mine
						? 2
						: undefined;
		if (only !== undefined) {
			this.roots.set(logical, roots[only]!);
			const path = paths[only]!;
			if (!packs[only].changed.has(path) && texts[only] === own[only]) part.from = [only, path];
			else part.bytes = writeRoot(roots[only]!);
			return;
		}
		const settled = this.#format.settled?.(
			paths[1]!,
			paths.map((path, at) => (path ? packs[at as Version].bytes(path) : undefined)),
		);
		if (settled !== undefined) {
			this.roots.set(logical, roots[settled]!);
			part.from = [settled, paths[settled]!];
			return;
		}
		const shown = (paths[1] ?? paths[0] ?? paths[2])!;
		const result = mergeXmlThreeWay(base ?? emptied(roots[1]!), mine!, theirs!, {
			...this.#format.options(logical),
			nameOverlaps: overlapNamer(
				shown,
				this.#format.rules(logical, this),
				this.choices,
				this.#coarse.has(logical),
			),
		});
		if (result.overlaps) this.#ask(result.overlaps);
		if (result.status === 'unresolved') {
			// Without an overlap, what was chosen does not fit together.
			if (!result.overlaps) this.faulty.add(logical);
			this.issues.push(...result.issues.map((issue) => `${shown}: ${issue}`));
			// The parts it names are looked at with those of this device.
			this.roots.set(logical, roots[1]!);
			this.hasOpenText = true;
			return;
		}
		const root = parseXml(result.xml).documentElement;
		this.#format.finish?.(logical, root, this);
		this.roots.set(logical, root);
		this.#combined.add(logical);
		part.bytes = writeRoot(root);
		// Often only something a part names has changed: then the part itself stays as it was saved.
		for (const at of [2, 1] as const) {
			const path = paths[at]!;
			if (
				packs[at].changed.has(path) ||
				!sameBytes(part.bytes, writeRoot(sources[at]!.documentElement))
			)
				continue;
			delete part.bytes;
			part.from = [at, path];
			break;
		}
	}

	/** Merges the relationships that the XML of a part does not name. */
	#mergeLinks(logical: string, part: PartOut): void {
		const { graph } = this;
		// A version without the part says nothing about what the part needs.
		const from = VERSIONS.map((at) => (graph.path(at, logical) === undefined ? 0 : at));
		const many = new Set<string>();
		for (const version of VERSIONS) {
			const kinds = new Set<string>();
			for (const { type } of graph.uncited(version, logical))
				(kinds.has(linkKind(type)) ? many : kinds).add(linkKind(type));
		}
		const lists = from.map((version) => {
			const seen = new Map<string, PartLink>();
			for (const link of graph.uncited(version, logical))
				if (!MACRO_LINKS.has(link.type)) seen.set(this.#linkKey(version, many, link), link);
			return seen;
		});
		const keys = [...new Set([2, 1, 0].flatMap((at) => [...lists[at]!.keys()]))];
		let free = 1;
		const rank = (key: string) => this.#format.order(key.slice(0, key.indexOf(' ')));
		for (const key of keys.sort((a, b) => rank(a) - rank(b))) {
			const links = lists.map((list) => list.get(key));
			const sample = (links[2] ?? links[1] ?? links[0])!;
			const isOwn = (link: PartLink) => this.#format.owns(linkKind(link.type), logical);
			let target: string | undefined;
			let link: PartLink | undefined;
			if (links.some((own) => own?.path !== undefined)) {
				const entries = from.map((version, at) => this.#entry(version, links[at]?.path));
				const isReference =
					!isOwn(sample) &&
					logical !== PACKAGE &&
					entries.some((own) => own?.logical !== undefined);
				const kept = this.#decide(
					entries,
					() => this.#format.place((entries[1] ?? entries[0] ?? entries[2])!.path, logical, this),
					isReference,
				);
				if (!kept) continue;
				link = links[kept.version];
				if (isReference && kept.logical !== undefined) {
					target = this.#names.get(kept.logical);
					if (!this.#kept.has(kept.logical))
						this.#fail(logical, `the part of its ${linkKind(sample.type)} is gone`);
				} else {
					if (kept.logical !== undefined) this.#kept.add(kept.logical);
					target = this.#emit(kept);
				}
			} else {
				const [was, mine, theirs] = links;
				// Nothing in the file is lost with a relationship that no text names.
				link = was ? mine && theirs : (theirs ?? mine);
			}
			if (!link) continue;
			let { id } = link;
			while (part.links.has(id)) id = `rId${free++}`;
			part.links.set(id, linkTo(part.path, link, target));
		}
	}
	/** One key for the relationships of the versions that mean the same; `many` can be there twice. */
	#linkKey(version: Version, many: ReadonlySet<string>, link: PartLink): string {
		const kind = linkKind(link.type);
		if (link.path === undefined) return `${kind} ${link.target}`;
		return many.has(kind) ? `${kind} ${this.graph.logical(version, link.path)}` : `${kind} `;
	}

	/** The merged package. */
	bytes(): Promise<Uint8Array> {
		return writeParts([...this.#out.values()], this.graph.versions);
	}
}
