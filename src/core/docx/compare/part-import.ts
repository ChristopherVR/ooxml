import type JSZip from 'jszip';
import { ensureContentTypeOverride } from '../../opc/index';
import { contentTypeForPart, parseContentTypes, type ContentTypes } from '../../opc/content-types';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from '../../opc/relationships';
import { openZip } from '../../opc/zip-limits';

/** A relationship of an original part, as the result writes it from the part that uses it. */
export interface SourceRelationship {
	type: string;
	/** The part it names in the result (a copy of the original's part), for an internal one. */
	partName?: string;
	/** The target of an external relationship (a link), as written. */
	target?: string;
}

/** A part the result package gains: an original part copied under a new name. */
interface ImportedFile {
	bytes: Uint8Array;
	contentType: string | undefined;
}

/** Parts of the main story the copies must never duplicate. */
const SHARED =
	/^word\/(document|styles|stylesWithEffects|numbering|settings|webSettings|fontTable|people|comments\w*|footnotes|endnotes)\.xml$|^word\/theme\//i;

/** `to` as a relationship target from the part `from`: relative from its folder. */
export function relativeTarget(from: string, to: string): string {
	const source = from.split('/').slice(0, -1);
	const target = to.split('/');
	let shared = 0;
	while (shared < source.length && shared < target.length - 1 && source[shared] === target[shared])
		shared++;
	return [...source.slice(shared).map(() => '..'), ...target.slice(shared)].join('/');
}

/**
 * The parts of the original package that content carried into the result refers to (pictures,
 * charts and their workbooks, diagrams, embedded objects, whole header parts), copied with every
 * part they relate to under new names, their relationships rewritten to the copies. Each part is
 * copied once; {@link addTo} writes the copies into the saved result.
 */
export class OriginalParts {
	private readonly copies = new Map<string, Promise<string | undefined>>();
	/** Names given to parts being copied, so a part that relates back to one reuses it. */
	private readonly names = new Map<string, string>();
	private readonly files = new Map<string, ImportedFile>();
	/** The copies each copy relates to, so only what the result uses is written. */
	private readonly dependencies = new Map<string, string[]>();
	private readonly used = new Set<string>();
	private readonly occupied: Set<string>;

	private constructor(
		private readonly zip: JSZip,
		private readonly types: ContentTypes,
		revisedParts: ReadonlySet<string> | undefined,
	) {
		this.occupied = new Set(revisedParts ?? []);
	}

	static async open(
		bytes: Uint8Array,
		revisedParts: ReadonlySet<string> | undefined,
	): Promise<OriginalParts> {
		const zip = await openZip(bytes);
		const types = parseContentTypes(await zip.file('[Content_Types].xml')?.async('string'));
		return new OriginalParts(zip, types, revisedParts);
	}

	/** The original XML of a part. */
	xml(part: string): Promise<string | undefined> {
		return this.zip.file(part)?.async('string') ?? Promise.resolve(undefined);
	}

	/** The relationships of an original part, by id. */
	async relationships(part: string): Promise<Map<string, Relationship>> {
		return parseRelationships(await this.zip.file(relationshipsPartFor(part))?.async('string'));
	}

	/** A new part name beside `part`: `word/charts/chart1.xml` becomes `chartCompare1.xml`. */
	private freshName(part: string): string {
		const slash = part.lastIndexOf('/') + 1;
		const folder = part.slice(0, slash);
		const file = part.slice(slash);
		const dot = file.lastIndexOf('.');
		const extension = dot > 0 ? file.slice(dot) : '';
		let stem = dot > 0 ? file.slice(0, dot) : file;
		while (stem && stem.at(-1)! >= '0' && stem.at(-1)! <= '9') stem = stem.slice(0, -1);
		stem ||= 'part';
		for (let n = 1; ; n++) {
			const name = `${folder}${stem}Compare${n}${extension}`;
			const key = name.toLowerCase();
			if (this.occupied.has(key) || this.occupied.has(relationshipsPartFor(name).toLowerCase()))
				continue;
			this.occupied.add(key);
			return name;
		}
	}

	/** Copies an original part and what it relates to; its name in the result, or undefined. */
	importPart(part: string): Promise<string | undefined> {
		const named = this.names.get(part);
		if (named) return Promise.resolve(named);
		let copy = this.copies.get(part);
		if (!copy) {
			copy = this.copy(part);
			this.copies.set(part, copy);
		}
		return copy;
	}

	private async copy(part: string): Promise<string | undefined> {
		const file = this.zip.file(part);
		if (!file || SHARED.test(part)) return undefined;
		const name = this.freshName(part);
		this.names.set(part, name);
		const relationships = await this.relationships(part);
		const rewritten = new Map<string, Relationship>();
		const dependencies: string[] = [];
		for (const [id, relationship] of relationships) {
			if (relationship.mode === 'External') {
				rewritten.set(id, relationship);
				continue;
			}
			const target = await this.importPart(resolvePartPath(part, relationship.target));
			if (!target) return undefined;
			dependencies.push(target);
			rewritten.set(id, { ...relationship, target: relativeTarget(name, target) });
		}
		this.dependencies.set(name, dependencies);
		this.files.set(name, {
			bytes: await file.async('uint8array'),
			contentType: contentTypeForPart(this.types, part),
		});
		if (rewritten.size)
			this.files.set(relationshipsPartFor(name), {
				bytes: new TextEncoder().encode(buildRelationshipsXml(rewritten)),
				contentType: undefined,
			});
		return name;
	}

	/** One relationship of an original part, as the result writes it; undefined when it cannot. */
	async relationship(part: string, id: string): Promise<SourceRelationship | undefined> {
		const relationship = (await this.relationships(part)).get(id);
		if (!relationship) return undefined;
		if (relationship.mode === 'External')
			return { type: relationship.type, target: relationship.target };
		const partName = await this.importPart(resolvePartPath(part, relationship.target));
		return partName ? { type: relationship.type, partName } : undefined;
	}

	/** Marks a copy as used by the result: {@link addTo} writes it and what it relates to. */
	use(partName: string): void {
		const pending = [partName];
		while (pending.length) {
			const name = pending.pop()!;
			if (this.used.has(name)) continue;
			this.used.add(name);
			pending.push(...(this.dependencies.get(name) ?? []));
		}
	}

	/** Writes the copies the result uses (see {@link use}) into a saved result package. */
	async addTo(bytes: Uint8Array): Promise<Uint8Array> {
		const names = [...this.used].flatMap((name) => [name, relationshipsPartFor(name)]);
		if (!names.some((name) => this.files.has(name))) return bytes;
		const zip = await openZip(bytes);
		for (const name of names) {
			const file = this.files.get(name);
			if (!file || zip.file(name)) continue;
			zip.file(name, file.bytes);
			if (file.contentType) await ensureContentTypeOverride(zip, name, file.contentType);
		}
		return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
	}
}
