// Writes the parts of a merged package that a merge does not look into, with names that are free,
// and the relationships and content types of the whole package.
import type { Version } from './merge-read';
import {
	type PartStore,
	type StoredPart,
	type Target,
	replaceTokens,
	trailingNumber,
} from './merge-parts';
import {
	CONTENT_TYPES,
	type DeclaredType,
	declaredType,
	dirName,
	encoder,
	relativeTarget,
	relsPathOf,
} from './package';
import { attrOf, escapeAttr } from './scan';

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';

/** The relationships of one part while it is written. */
export class PartLinks {
	readonly #items: { id: string; type: string; to: string; external: boolean }[] = [];
	readonly #ids = new Set<string>();
	constructor(
		private readonly source: string,
		private readonly writer: PartWriter,
	) {}
	/** The id of a relationship to `target`, made once. */
	id(target: Target, wanted?: string): string {
		const { type, part, to = '', external = false } = target;
		const path = part === undefined ? to : this.writer.place(part);
		return this.add(
			type,
			part === undefined ? path : relativeTarget(dirName(this.source), path).replace(/ /g, '%20'),
			external,
			wanted,
		);
	}
	/** A relationship to a part the merge writes itself. */
	add(type: string, to: string, external = false, wanted?: string): string {
		const same = this.#items.find(
			(item) => item.type === type && item.to === to && item.external === external,
		);
		if (same && (wanted === undefined || same.id === wanted)) return same.id;
		let id = wanted ?? '';
		for (let n = this.#ids.size + 1; !id || this.#ids.has(id); n++) id = `rId${n}`;
		this.#ids.add(id);
		this.#items.push({ id, type, to, external });
		return id;
	}
	/** `xml` with every relationship in it replaced by its id. */
	fill(xml: string): string {
		return replaceTokens(xml, (target) => this.id(target));
	}
	write(): void {
		if (!this.#items.length) return;
		const items = this.#items.map(
			({ id, type, to, external }) =>
				`<Relationship Id="${escapeAttr(id)}" Type="${escapeAttr(type)}" Target="${escapeAttr(to)}"${external ? ' TargetMode="External"' : ''}/>`,
		);
		this.writer.files.set(
			this.source ? relsPathOf(this.source) : '_rels/.rels',
			encoder.encode(
				`${HEAD}<Relationships xmlns="${PACKAGE}/relationships">${items.join('')}</Relationships>`,
			),
		);
	}
}

export class PartWriter {
	readonly files = new Map<string, Uint8Array>();
	readonly #types = new Map<string, DeclaredType>();
	readonly #places = new Map<StoredPart, string>();
	readonly #taken = new Set<string>();
	readonly #hints = new Map<string, string>();

	constructor(
		private readonly store: PartStore,
		/** The versions, the one whose names count first in front. */
		private readonly versions: readonly Version[],
	) {
		for (const { parts } of versions)
			for (const [path, key] of parts.keys) if (!this.#hints.has(key)) this.#hints.set(key, path);
	}

	/** A free part name like `path`. */
	reserve(path: string): string {
		const end = /\.[^./]*$/.exec(path)?.[0] ?? '';
		const body = path.slice(0, path.length - end.length);
		const number = trailingNumber(body);
		const stem = body.slice(0, body.length - number.length);
		let name = path;
		for (let n = number ? Number(number) + 1 : 2; this.#taken.has(name.toLowerCase()); n++)
			name = `${stem}${n}${end}`;
		this.#taken.add(name.toLowerCase());
		return name;
	}
	put(path: string, text: string | Uint8Array, type?: DeclaredType | string): void {
		this.files.set(path, typeof text === 'string' ? encoder.encode(text) : text);
		if (type) this.#types.set(path, typeof type === 'string' ? { type, byDefault: false } : type);
	}
	/** The content type that a version declares for a part. */
	typeOf(path: string): DeclaredType | undefined {
		const types = this.versions.flatMap((version) => declaredType(version.types, path) ?? []);
		// A version without the part still has a default for its extension.
		return types.find(({ byDefault }) => !byDefault) ?? types[0];
	}
	/** Writes the part `key`, once, with all it refers to; returns its name. */
	place(key: string, at?: string): string {
		const part = this.store.get(key);
		if (!part) throw new Error('A part of the merged drawing is missing.');
		const known = this.#places.get(part);
		if (known !== undefined) return known;
		const path = this.reserve(at ?? this.#hints.get(key) ?? 'visio/part.bin');
		this.#places.set(part, path);
		this.put(path, part.data, part.type);
		const links = new PartLinks(path, this);
		for (const { id, ...target } of part.rels) links.id(target, id);
		links.write();
		return path;
	}

	/** The content types part: the defaults of the versions, and every part that needs its own. */
	writeTypes(): void {
		const defaults = new Map<string, string>();
		for (const { types } of this.versions)
			for (const [tag] of types.matchAll(/<(?:\w+:)?Default\b[^>]*>/g)) {
				const extension = attrOf(tag, 'Extension')?.toLowerCase();
				const type = attrOf(tag, 'ContentType');
				if (extension !== undefined && type !== undefined && !defaults.has(extension))
					defaults.set(extension, type);
			}
		const overrides: string[] = [];
		for (const [path, { type, byDefault }] of this.#types) {
			const extension = /\.([^./]+)$/.exec(path)?.[1]?.toLowerCase();
			if (extension !== undefined && byDefault && !defaults.has(extension))
				defaults.set(extension, type);
			if (extension === undefined || defaults.get(extension) !== type)
				overrides.push(
					`<Override PartName="/${escapeAttr(path)}" ContentType="${escapeAttr(type)}"/>`,
				);
		}
		const list = [...defaults].map(
			([extension, type]) =>
				`<Default Extension="${escapeAttr(extension)}" ContentType="${escapeAttr(type)}"/>`,
		);
		this.files.set(
			CONTENT_TYPES,
			encoder.encode(
				`${HEAD}<Types xmlns="${PACKAGE}/content-types">${list.join('')}${overrides.join('')}</Types>`,
			),
		);
	}
}
