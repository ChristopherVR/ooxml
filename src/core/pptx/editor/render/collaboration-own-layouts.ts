/**
 * collaboration-own-layouts.ts: the layouts of this page's file, by what they say
 * (`core/carried/layout-chain.ts`).
 */
import type { Relationship } from '../../../opc/relationships';
import type { ElementCopySource } from '../../core/carried/copy-source';
import type { PartReader } from '../../core/carried/gather';
import {
	layoutId,
	type LayoutIds,
	type LayoutTexts,
	layoutTexts,
	masterId,
	masterPartOf,
} from '../../core/carried/layout-chain';
import { LAYOUT_PART, layoutNameOf } from '../../core/carried/shared-layout';
import { SourceFile } from '../../core/carried/source-file';
import { partRelsPath } from '../../core/utils/part-rels-path';

interface Known {
	/** The entries of the package the id comes from: a changed part is another entry. */
	readonly from: ReadonlyMap<string, object | undefined>;
	readonly id: string | undefined;
}

/** By the entry of the layout or master. */
const ids = new WeakMap<object, Map<string, Known>>();
const names = new WeakMap<object, Promise<string>>();

/** Notes which entries of the package are read. */
class NotedFile implements PartReader {
	readonly from = new Map<string, object | undefined>();

	constructor(
		private readonly file: SourceFile,
		private readonly files: ElementCopySource['files'],
	) {}

	bytes(part: string): Promise<Uint8Array | undefined> {
		this.from.set(part, this.files[part]);
		return this.file.bytes(part);
	}

	relationships(part: string): Promise<ReadonlyMap<string, Relationship>> {
		const name = partRelsPath(part);
		this.from.set(name, this.files[name]);
		return this.file.relationships(part);
	}
}

/** One state of the file. Later states go on with what is known of the parts that are the same. */
export class OwnLayouts {
	readonly #file: SourceFile;

	constructor(readonly source: ElementCopySource) {
		this.#file = new SourceFile(source);
	}

	has(part: string): boolean {
		return LAYOUT_PART.test(part) && Object.hasOwn(this.source.files, part);
	}

	parts(): string[] {
		return Object.keys(this.source.files).filter((part) => this.has(part));
	}

	nameOf(part: string): Promise<string> {
		const entry = this.source.files[part];
		let name = names.get(entry);
		if (!name) names.set(entry, (name = layoutNameOf(this.source.files, part)));
		return name;
	}

	async #idOf(
		part: string,
		key: string,
		read: (file: PartReader) => Promise<string | undefined>,
	): Promise<string | undefined> {
		const entry = Object.hasOwn(this.source.files, part) ? this.source.files[part] : undefined;
		if (!entry) return undefined;
		const known = ids.get(entry) ?? new Map<string, Known>();
		ids.set(entry, known);
		const before = known.get(key);
		if (before && [...before.from].every(([name, from]) => this.source.files[name] === from))
			return before.id;
		const file = new NotedFile(this.#file, this.source.files);
		const id = await read(file);
		known.set(key, { from: file.from, id });
		return id;
	}

	/** What the layout `part` is now; `undefined` when it cannot be shared. */
	async idsOf(part: string): Promise<LayoutIds | undefined> {
		const masterPart = this.has(part) ? await masterPartOf(this.#file, part) : undefined;
		const master = masterPart && (await this.masterIdOf(masterPart));
		if (!master) return undefined;
		const layout = await this.#idOf(part, master, (file) => layoutId(file, part, master));
		if (!layout) return undefined;
		const { layouts } = this.source.deck;
		const all = layouts.get(part) ?? new Set();
		layouts.set(part, all.add(layout));
		return { layout, master };
	}

	masterIdOf(part: string): Promise<string | undefined> {
		return this.#idOf(part, '', (file) => masterId(file, part));
	}

	/** Whether `part` is, or was before it was edited here, one of `wanted`. */
	async isOneOf(part: string, wanted: readonly LayoutIds[]): Promise<boolean> {
		await this.idsOf(part);
		const all = this.source.deck.layouts.get(part);
		return wanted.some(({ layout }) => all?.has(layout));
	}

	async hasMaster(id: string): Promise<boolean> {
		for (const part of Object.keys(this.source.files))
			if (/^ppt\/slideMasters\/[^/]+\.xml$/u.test(part) && (await this.masterIdOf(part)) === id)
				return true;
		return false;
	}

	/** The layout with that id, or one on the master with that id, as it is sent. */
	async textsOf(id: string): Promise<LayoutTexts | undefined> {
		// Those that came up before first: most layouts of a file are on no slide.
		const { layouts } = this.source.deck;
		for (const part of new Set([...layouts.keys(), ...this.parts()])) {
			const own = await this.idsOf(part);
			if (own && (own.layout === id || own.master === id)) return layoutTexts(this.#file, part);
		}
		return undefined;
	}
}
