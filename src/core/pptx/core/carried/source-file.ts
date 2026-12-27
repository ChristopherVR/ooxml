import {
	parseRelationships,
	relationshipsPartFor,
	type Relationship,
} from '../../../opc/relationships';
import type { ElementCopySource } from './copy-source';
import type { PartReader } from './gather';

/** Reads the snapshot of the file elements are from; each part is unpacked once. */
export class SourceFile implements PartReader {
	readonly #bytes = new Map<string, Promise<Uint8Array | undefined>>();

	constructor(private readonly source: ElementCopySource) {}

	bytes(part: string): Promise<Uint8Array | undefined> {
		let bytes = this.#bytes.get(part);
		if (!bytes) this.#bytes.set(part, (bytes = this.#read(part)));
		return bytes;
	}

	async #read(part: string): Promise<Uint8Array | undefined> {
		const entry = Object.hasOwn(this.source.files, part) ? this.source.files[part] : undefined;
		return entry && !entry.dir ? entry.async('uint8array') : undefined;
	}

	has(part: string): boolean {
		return Object.hasOwn(this.source.files, part);
	}

	async relationships(part: string): Promise<ReadonlyMap<string, Relationship>> {
		const carrier = this.source.carriers.get(part);
		if (carrier) return carrier;
		const name = relationshipsPartFor(part);
		const entry = this.has(part) ? this.source.files[name] : this.source.removed.get(part);
		return parseRelationships(await entry?.async('string'));
	}
}
