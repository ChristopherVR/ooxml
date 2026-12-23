// What a loaded workbook's macro project and ribbon were, kept beside the model. Apart from the code
// that reads and checks them, which needs the package reader.
import { sharedWeakMap } from '../opc/shared-state';
import type { Workbook } from './model';

export interface RibbonSource {
	links: string[];
	parts: Map<string, { type: string | undefined; digest: Uint8Array }>;
	withoutRelationships: Set<string>;
}

interface ProjectSource {
	readonly ribbon: RibbonSource | undefined;
	readonly project: string | undefined;
	readonly digests: ReadonlyMap<string, Uint8Array>;
	readonly sheets: ReadonlyMap<string, { id: number; digest: Uint8Array; rels?: Uint8Array }>;
}

// A load, a collaborative clone and a save can run in three different bundles.
// The public source map and its typed arrays are mutable, even with a frozen descriptor.
const originals = sharedWeakMap<object, ProjectSource>('xlsx.projectSource.v3');

export const projectSourceOf = (book: Workbook): ProjectSource | undefined =>
	originals.get(book) ?? (book.source && originals.get(book.source.parts));

export function setProjectSource(book: Workbook, source: ProjectSource): void {
	originals.set(book, source);
	if (book.source) originals.set(book.source.parts, source);
}

export function copyProjectSource(base: Workbook, copy: Workbook): void {
	const source = projectSourceOf(base);
	if (source) setProjectSource(copy, source);
}
