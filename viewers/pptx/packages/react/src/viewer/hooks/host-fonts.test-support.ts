/**
 * A `FontFace` and `FontFaceSet` stand-in for the host `fonts` tests (happy-dom has neither):
 * {@link installHostFontStubs} replaces the global `FontFace` and `document.fonts` and returns the
 * set, whose `add`/`delete` record what the viewer registered; `restore` puts both back, since
 * test files share workers. Test-only: nothing in the package imports it.
 */

/** A face that loads at once. */
export class StubFontFace {
	readonly family: string;
	readonly source: unknown;
	readonly descriptors: FontFaceDescriptors;
	status: FontFaceLoadStatus = 'unloaded';

	constructor(family: string, source: unknown, descriptors: FontFaceDescriptors = {}) {
		this.family = family;
		this.source = source;
		this.descriptors = descriptors;
	}

	load(): Promise<this> {
		this.status = 'loaded';
		return Promise.resolve(this);
	}
}

/** A `FontFaceSet` keeping its faces in a `Set`, with `added` and `deleted` logs. */
export class StubFontSet extends EventTarget {
	readonly faces = new Set<unknown>();
	readonly added: unknown[] = [];
	readonly deleted: unknown[] = [];
	readonly status = 'loaded';
	readonly ready: Promise<this> = Promise.resolve(this);

	get size(): number {
		return this.faces.size;
	}

	add(face: unknown): this {
		this.added.push(face);
		this.faces.add(face);
		return this;
	}

	delete(face: unknown): boolean {
		this.deleted.push(face);
		return this.faces.delete(face);
	}

	has(face: unknown): boolean {
		return this.faces.has(face);
	}

	clear(): void {
		this.faces.clear();
	}

	forEach(callback: (face: unknown, key: unknown, set: StubFontSet) => void): void {
		for (const face of this.faces) {
			callback(face, face, this);
		}
	}

	values(): IterableIterator<unknown> {
		return this.faces.values();
	}

	[Symbol.iterator](): IterableIterator<unknown> {
		return this.faces.values();
	}

	check(): boolean {
		return true;
	}

	load(): Promise<unknown[]> {
		return Promise.resolve([]);
	}

	/** Families of the faces now in the set. */
	families(): string[] {
		return [...this.faces].map((face) => (face as { family: string }).family);
	}
}

export interface HostFontStubs {
	fontSet: StubFontSet;
	restore: () => void;
}

/** Replace `FontFace` and `document.fonts` with the stand-ins above. */
export function installHostFontStubs(): HostFontStubs {
	const fontSet = new StubFontSet();
	const hadFontFace = Object.hasOwn(globalThis, 'FontFace');
	const previousFontFace = (globalThis as { FontFace?: unknown }).FontFace;
	const ownFonts = Object.getOwnPropertyDescriptor(document, 'fonts');
	(globalThis as { FontFace?: unknown }).FontFace = StubFontFace;
	Object.defineProperty(document, 'fonts', { configurable: true, value: fontSet });
	return {
		fontSet,
		restore: () => {
			if (ownFonts) {
				Object.defineProperty(document, 'fonts', ownFonts);
			} else {
				delete (document as { fonts?: unknown }).fonts;
			}
			if (hadFontFace) {
				(globalThis as { FontFace?: unknown }).FontFace = previousFontFace;
			} else {
				delete (globalThis as { FontFace?: unknown }).FontFace;
			}
		},
	};
}

/** Bytes standing in for a font file (the stub face never parses them). */
export function fontBytes(seed: number): Uint8Array {
	return new Uint8Array([0, 1, 0, 0, seed, seed, seed, seed]);
}
