/**
 * embedded-fonts-host-fonts.test.ts: the `fonts` input through `EmbeddedFontsService`. The
 * service owns one shared host-fonts controller: `setHostFonts` adds the host's faces to the
 * page's `FontFaceSet`, a new list removes the faces it replaced, an equal list registers
 * nothing again, destroy removes the rest, and the families reach the font picker signal.
 */
import { Injector } from '@angular/core';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { EmbeddedFontsService } from './embedded-fonts.service';

class StubFontFace {
	status = 'unloaded';
	constructor(
		readonly family: string,
		readonly source: unknown,
		readonly descriptors: FontFaceDescriptors = {},
	) {}
	load(): Promise<this> {
		this.status = 'loaded';
		return Promise.resolve(this);
	}
}

class StubFontFaceSet extends EventTarget {
	readonly faces = new Set<StubFontFace>();
	readonly add = vi.fn((face: StubFontFace) => {
		this.faces.add(face);
		return this;
	});
	readonly delete = vi.fn((face: StubFontFace) => this.faces.delete(face));
	has(face: StubFontFace): boolean {
		return this.faces.has(face);
	}
	forEach(callback: (face: StubFontFace) => void): void {
		this.faces.forEach((face) => callback(face));
	}
	families(): string[] {
		return [...this.faces].map((face) => face.family);
	}
}

const original = Object.getOwnPropertyDescriptor(document, 'fonts');
let fontSet: StubFontFaceSet;

beforeEach(() => {
	fontSet = new StubFontFaceSet();
	vi.stubGlobal('FontFace', StubFontFace);
	Object.defineProperty(document, 'fonts', { configurable: true, value: fontSet });
});

afterEach(() => {
	vi.unstubAllGlobals();
	if (original) {
		Object.defineProperty(document, 'fonts', original);
	} else {
		delete (document as { fonts?: unknown }).fonts;
	}
});

/** The service in its own injector; destroying the injector runs its `DestroyRef` teardown. */
function makeService(): { svc: EmbeddedFontsService; destroy: () => void } {
	const injector = Injector.create({
		providers: [{ provide: EmbeddedFontsService, useClass: EmbeddedFontsService }],
	}) as Injector & { destroy(): void };
	return { svc: injector.get(EmbeddedFontsService), destroy: () => injector.destroy() };
}

const bytes = (seed: number) => new Uint8Array([0, 1, 0, 0, seed]);

describe('embeddedFontsService host fonts', () => {
	it('adds byte and URL entries to the page font set and reports their families', async () => {
		const { svc, destroy } = makeService();
		await svc.setHostFonts([
			{ family: 'Brand Sans', data: bytes(1) },
			{ family: 'Brand Serif', src: 'data:font/ttf;base64,AAEAAA==', format: 'truetype' },
		]);
		expect(fontSet.families()).toEqual(['Brand Sans', 'Brand Serif']);
		expect(svc.hostFontFamilies()).toEqual(['Brand Sans', 'Brand Serif']);
		expect(svc.hostFonts.families).toEqual(['Brand Sans', 'Brand Serif']);
		destroy();
	});

	it('removes replaced faces on a change and the rest on destroy', async () => {
		const { svc, destroy } = makeService();
		const keep = { family: 'Keep', data: bytes(2) };
		await svc.setHostFonts([keep, { family: 'Drop', data: bytes(3) }]);
		const dropped = [...fontSet.faces].find((face) => face.family === 'Drop');

		await svc.setHostFonts([keep]);
		expect(fontSet.delete).toHaveBeenCalledWith(dropped);
		expect(fontSet.families()).toEqual(['Keep']);
		expect(svc.hostFontFamilies()).toEqual(['Keep']);

		destroy();
		expect(fontSet.families()).toEqual([]);
		expect(svc.hostFontFamilies()).toEqual([]);
	});

	it('registers nothing again for a new array of the same entries', async () => {
		const { svc, destroy } = makeService();
		const data = bytes(4);
		await svc.setHostFonts([{ family: 'Same', data }]);
		await svc.setHostFonts([{ family: 'Same', data }]);
		expect(fontSet.add).toHaveBeenCalledOnce();
		expect(fontSet.delete).not.toHaveBeenCalled();
		destroy();
	});
});
