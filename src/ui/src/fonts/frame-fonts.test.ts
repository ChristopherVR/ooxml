import { afterEach, describe, expect, it, vi } from 'vitest';
import { registerFrameFonts } from './frame-fonts';
import { isHostFontFamily } from './font-set-events';

class StubFace {
	status = 'unloaded';
	constructor(
		readonly family: string,
		readonly source: unknown,
	) {}
	load(): Promise<this> {
		this.status = 'loaded';
		return Promise.resolve(this);
	}
}
/** A frame's `FontFaceSet` stand-in. */
class StubSet extends EventTarget {
	readonly faces = new Set<StubFace>();
	readonly add = vi.fn((face: StubFace) => {
		this.faces.add(face);
		return this;
	});
	delete(face: StubFace): boolean {
		return this.faces.delete(face);
	}
	has(face: StubFace): boolean {
		return this.faces.has(face);
	}
	get families(): string[] {
		return [...this.faces].map((face) => face.family);
	}
}

const bytes = () => new Uint8Array([0, 1, 0, 0]);
const frame = (set: StubSet) => ({ fonts: set }) as unknown as Document;

afterEach(() => vi.unstubAllGlobals());

describe('registerFrameFonts', () => {
	it('registers nothing without fonts or a font set', () => {
		expect(registerFrameFonts(frame(new StubSet()), [])).toBeUndefined();
		expect(registerFrameFonts({} as Document, [{ family: 'Acme', data: bytes() }])).toBeUndefined();
	});

	it("adds the host's own FontFace and the byte entries to the frame's set, and removes them", async () => {
		vi.stubGlobal('FontFace', StubFace);
		const set = new StubSet();
		const face = new StubFace('Host Face', 'url(x)') as unknown as FontFace;
		const changed = vi.fn();
		set.addEventListener('ooxml-fontschange', changed);
		const registered = registerFrameFonts(frame(set), [face, { family: 'Acme', data: bytes() }])!;
		await registered.ready;
		expect(set.has(face as unknown as StubFace)).toBe(true);
		expect(set.families).toEqual(['Host Face', 'Acme']);
		// A print copy neither names the families for the webfont lookup nor announces a change.
		expect(isHostFontFamily('Host Face')).toBe(false);
		expect(changed).not.toHaveBeenCalled();
		registered.dispose();
		expect(set.faces.size).toBe(0);
	});

	it('leaves a FontFace the frame refuses on its fallback and keeps the other entries', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const set = new StubSet();
		set.add.mockImplementation((face: StubFace) => {
			if (face.source === 'foreign') throw new TypeError('wrong document');
			set.faces.add(face);
			return set;
		});
		const foreign = new StubFace('Foreign', 'foreign') as unknown as FontFace;
		const registered = registerFrameFonts(frame(set), [
			foreign,
			{ family: 'Acme', data: bytes() },
		])!;
		await registered.ready;
		expect(set.families).toEqual(['Acme']);
		registered.dispose();
		expect(set.faces.size).toBe(0);
	});
});
