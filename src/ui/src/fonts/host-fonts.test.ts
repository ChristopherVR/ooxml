import { afterEach, describe, expect, it, vi } from 'vitest';
import {
	createHostFonts as createRegistration,
	FONT_SET_CHANGE_EVENT,
	isFontSourceUrl,
	mergePdfFonts,
	onFontSetChange,
	sameHostFonts,
	type HostFont,
	type HostFonts,
} from './host-fonts';
import { isHostFontFamily, nameHostFonts } from './font-set-events';
import { selectWebfontCandidates } from './webfonts';

/** A stub `FontFace` that loads at once, or fails for sources marked `bad`. */
class StubFace {
	status = 'unloaded';
	constructor(
		readonly family: string,
		readonly source: unknown,
		readonly descriptors: FontFaceDescriptors = {},
	) {}
	load(): Promise<this> {
		const bad =
			(this.source instanceof Uint8Array && this.source[0] === 0xff) ||
			(typeof this.source === 'string' && this.source.includes('bad'));
		this.status = bad ? 'error' : 'loaded';
		return bad ? Promise.reject(new Error('not a font')) : Promise.resolve(this);
	}
}

function stubSet() {
	const faces = new Set<unknown>();
	const set = {
		add: vi.fn((face: unknown) => faces.add(face)),
		delete: vi.fn((face: unknown) => faces.delete(face)),
		has: (face: unknown) => faces.has(face),
	};
	return { faces, set: set as unknown as FontFaceSet, spy: set };
}

// Every registration is disposed after its test, so no family stays named for the webfont lookup
// of the next test file in this worker.
const made: HostFonts[] = [];
const createHostFonts: typeof createRegistration = (...args) => {
	const fonts = createRegistration(...args);
	made.push(fonts);
	return fonts;
};
afterEach(() => {
	for (const fonts of made.splice(0)) fonts.dispose();
	vi.unstubAllGlobals();
});

const bytes = (first = 0) => new Uint8Array([first, 1, 0, 0]);

describe('createHostFonts', () => {
	it('registers byte, URL and FontFace entries and resolves once they have loaded', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { faces, set } = stubSet();
		const host = createHostFonts(set);
		const ready = new StubFace('Ready', 'local');
		const result = await host.set([
			{ family: 'Acme', data: bytes() },
			{ family: 'Acme', data: bytes(), bold: true, italic: true },
			{ family: 'Hosted', src: 'https://fonts.example.test/hosted.woff2', format: 'woff2' },
			ready as unknown as FontFace,
		]);
		expect(result).toStrictEqual({
			changed: true,
			families: ['Acme', 'Hosted', 'Ready'],
			failed: [],
		});
		expect(faces.size).toBe(4);
		const added = [...faces] as StubFace[];
		expect(added.map((face) => face.descriptors)).toContainEqual({
			weight: '700',
			style: 'italic',
		});
		expect(added.find((face) => face.family === 'Hosted')?.source).toBe(
			'url("https://fonts.example.test/hosted.woff2") format("woff2")',
		);
		expect(host.families).toStrictEqual(['Acme', 'Hosted', 'Ready']);
	});

	it('registers a repeated entry once and reports no change for the same list again', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { faces, set, spy } = stubSet();
		const host = createHostFonts(set);
		const data = bytes();
		await host.set([
			{ family: 'Acme', data },
			{ family: 'Acme', data },
		]);
		expect(faces.size).toBe(1);
		// A framework re-render passes new objects with the same bytes.
		const again = await host.set([{ family: 'Acme', data }]);
		expect(again.changed).toBe(false);
		expect(spy.add).toHaveBeenCalledOnce();
		expect(spy.delete).not.toHaveBeenCalled();
	});

	it('removes the faces a change drops and only those it added', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { faces, set } = stubSet();
		const theirs = new StubFace('Theirs', 'local') as unknown as FontFace;
		set.add(theirs);
		const host = createHostFonts(set);
		const first: HostFont[] = [{ family: 'Old', data: bytes() }, theirs];
		await host.set(first);
		expect(faces.size).toBe(2);
		const result = await host.set([{ family: 'New', data: bytes() }]);
		expect(result.changed).toBe(true);
		expect([...faces].map((face) => (face as StubFace).family).sort()).toStrictEqual([
			'New',
			'Theirs',
		]);
		host.dispose();
		expect([...faces].map((face) => (face as StubFace).family)).toStrictEqual(['Theirs']);
		expect((await host.set([{ family: 'Late', data: bytes() }])).families).toStrictEqual([]);
		expect(faces.size).toBe(1);
	});

	it('reports a file that is not a font and keeps it out of the set', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { faces, set } = stubSet();
		const host = createHostFonts(set);
		const result = await host.set([
			{ family: 'Broken', data: bytes(0xff) },
			{ family: 'Fine', data: bytes() },
		]);
		expect(result.failed).toStrictEqual(['Broken']);
		expect(result.families).toStrictEqual(['Fine']);
		expect(faces.size).toBe(1);
	});

	it('skips unsafe names and URLs that are not font sources', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { faces, set } = stubSet();
		const host = createHostFonts(set);
		await host.set([
			{ family: 'Bad"}', data: bytes() },
			{ family: 'Script', src: 'javascript:alert(1)' },
			{ family: 'Break', src: 'https://x.test/a.woff") ; src: url(evil' },
			{ family: '', data: bytes() },
		]);
		expect(faces.size).toBe(0);
		expect(isFontSourceUrl('blob:https://app.test/1234')).toBe(true);
		expect(isFontSourceUrl('data:font/ttf;base64,AAEAAA==')).toBe(true);
		expect(isFontSourceUrl('data:text/css;base64,AAEAAA==')).toBe(false);
	});

	it('lets only the latest of overlapping changes report it', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { set } = stubSet();
		const host = createHostFonts(set);
		const data = bytes();
		const first = host.set([{ family: 'A', data }]);
		const second = host.set([{ family: 'A', data }]);
		expect((await first).changed).toBe(false);
		// The change the first call made is still reported, by the call that settles last.
		expect((await second).changed).toBe(true);
		expect(await host.ready).toMatchObject({ families: ['A'] });
		expect((await host.set([{ family: 'A', data }])).changed).toBe(false);
	});

	it('gives the byte entries and local URL entries to the PDF export', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const { set } = stubSet();
		const host = createHostFonts(set);
		const data = bytes();
		await host.set([
			{ family: 'Acme', data, bold: true },
			{ family: 'Url', src: 'data:font/ttf;base64,AAEAAA==', weight: 700, style: 'italic' },
			{ family: 'Remote', src: 'https://fonts.example.test/remote.ttf' },
			new StubFace('Face', 'local') as unknown as FontFace,
		]);
		const files = await host.pdfFonts();
		expect(files.map(({ family, bold, italic }) => ({ family, bold, italic }))).toStrictEqual([
			{ family: 'Acme', bold: true, italic: undefined },
			{ family: 'Url', bold: true, italic: true },
		]);
		expect(files[0]!.data).toBe(data);
		expect([...files[1]!.data]).toStrictEqual([0, 1, 0, 0]);
	});

	it("gives a print frame the PDF files and then the host's own FontFace objects", async () => {
		vi.stubGlobal('FontFace', StubFace);
		const host = createHostFonts(stubSet().set);
		const data = bytes();
		const face = new StubFace('Face', 'local') as unknown as FontFace;
		await host.set([face, { family: 'Acme', data }]);
		expect(await host.printFonts()).toStrictEqual([{ family: 'Acme', data }, face]);
		host.dispose();
	});

	it('announces a change to everything measuring with the set, and nothing for no change', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const target = new EventTarget();
		const faces = new Set<unknown>();
		Object.assign(target, {
			add: (face: unknown) => faces.add(face),
			delete: (face: unknown) => faces.delete(face),
			has: (face: unknown) => faces.has(face),
		});
		const set = target as unknown as FontFaceSet;
		const heard = vi.fn();
		const stop = onFontSetChange(set, heard);
		const host = createHostFonts(set);
		const data = bytes();
		await host.set([{ family: 'Acme', data }]);
		expect(heard).toHaveBeenCalledOnce();
		await host.set([{ family: 'Acme', data }]);
		expect(heard).toHaveBeenCalledOnce();
		// A loadingdone (a stylesheet's faces arriving) is heard the same way.
		target.dispatchEvent(new Event('loadingdone'));
		expect(heard).toHaveBeenCalledTimes(2);
		host.dispose();
		expect(heard).toHaveBeenCalledTimes(3);
		expect(faces.size).toBe(0);
		stop();
		target.dispatchEvent(new Event(FONT_SET_CHANGE_EVENT));
		expect(heard).toHaveBeenCalledTimes(3);
	});

	it('reports a face the set refuses instead of rejecting', async () => {
		vi.stubGlobal('FontFace', StubFace);
		const refusing = {
			add: () => {
				throw new TypeError('face from another document');
			},
			delete: vi.fn(),
			has: () => false,
		} as unknown as FontFaceSet;
		const result = await createHostFonts(refusing).set([
			{ family: 'Bytes', data: bytes() },
			new StubFace('Face', 'local') as unknown as FontFace,
		]);
		expect(result.families).toStrictEqual([]);
		expect(result.failed).toStrictEqual(['Bytes', 'Face']);
	});

	it('registers nothing without FontFace support', async () => {
		vi.stubGlobal('FontFace', undefined);
		const { faces, set } = stubSet();
		const result = await createHostFonts(set).set([{ family: 'Acme', data: bytes() }]);
		expect(result.families).toStrictEqual([]);
		expect(faces.size).toBe(0);
	});
});

describe('sameHostFonts', () => {
	it('treats a new array of the same entries as the same option', () => {
		const data = bytes();
		expect(sameHostFonts([{ family: 'A', data }], [{ family: 'A', data }])).toBe(true);
		expect(sameHostFonts(null, undefined)).toBe(true);
		expect(sameHostFonts(null, [])).toBe(true);
		expect(sameHostFonts([{ family: 'A', data }], [{ family: 'A', data: bytes() }])).toBe(false);
		expect(sameHostFonts([{ family: 'A', data }], [{ family: 'A', data, bold: true }])).toBe(false);
		expect(sameHostFonts([{ family: 'A', src: 'blob:x' }], [{ family: 'A', src: 'blob:y' }])).toBe(
			false,
		);
	});
});

describe('mergePdfFonts', () => {
	it('puts host files first and keeps one file per family and style', () => {
		const host = { family: 'Acme', data: bytes() };
		const page = { family: 'acme', data: bytes(1) };
		const other = { family: 'Other', data: bytes(2), italic: true };
		expect(mergePdfFonts([host], [page, other])).toStrictEqual([host, other]);
	});
});

describe('host font families and the webfont lookup (#446)', () => {
	it('names the families from the moment set is called, before any face has loaded', () => {
		const pending = class extends StubFace {
			override load(): Promise<this> {
				return new Promise<this>(() => undefined);
			}
		};
		vi.stubGlobal('FontFace', pending);
		const { set } = stubSet();
		const fonts = createHostFonts(set);
		void fonts.set([{ family: ' Acme Sans ', src: 'https://fonts.host.example/acme.woff2' }]);
		try {
			expect(isHostFontFamily('acme sans')).toBe(true);
			expect(isHostFontFamily('"Acme Sans"')).toBe(true);
			expect(selectWebfontCandidates(['Acme Sans', 'Lato'], [], () => false)).toEqual(['Lato']);
			void fonts.set(null);
			expect(isHostFontFamily('Acme Sans')).toBe(false);
			void fonts.set([{ family: 'Acme Sans', data: bytes() }]);
			fonts.dispose();
			expect(isHostFontFamily('Acme Sans')).toBe(false);
		} finally {
			fonts.dispose();
		}
	});

	it('leaves the lookup alone for a registration that does not announce', () => {
		vi.stubGlobal('FontFace', StubFace);
		const fonts = createHostFonts(stubSet().set, { announce: false });
		void fonts.set([{ family: 'Acme Sans', data: bytes() }]);
		expect(isHostFontFamily('Acme Sans')).toBe(false);
		fonts.dispose();
	});

	it('unions the families every owner names and forgets an owner on null', () => {
		const first = {};
		const second = {};
		nameHostFonts(first, [{ family: 'One' }, null, { family: '' }]);
		nameHostFonts(second, [{ family: 'Two' }]);
		expect([isHostFontFamily('one'), isHostFontFamily('TWO')]).toEqual([true, true]);
		nameHostFonts(first, null);
		nameHostFonts(second, []);
		expect([isHostFontFamily('One'), isHostFontFamily('Two')]).toEqual([false, false]);
	});
});
