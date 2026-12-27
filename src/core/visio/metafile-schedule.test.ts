import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { encodePng } from '../drawingml/raster-encode';
import { emf, record } from './emf-admission.test-fixtures';
import { parseVsdx, type VisioDocumentCache } from './index';
import { VISIO_METAFILE_TIME } from './metafile-schedule';
import type { VisioShape } from './model';
import { VisioPackage } from './package';
import { fixture, relations, shape } from './test-fixtures';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SLOW = 1e9;
interface Picture {
	/** What drawing it takes on this computer. */
	ms: number;
	/** A photo: more bytes than are tried first. */
	photo?: true;
	/** The saved picture of an embedded object. */
	object?: true;
	/** The converter has only pixels for it. */
	pixels?: true;
	on?: 'master' | 'second page';
}
const many = (count: number, picture: Picture) => Array<Picture>(count).fill(picture);
const metafile = ({ ms, photo, pixels }: Picture, index: number) =>
	emf([
		// A comment with EMF+ records, so that it is drawn as a picture.
		record(70, [4, 0x2b464d45]),
		record(39, [ms, pixels ? 1 : 0, index, 0]),
		...(photo
			? [record(70, [1.2e6, ...Array.from({ length: 3e5 }, (_, at) => Math.imul(at, 0x9e3779b1))])]
			: []),
	]);

/** The drawing, its pictures named so that an edit keeps the names of the others. */
function drawing(pictures: readonly Picture[]) {
	const places = [undefined, 'second page', 'master'] as const;
	const shapes = places.map((place) =>
		pictures
			.map(({ on, object }, index) =>
				on === place
					? shape(
							String(index + 1),
							`<ForeignData ForeignType="${object ? 'Object' : 'EnhMetaFile'}"><Rel r:id="m${index}"/></ForeignData>`,
							'Type="Foreign"',
						)
					: '',
			)
			.join(''),
	);
	return fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shapes[0]}${shapes[2] ? shape('900', '', 'Master="1"') : ''}</Shapes>`,
			},
			{ id: '1', contents: `<Shapes>${shapes[1]}</Shapes>` },
		],
		masters: [{ id: '1', shapes: shapes[2] || shape('1') }],
		edit: (zip) => {
			const parts = ['pages/_rels/page1', 'pages/_rels/page2', 'masters/_rels/master1'];
			parts.forEach((part, at) =>
				zip.file(
					`visio/${part}.xml.rels`,
					relations(
						pictures
							.map(({ on, object }, index) =>
								on !== places[at]
									? ''
									: object
										? `<Relationship Id="m${index}" Type="${R}/oleObject" Target="../embeddings/${index}.bin"/>`
										: `<Relationship Id="m${index}" Type="${R}/image" Target="../media/${index}.emf"/>`,
							)
							.join(''),
					),
				),
			);
			pictures.forEach((picture, index) => {
				zip.file(`visio/media/${index}.emf`, metafile(picture, index));
				if (!picture.object) return;
				zip.file(`visio/embeddings/${index}.bin`, new Uint8Array([index]));
				zip.file(
					`visio/embeddings/_rels/${index}.bin.rels`,
					relations(`<Relationship Id="rId1" Type="${R}/image" Target="../media/${index}.emf"/>`),
				);
			});
		},
	});
}

let clock = 0;
let spent = 0;
beforeEach(() => {
	clock = 1_000_000;
	vi.spyOn(Date, 'now').mockImplementation(() => clock);
});
afterEach(() => void vi.restoreAllMocks());

/** Takes the time each picture states, on a computer `slower` times as slow. */
function converterOf(slower = 1) {
	const work = (bytes: ArrayBuffer, timeoutMs: number) => {
		const [ms, pixels] = new Uint32Array(bytes.slice(132, 140));
		const takes = Math.min(ms! * slower, timeoutMs);
		clock += takes;
		spent += takes;
		if (takes === timeoutMs) throw new DOMException('late', 'TimeoutError');
		return pixels === 1;
	};
	return Object.assign(
		vi.fn<VisioMetafileTreeConverter>(async (bytes, { timeoutMs }) =>
			work(bytes, timeoutMs!) ? null : { tag: 'svg', attrs: { width: 4, height: 4 }, children: [] },
		),
		{
			toPng: vi.fn<NonNullable<VisioMetafileTreeConverter['toPng']>>(
				async (bytes, { timeoutMs }) => {
					work(bytes.slice().buffer, timeoutMs);
					return encodePng(1, 1, new Uint8Array(3));
				},
			),
		},
	);
}
const drawn = ({ image, foreignVector }: VisioShape) => !!(image ?? foreignVector);
/** Which pictures are shown, and the time they took. */
async function read(
	pictures: readonly Picture[],
	options: { slower?: number; documentCache?: VisioDocumentCache; pages?: string[] } = {},
) {
	const { slower, ...rest } = options;
	spent = 0;
	const metafileConverter = converterOf(slower);
	const model = await parseVsdx(await drawing(pictures), { metafileConverter, ...rest });
	const shapes = model.pages.flatMap((page) => page.shapes);
	return {
		shown: shapes.filter(({ id }) => id !== '900').map(drawn),
		master: shapes.some((item) => item.id === '900' && [item, ...item.children].some(drawn)),
		calls: metafileConverter.mock.calls.length,
		ms: spent,
	};
}

describe('the time of the metafiles of a drawing', () => {
	it.each([10, 30])('shows an ordinary one behind %i slow ones', async (count) => {
		const { shown, ms } = await read([...many(count, { ms: SLOW }), { ms: 20 }]);
		expect(shown).toEqual([...Array<boolean>(count).fill(false), true]);
		expect(ms).toBeLessThanOrEqual(VISIO_METAFILE_TIME.totalMs);
	});
	it.each([
		[
			'drawings, photos and clip art',
			[...many(17, { ms: 20 }), ...many(6, { ms: 180, photo: true }), ...many(50, { ms: 8 })],
		],
		['six large photos', many(6, { ms: 330, photo: true })],
	])('loses none of %s on a computer four times slower', async (_name, pictures) => {
		const { shown, ms } = await read(pictures, { slower: 4 });
		expect(shown).toEqual(pictures.map(() => true));
		// More than the drawing itself has left: this time does not count towards its deadline.
		expect(ms).toBeGreaterThan(6000);
	});
	it('is less when the host allows less', async () => {
		const model = await parseVsdx(await drawing(many(9, { ms: SLOW })), {
			metafileConverter: converterOf(),
			limits: { maxRuntimeMs: 1000 },
		});
		expect(clock - 1_000_000).toBe(900);
		expect(model.pages[0]!.shapes).toHaveLength(9);
	});
	it('goes only to the pages that are read', async () => {
		const pictures: Picture[] = [{ ms: 20 }, { ms: 20, on: 'second page' }];
		expect(await read(pictures, { pages: ['0'] })).toMatchObject({ shown: [true], calls: 1 });
		expect(await read(pictures)).toMatchObject({ shown: [true, true], calls: 2 });
	});
	it('does not refuse a drawing for a damaged picture that no shape shows', async () => {
		const readBytes = VisioPackage.prototype.readBytes;
		vi.spyOn(VisioPackage.prototype, 'readBytes').mockImplementation(function (
			this: VisioPackage,
			part,
		) {
			if (part.endsWith('1.emf')) return Promise.reject(new Error('damaged'));
			return readBytes.call(this, part);
		});
		const input = await drawing([{ ms: 20 }, { ms: 20 }]);
		const parse = (bytes: Uint8Array) => parseVsdx(bytes, { metafileConverter: converterOf() });
		await expect(parse(input)).rejects.toThrow('damaged');
		const unused = await fixture({
			edit: (zip) => {
				zip.file(
					'visio/pages/_rels/page1.xml.rels',
					relations(`<Relationship Id="m" Type="${R}/image" Target="../media/1.emf"/>`),
				);
				zip.file('visio/media/1.emf', metafile({ ms: 20 }, 0));
			},
		});
		expect((await parse(unused)).pages).toHaveLength(1);
	});
});

describe('edits of a drawing with slow metafiles', () => {
	it('pay for them twice at most, and keep the others', async () => {
		const documentCache: VisioDocumentCache = {};
		const pictures = [...many(10, { ms: SLOW }), { ms: 20 }];
		const times: number[] = [];
		for (let edit = 0; edit < 5; edit++) {
			const { shown, ms } = await read(pictures, { documentCache });
			expect(shown.at(-1)).toBe(true);
			times.push(ms);
		}
		expect(times).toEqual([VISIO_METAFILE_TIME.totalMs, 2000, 2000, 0, 0]);
		// A new picture is tried as in a drawing that is opened.
		const next = await read([...pictures, { ms: 1500 }], { documentCache });
		expect(next.shown.slice(-2)).toEqual([true, true]);
		expect(next.ms).toBeLessThanOrEqual(VISIO_METAFILE_TIME.fullMs);
	});
	it('find one that had only its first try', async () => {
		const documentCache: VisioDocumentCache = {};
		const pictures: Picture[] = [
			...many(5, { ms: SLOW }),
			{ ms: 1500 },
			{ ms: 1500, on: 'master', photo: true },
		];
		const first = await read(pictures, { documentCache });
		expect([first.shown.at(-1), first.master]).toEqual([false, false]);
		await read(pictures, { documentCache });
		const third = await read(pictures, { documentCache });
		expect([third.shown.at(-1), third.master]).toEqual([true, true]);
		expect((await read(pictures, { documentCache })).master).toBe(true);
	});
});

describe('the saved previews of objects', () => {
	it('are drawn behind slow ones, as shapes or as pixels', async () => {
		const documentCache: VisioDocumentCache = {};
		const pictures: Picture[] = [
			...many(10, { ms: SLOW, object: true }),
			{ ms: 20, object: true },
			{ ms: 20, object: true, pixels: true },
		];
		const expected = [...Array<boolean>(10).fill(false), true, true];
		const first = await read(pictures, { documentCache });
		expect(first.shown).toEqual(expected);
		expect(first.ms).toBeLessThanOrEqual(VISIO_METAFILE_TIME.totalMs);
		const times: number[] = [];
		for (let edit = 0; edit < 4; edit++) {
			const { shown, ms } = await read(pictures, { documentCache });
			expect(shown).toEqual(expected);
			times.push(ms);
		}
		expect(times.at(-1)).toBe(0);
		expect(Math.max(...times)).toBeLessThanOrEqual(VISIO_METAFILE_TIME.fullMs);
	});
});
