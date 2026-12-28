import { readFile } from 'node:fs/promises';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { encodePng } from '../drawingml/raster-encode';
import { gridChartWorkbook, parseChartGrid } from '../xlsx/ui/dialogs/grid-chart';
import { editVsdx } from './edit';
import { emf, record } from './emf-admission.test-fixtures';
import { parseVsdx, type VisioDocumentCache } from './index';
import { VISIO_METAFILE_TIME, visioMetafileJobs } from './metafile-schedule';
import type { VisioShape } from './model';
import { VisioPackage } from './package';
import { fixture, relations, shape } from './test-fixtures';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SLOW = 1e9;
interface Picture {
	/** What drawing it takes on this computer. */
	ms: number;
	/** A photo of 0.9 MB. The converter encodes it in one step, and only then looks at its time. */
	photo?: true;
	/** The converter gives its result however late it is. */
	late?: true;
	/** The saved picture of an embedded object. */
	object?: true;
	/** The converter has only pixels for it. */
	pixels?: true;
	on?: 'master' | 'second page';
	/** The page refers to it, and no shape does. */
	unused?: true;
}
const many = (count: number, picture: Picture) => Array<Picture>(count).fill(picture);
const metafile = ({ ms, photo, late, pixels }: Picture, index: number) =>
	emf([
		// A comment with EMF+ records, so that it is drawn as a picture.
		record(70, [4, 0x2b464d45]),
		record(39, [ms, pixels ? 1 : 0, photo || late ? 1 : 0, late ? 1 : 0, index]),
		...(photo
			? [
					record(70, [
						9e5,
						...Array.from({ length: 225_000 }, (_, at) => Math.imul(at, 0x9e3779b1)),
					]),
				]
			: []),
	]);

/** The drawing, its pictures named so that an edit keeps the names of the others. */
function drawing(pictures: readonly Picture[]) {
	const places = [undefined, 'second page', 'master'] as const;
	const shapes = places.map((place) =>
		pictures
			.map(({ on, object, unused }, index) =>
				on === place && !unused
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
/** One for a test, as an editor has, or its reads would not share the cache. */
let ordinary: ReturnType<typeof converterOf>;
beforeEach(() => {
	clock = 1_000_000;
	ordinary = converterOf();
	vi.spyOn(Date, 'now').mockImplementation(() => clock);
});
afterEach(() => void vi.restoreAllMocks());

/** Takes the time each picture states, on a computer `slower` times as slow. */
function converterOf(slower = 1) {
	const work = (bytes: ArrayBuffer, timeoutMs: number) => {
		const [ms, pixels, whole, late] = new Uint32Array(bytes.slice(132, 148));
		const takes = whole ? ms! * slower : Math.min(ms! * slower, timeoutMs);
		clock += takes;
		spent += takes;
		if (takes >= timeoutMs && !late) throw new DOMException('late', 'TimeoutError');
		return pixels ? 0 : 1 + (ms! % 100);
	};
	return Object.assign(
		vi.fn<VisioMetafileTreeConverter>(async (bytes, { timeoutMs }) => {
			const width = work(bytes, timeoutMs!);
			return width ? { tag: 'svg', attrs: { width, height: 4 }, children: [] } : null;
		}),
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
	const metafileConverter = slower ? converterOf(slower) : ordinary;
	metafileConverter.mockClear();
	const model = await parseVsdx(await drawing(pictures), { metafileConverter, ...rest });
	const shapes = model.pages.flatMap((page) => page.shapes);
	const instance = shapes.find(({ id }) => id === '900');
	return {
		shown: shapes.filter((item) => item !== instance).map(drawn),
		/** The width of the picture of the master, which tells which one it is. */
		master: instance && [instance, ...instance.children].find(drawn)?.image?.pixelWidth,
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
	it.each([
		[900, 0],
		[4000, 3000],
	])('is shorter when the drawing itself took %i ms before', async (own, less) => {
		vi.spyOn(VisioPackage.prototype, 'ownMs', 'get').mockReturnValue(own);
		const { ms } = await read(many(30, { ms: SLOW }));
		expect(ms).toBe(VISIO_METAFILE_TIME.totalMs - less);
	});
	it('is not spent twice on photos, which the first try is too short for', async () => {
		const photos = many(6, { ms: 180, photo: true });
		expect(await read(photos)).toMatchObject({ calls: 6, ms: 6 * 180 });
	});
	it('is not lost on a picture that is late but there', async () => {
		const { shown, calls } = await read([{ ms: 450, late: true }]);
		expect([shown, calls]).toEqual([[true], 1]);
	});
	it('goes to no picture that is not shown', async () => {
		const pictures = [{ ms: 20 }, ...many(6, { ms: SLOW, unused: true })];
		expect(await read(pictures)).toMatchObject({ shown: [true], calls: 1, ms: 20 });
	});
	it('looks for a chart in a workbook once, however many shapes show it', async () => {
		const object =
			'<ForeignData ForeignType="Object" ObjectType="16"><Rel r:id="rId1"/></ForeignData>';
		const pkg = await VisioPackage.open(
			await fixture({
				pages: [
					{
						id: '0',
						contents: `<Shapes>${Array.from({ length: 50 }, (_, index) => shape(String(index + 1), object, 'Type="Foreign"')).join('')}</Shapes>`,
					},
				],
				edit: (zip) => {
					const link = (type: string, target: string) =>
						relations(`<Relationship Id="rId1" Type="${R}/${type}" Target="${target}"/>`);
					zip.file('visio/pages/_rels/page1.xml.rels', link('package', '../embeddings/1.xlsx'));
					zip.file('visio/embeddings/1.xlsx', 'a workbook without a picture of its data');
					zip.file('visio/embeddings/_rels/1.xlsx.rels', link('image', '../media/1.emf'));
					zip.file('visio/media/1.emf', metafile({ ms: 20 }, 0));
				},
			}),
		);
		const reads = vi.spyOn(pkg, 'readBytes');
		expect(await visioMetafileJobs(pkg, 10)).toMatchObject([
			{ part: 'visio/media/1.emf', preview: true },
		]);
		expect(reads.mock.calls.filter(([part]) => part === 'visio/embeddings/1.xlsx')).toHaveLength(1);
	});
	it('goes to no preview of a chart or an equation that is drawn itself', async () => {
		vi.restoreAllMocks();
		const native = await readFile(
			new URL('./__fixtures__/word-equation-native.vsdx', import.meta.url),
		);
		const workbook = await gridChartWorkbook(parseChartGrid('M\tS\nJan\t1\nFeb\t2'), 'column', {
			title: 'Sales',
		});
		const { pages } = await parseVsdx(native);
		const { bytes } = await editVsdx(native, [
			{
				type: 'insert-chart-object',
				pageId: pages[0]!.id,
				shapeId: '77',
				x: 4,
				y: 5,
				width: 6,
				height: 4,
				workbook: workbook!,
				preview: metafile({ ms: 20 }, 0),
			},
		]);
		const pkg = await VisioPackage.open(bytes);
		expect(pkg.paths().filter((part) => part.startsWith('visio/media/'))).toHaveLength(2);
		expect(await visioMetafileJobs(pkg, 10)).toEqual([]);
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
		expect([first.shown.at(-1), first.master]).toEqual([false, undefined]);
		await read(pictures, { documentCache });
		const third = await read(pictures, { documentCache });
		expect([third.shown.at(-1), third.master]).toEqual([true, 1]);
		expect((await read(pictures, { documentCache })).master).toBe(1);
	});
	it('show the new picture of a master, and read the others once', async () => {
		const documentCache: VisioDocumentCache = {};
		const masters = (ms: number): Picture[] => [{ ms, on: 'master' }, { ms: 10 }];
		expect((await read(masters(20), { documentCache })).master).toBe(21);
		const { entry } = documentCache;
		expect(await read(masters(20), { documentCache })).toMatchObject({ master: 21, calls: 0 });
		// A changed picture of a page leaves the masters as they were read.
		await read([masters(20)[0]!, { ms: 11 }], { documentCache });
		expect(documentCache.entry).toBe(entry);
		expect(await read(masters(30), { documentCache })).toMatchObject({ master: 31 });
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
