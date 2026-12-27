import { convertMetafileToSvgTree } from 'emf-converter';
import { encodePng } from '../../../drawingml/raster-encode';
import type { VisioMetafileTreeConverter } from '../../../visio/convert-metafile';
import { emf, polygon16, record } from '../../../visio/emf-admission.test-fixtures';
import { metafileDrawing, plus, tangle } from '../../../visio/metafile-test-fixtures';
import type { VisioDocument } from '../../../visio/model';
import { parseVsdx } from '../../../visio/parser';
import { assertViewableDocument } from '../../../visio/ui/scene-validation';
import type { SecurityCase } from '../case';

const metafileConverter = convertMetafileToSvgTree as VisioMetafileTreeConverter;

const open = async (...metafiles: Uint8Array[]): Promise<VisioDocument> =>
	parseVsdx(await metafileDrawing(metafiles), { metafileConverter });
const isShown = (document: VisioDocument): boolean[] =>
	document.pages[0]!.shapes.map(({ image, foreignVector }) => !!(image ?? foreignVector));

const text = record(22, [0]);
const hatch = [record(39, [2, 2, 0xff, 3]), record(37, [2])];
const ordinary = emf([polygon16(tangle(3)), text]);
/** A few bytes each, which kept the converter busy for 9 seconds and more, or took gigabytes. */
const STALLS: Uint8Array[] = [
	// A dotted line to x = 2e9, drawn dash by dash, also as a raster operation.
	[record(38, [1, 2, 1, 0, 0]), record(37, [1]), record(27, [0, 70]), record(54, [2e9, 70])],
	[
		record(20, [7]),
		record(38, [1, 2, 1, 0, 0]),
		record(37, [1]),
		record(27, [0, 70]),
		record(54, [2e9, 70]),
	],
	[...hatch, record(43, [0, 0, 1e7, 1e7])],
	[
		record(
			118,
			[0, 0, 99, 99, 3, 1, 2, 0, 0, 0xff00, 0, 1e8, 0, 0xff00, 0, 0, 1e8, 0, 0xff00, 0, 1, 2],
		),
	],
].map((records) => emf([text, ...records]));

/** EMF+ objects that never end, each new number with the size it claims: 16 bytes for 2 MB. */
function continued(): Uint8Array {
	// Sizes that differ, since a part that packs too well is refused before it is read.
	const sizes = tangle(125_000, 1_000_000).flat();
	const comments = Array.from({ length: 125 }, (_, part) =>
		plus(
			...sizes
				.slice(part * 2000, (part + 1) * 2000)
				.map((size, index) => [
					(((0x8100 | (index & 1)) << 16) | 0x4008) >>> 0,
					16,
					4,
					1_000_000 + size,
				]),
		),
	);
	return emf([text, ...comments]);
}

/** A PNG of 4,000 by 4,000 pixels as far as its header says. */
function largePng(salt: number): string {
	const png = encodePng(1, 1, new Uint8Array(3).fill(salt));
	const view = new DataView(png.buffer, png.byteOffset);
	view.setUint32(16, 4000);
	view.setUint32(20, 4000);
	return btoa(String.fromCharCode(...png));
}

/** A picture that claims to come from a metafile, with `inside` as its artwork. */
function accepts(document: VisioDocument, inside: string): boolean {
	const bytes = new TextEncoder().encode(
		`<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4">${inside}</svg>`,
	);
	document.pages[0]!.shapes[0]!.image = {
		mimeType: 'image/svg+xml',
		sourceMimeType: 'image/x-emf',
		pixelWidth: 4,
		pixelHeight: 4,
		bytes,
	};
	try {
		assertViewableDocument(document);
		return true;
	} catch {
		return false;
	}
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'a metafile with a clip path of very many points does not stop the drawing from opening',
		limits: { ms: 4000, heapMb: 512 },
		async run() {
			const tangled = [record(59), polygon16(tangle(60_000)), record(60), record(67, [1])];
			return isShown(await open(emf([...tangled, polygon16(tangle(3)), text]), ordinary)).at(-1);
		},
		expected: true,
	},
	{
		name: 'tiny metafiles with very long lines, hatches and gradients open at once',
		limits: { ms: 2500, heapMb: 256 },
		run: async () => isShown(await open(...STALLS, ordinary)),
		expected: [true, true, true, true, true],
	},
	{
		name: 'an EMF+ object takes no memory for bytes it only claims',
		limits: { ms: 2500, heapMb: 256 },
		run: async () => isShown(await open(continued(), ordinary)).at(-1),
		expected: true,
	},
	{
		name: 'the pictures inside the picture of a metafile count as decoded pixels',
		limits: { ms: 2500, heapMb: 128 },
		async run() {
			const model = await open(ordinary);
			const pictures = (count: number) =>
				Array.from(
					{ length: count },
					(_, index) => `<image href="data:image/png;base64,${largePng(index)}"></image>`,
				).join('');
			return [accepts(model, pictures(2)), accepts(model, pictures(40))];
		},
		expected: [true, false],
	},
	{
		name: 'the picture of a metafile holds no address behind an entity, a prefix or a nested SVG',
		limits: { ms: 2500, heapMb: 128 },
		async run() {
			const model = await open(emf([polygon16(tangle(3)), record(22, [0])]));
			const nested = btoa('<svg xmlns="http://www.w3.org/2000/svg"><p/></svg>');
			return [
				'<path d="M0 0" fill="url(#a)"></path>',
				'<path d="M0 0" fill="&#117;rl(http://127.0.0.1/)"></path>',
				'<g xml:base="http://127.0.0.1/"></g>',
				'<g a:onload=""></g>',
				'<g xmlns="http://www.w3.org/1999/xhtml"></g>',
				`<image href="data:image/svg+xml;base64,${nested}"></image>`,
			].map((inside) => accepts(model, inside));
		},
		expected: [true, false, false, false, false, false],
	},
];
