// Generated metafiles only; no bytes of a converter or of a sample file.
import { record } from './emf-admission.test-fixtures';
import { fixture, relations, shape } from './test-fixtures';

/** Points that cross each other everywhere, the slowest figure to draw. */
export const tangle = (count: number, side = 100): [number, number][] => {
	let seed = 7;
	const next = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) >> 8) % side;
	return Array.from({ length: count }, () => [next(), next()]);
};

const VERSION = 0xdbc01002;
/** A comment with EMF+ records. */
export const plus = (...records: number[][]): Uint8Array => {
	const words = [0x2b464d45, ...records.flat()];
	return record(70, [words.length * 4, ...words]);
};
export const plusRecord = (type: number, flags: number, words: number[]): number[] => [
	((flags << 16) | type) >>> 0,
	12 + words.length * 4,
	words.length * 4,
	...words,
];
/** An EMF+ object of a kind: 1 brush, 2 pen, 3 path, 5 picture. */
export const plusObject = (kind: number, words: number[]): number[] =>
	plusRecord(0x4008, (kind << 8) | 1, [VERSION, ...words]);
export const plusBrush = (words: number[]): number[] => plusObject(1, words);
/** The data of a path of lines behind its version. */
export function plusPath(count: number): number[] {
	const types = new Uint8Array(Math.ceil(count / 4) * 4).fill(1, 1, count);
	return [
		count,
		0x4000,
		...tangle(count).map(([x, y]) => x | (y << 16)),
		...new Uint32Array(types.buffer),
	];
}

export const wmfRecord = (type: number, words: number[]): number[] => {
	const size = 3 + words.length;
	return [size & 0xffff, size >>> 16, type, ...words];
};
export function windowsMetafile(...records: number[][]): Uint8Array {
	const body = [...records, wmfRecord(0, [])].flat();
	const size = 9 + body.length;
	const header = [1, 9, 0x300, size & 0xffff, size >>> 16, 1, 0xffff, 0, 0];
	return new Uint8Array(new Uint16Array([...header, ...body]).buffer);
}
/** A Windows metafile with the header that gives its size, 100 by 100 units. */
export function placed(wmf: Uint8Array): Uint8Array {
	const header = new Uint16Array([0xcdd7, 0x9ac6, 0, 0, 0, 100, 100, 96, 0, 0, 0]);
	header[10] = header.slice(0, 10).reduce((sum, word) => sum ^ word, 0);
	const bytes = new Uint8Array(22 + wmf.length);
	bytes.set(new Uint8Array(header.buffer));
	bytes.set(wmf, 22);
	return bytes;
}
/** What `GetWinMetaFileBits` writes: a Windows metafile with the original in its comments. */
export function wmfCarrying(
	emf: Uint8Array,
	{ placeable = false, missing = 0 }: { placeable?: boolean; missing?: number } = {},
): Uint8Array {
	const CHUNK = 8192;
	const chunks = Math.ceil(emf.length / CHUNK);
	const records = Array.from({ length: chunks - missing }, (_, index) => {
		const data = emf.subarray(index * CHUNK, (index + 1) * CHUNK);
		const bytes = new Uint8Array(4 + 34 + data.length);
		const view = new DataView(bytes.buffer);
		view.setUint16(0, 15, true);
		view.setUint16(2, 34 + data.length, true);
		view.setUint32(4, 0x43464d57, true);
		view.setUint32(8, 1, true);
		view.setUint32(12, 0x10000, true);
		view.setUint32(22, chunks, true);
		view.setUint32(26, data.length, true);
		view.setUint32(30, emf.length - index * CHUNK - data.length, true);
		view.setUint32(34, emf.length, true);
		bytes.set(data, 38);
		return wmfRecord(0x0626, [...new Uint16Array(bytes.buffer)]);
	});
	const wmf = windowsMetafile(...records);
	return placeable ? placed(wmf) : wmf;
}

/** A drawing of `files`, with a shape for each index of `placed`. */
export const metafileDrawing = (files: Uint8Array[], placed = files.map((_, index) => index)) =>
	fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${placed
					.map((file, index) =>
						shape(
							String(index + 1),
							`<ForeignData ForeignType="EnhMetaFile"><Rel r:id="m${file}"/></ForeignData>`,
						),
					)
					.join('')}</Shapes>`,
			},
		],
		edit: (zip) => {
			zip.file(
				'visio/pages/_rels/page1.xml.rels',
				relations(
					files
						.map(
							(_, index) =>
								`<Relationship Id="m${index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${index}.emf"/>`,
						)
						.join(''),
				),
			);
			files.forEach((bytes, index) => zip.file(`visio/media/${index}.emf`, bytes));
		},
	});
