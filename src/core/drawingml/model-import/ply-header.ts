import { damaged, tooLarge } from './source-model';
import { lineWords, wholeNumber } from './text-lines';

export type PlyScalar = 'i1' | 'u1' | 'i2' | 'u2' | 'i4' | 'u4' | 'f4' | 'f8';

export interface PlyProperty {
	readonly name: string;
	readonly type: PlyScalar;
	/** The type of the length in front of a list; absent for a single value. */
	readonly length?: PlyScalar;
}

export interface PlyElement {
	readonly name: string;
	readonly count: number;
	readonly properties: PlyProperty[];
}

export interface PlyHeader {
	readonly format: 'ascii' | 'little' | 'big';
	readonly elements: readonly PlyElement[];
	/** The file names a picture its texture coordinates belong to. */
	readonly namesTexture: boolean;
	/** Where the data starts. */
	readonly end: number;
}

const MAX_HEADER_BYTES = 64 * 1024;
const MAX_PROPERTIES = 256;

const SCALARS: ReadonlyMap<string, PlyScalar> = new Map([
	['char', 'i1'],
	['int8', 'i1'],
	['uchar', 'u1'],
	['uint8', 'u1'],
	['short', 'i2'],
	['int16', 'i2'],
	['ushort', 'u2'],
	['uint16', 'u2'],
	['int', 'i4'],
	['int32', 'i4'],
	['uint', 'u4'],
	['uint32', 'u4'],
	['float', 'f4'],
	['float32', 'f4'],
	['double', 'f8'],
	['float64', 'f8'],
]);

const FORMATS: ReadonlyMap<string, PlyHeader['format']> = new Map([
	['ascii', 'ascii'],
	['binary_little_endian', 'little'],
	['binary_big_endian', 'big'],
]);

export function readPlyHeader(bytes: Uint8Array): PlyHeader {
	const text = new TextDecoder('latin1').decode(bytes.subarray(0, MAX_HEADER_BYTES));
	if (!/^ply[\r\n]/.test(text)) damaged('The file is not a PLY model.');
	const elements: PlyElement[] = [];
	let format: PlyHeader['format'] | undefined;
	let namesTexture = false;
	let properties = 0;
	let at = 0;
	for (;;) {
		let end = at;
		while (end < text.length && text[end] !== '\n' && text[end] !== '\r') end++;
		if (end === text.length) return damaged('The PLY header does not end.');
		const [keyword, ...words] = lineWords(text.slice(at, end));
		at = end + (text[end] === '\r' && text[end + 1] === '\n' ? 2 : 1);
		if (keyword === 'end_header') break;
		if (keyword === 'format') format = FORMATS.get(words[0] ?? '');
		else if (keyword === 'comment') namesTexture ||= words[0]?.toLowerCase() === 'texturefile';
		else if (keyword === 'element') {
			const count = wholeNumber(words[1]);
			if (count < 0) damaged('A PLY element has a negative count.');
			elements.push({ name: words[0]!, count, properties: [] });
		} else if (keyword === 'property') {
			const element = elements.at(-1) ?? damaged('A PLY property has no element.');
			if (++properties > MAX_PROPERTIES) tooLarge('The PLY header has too many properties.');
			element.properties.push(readProperty(words));
		}
	}
	if (!format) return damaged('The PLY format is not known.');
	return { format, elements, namesTexture, end: at };
}

function readProperty(words: readonly string[]): PlyProperty {
	const list = words[0] === 'list';
	const [length, type, name] = list ? words.slice(1) : [undefined, words[0], words[1]];
	const scalar = SCALARS.get(type ?? '');
	const lengthScalar = SCALARS.get(length ?? '');
	if (!scalar || !name || (list && (!lengthScalar || lengthScalar.startsWith('f'))))
		return damaged('A PLY property has a type that is not known.');
	return { name, type: scalar, ...(lengthScalar ? { length: lengthScalar } : {}) };
}
