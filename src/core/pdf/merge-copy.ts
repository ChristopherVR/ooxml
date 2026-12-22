/**
 * Copies objects of one PDF into another file under new numbers (ISO 32000-1 section 7.3). Streams
 * keep their encoded bytes. References are followed one object at a time from a queue, within an
 * object, byte and time limit, since a hostile file can point many numbers at one large stream.
 */
import type { PdfDocument } from './document';
import {
	isDict,
	isName,
	PdfName,
	PdfRef,
	PdfStream,
	PdfString,
	type PdfDict,
	type PdfValue,
} from './objects';

const MAX_DEPTH = 128;
const latin = (text: string): Uint8Array => Uint8Array.from(text, (char) => char.charCodeAt(0));

/** What copying one file may cost. */
export interface PdfCopyLimits {
	maxObjects: number;
	maxBytes: number;
	/** On one page. */
	maxAnnotations: number;
	/** Milliseconds, checked between objects. */
	maxTime: number;
}

/** The bytes of a new PDF: numbered objects, then the cross-reference table. */
export class PdfObjectWriter {
	readonly #chunks: Uint8Array[] = [];
	readonly #offsets: number[] = [0];
	#length = 0;
	constructor() {
		this.#emit(latin('%PDF-1.7\n%\xe2\xe3\xcf\xd3\n'));
	}
	get length(): number {
		return this.#length;
	}
	#emit(bytes: Uint8Array): void {
		this.#chunks.push(bytes);
		this.#length += bytes.length;
	}
	allocate(): number {
		return this.#offsets.push(0) - 1;
	}
	object(id: number, body: string, stream?: Uint8Array): void {
		this.#offsets[id] = this.#length;
		this.#emit(latin(`${id} 0 obj\n${body}\n${stream ? 'stream\n' : ''}`));
		if (stream) this.#emit(stream);
		this.#emit(latin(`${stream ? '\nendstream\n' : ''}endobj\n`));
	}
	/** Close the file. A number allocated and never written reads as null. */
	finish(trailer: string): Uint8Array<ArrayBuffer> {
		const start = this.#length;
		const rows = this.#offsets.map((offset, id) =>
			id && offset
				? `${String(offset).padStart(10, '0')} 00000 n \n`
				: `0000000000 ${id ? '00000' : '65535'} f \n`,
		);
		this.#emit(
			latin(
				`xref\n0 ${rows.length}\n${rows.join('')}trailer\n<< /Size ${rows.length} ${trailer} >>\nstartxref\n${start}\n%%EOF\n`,
			),
		);
		const out = new Uint8Array(this.#length);
		let at = 0;
		for (const chunk of this.#chunks) {
			out.set(chunk, at);
			at += chunk.length;
		}
		return out;
	}
}

/** A name, which the reader decoded as UTF-8; the bytes of one that was not UTF-8 are lost. */
function name(value: string): string {
	if (value.includes('\ufffd')) throw new Error('The PDF has a name that cannot be copied.');
	if (/^[\w.+\-*,]+$/.test(value)) return `/${value}`;
	let out = '/';
	for (const byte of new TextEncoder().encode(value))
		out +=
			byte > 0x20 && byte < 0x7f && !'#()<>[]{}/%'.includes(String.fromCharCode(byte))
				? String.fromCharCode(byte)
				: `#${byte.toString(16).padStart(2, '0')}`;
	return out;
}

/** Entries of a stream dictionary that lead out of the drawing: other files, metadata, structure. */
const STREAM_DROPPED = new Set([
	'Length',
	// Data in another file, which a viewer would go and read.
	'F',
	'FFilter',
	'FDecodeParms',
	'Ref',
	'OPI',
	'AF',
	'Metadata',
	'PieceInfo',
	'StructParent',
	'StructParents',
]);

/** Objects written anew (the page tree) or not drawn at all (attached files). */
const NOT_COPIED = ['Page', 'Pages', 'Catalog', 'Filespec', 'EmbeddedFile'];

export class PdfCopier {
	readonly #ids = new Map<string, number>();
	readonly #queue: PdfRef[] = [];
	readonly #shared = new Map<PdfDict, number>();
	readonly #start: number;
	#objects = 0;
	#bytes = 0;
	constructor(
		readonly source: PdfDocument,
		readonly target: PdfObjectWriter,
		readonly limits: PdfCopyLimits,
	) {
		this.#start = Date.now();
	}
	/** The new number of a referenced object, which `flush` then copies. */
	reference(ref: PdfRef): number {
		let id = this.#ids.get(ref.key);
		if (id === undefined) {
			if (++this.#objects > this.limits.maxObjects)
				throw new Error('The PDF has too many objects.');
			id = this.target.allocate();
			this.#ids.set(ref.key, id);
			this.#queue.push(ref);
		}
		return id;
	}
	/** A value as PDF syntax, its references renumbered. A direct stream cannot occur in a value. */
	text(value: PdfValue | undefined, depth = 0): string {
		if (depth > MAX_DEPTH) throw new Error('The PDF nests values too deeply.');
		if (value === null || value === undefined || value instanceof PdfStream) return 'null';
		if (typeof value === 'boolean') return String(value);
		if (typeof value === 'number') return number(value);
		if (value instanceof PdfName) return name(value.name);
		if (value instanceof PdfString)
			return `<${Array.from(value.bytes, (byte) => byte.toString(16).padStart(2, '0')).join('')}>`;
		if (value instanceof PdfRef) return `${this.reference(value)} 0 R`;
		if (Array.isArray(value))
			return `[${value.map((item) => this.text(item, depth + 1)).join(' ')}]`;
		return this.dictionary(value, undefined, depth);
	}
	dictionary(dict: PdfDict, dropped?: ReadonlySet<string>, depth = 0): string {
		let out = '<<';
		for (const [key, item] of dict)
			if (!dropped?.has(key)) out += ` ${name(key)} ${this.text(item, depth + 1)}`;
		return `${out} >>`;
	}
	/** A dictionary that many pages inherit, written once: the number of its object. */
	shared(dict: PdfDict): number {
		let id = this.#shared.get(dict);
		if (id === undefined) {
			id = this.target.allocate();
			this.#shared.set(dict, id);
			this.write(id, this.text(dict));
		}
		return id;
	}
	/** Write an object made for this file, counted against its limits. */
	write(id: number, body: string, stream?: Uint8Array): void {
		this.checkTime();
		this.#bytes += body.length + (stream?.length ?? 0);
		if (this.#bytes > this.limits.maxBytes) throw new Error('The PDF unpacks to too much data.');
		this.target.object(id, body, stream);
	}
	checkTime(): void {
		if (Date.now() - this.#start > this.limits.maxTime)
			throw new Error('Copying the PDF takes too long.');
	}
	/** Copy every object referred to so far, and what those refer to. */
	async flush(): Promise<void> {
		for (let ref = this.#queue.pop(); ref; ref = this.#queue.pop()) {
			const id = this.#ids.get(ref.key)!;
			const value = await this.source.resolve(ref);
			const dict = value instanceof PdfStream ? value.dict : value;
			if (isDict(dict) && NOT_COPIED.some((type) => isName(dict.get('Type'), type)))
				this.write(id, 'null');
			else if (value instanceof PdfStream)
				this.write(
					id,
					`${this.dictionary(value.dict, STREAM_DROPPED).slice(0, -2)}/Length ${value.raw.length} >>`,
					value.raw,
				);
			else this.write(id, this.text(value));
		}
	}
}

function number(value: number): string {
	if (!Number.isFinite(value)) return '0';
	return Number.isInteger(value) && Math.abs(value) < 1e15
		? String(value)
		: String(Number(value.toFixed(6))).includes('e')
			? '0'
			: String(Number(value.toFixed(6)));
}
