import { windows1252CodePoint } from '../../text/windows-1252';
import { rtfStart } from './rtf-header';

export type RtfControl = { kind: 'control'; word: string; value?: number };
export type RtfGroup = { kind: 'group'; items: RtfToken[] };
export type RtfToken =
	| RtfControl
	| RtfGroup
	| { kind: 'text'; data: string }
	| { kind: 'binary'; data: string };

export function parseRtf(bytes: Uint8Array): RtfGroup {
	const start = rtfStart(bytes);
	if (start === undefined) throw new Error('Invalid RTF header.');
	// Preserve bytes one for one. Text destinations select their own code pages.
	const chunks: string[] = [];
	for (let i = start; i < bytes.length; i += 8192)
		chunks.push(String.fromCharCode(...bytes.subarray(i, i + 8192)));
	const source = chunks.join('');
	const root: RtfGroup = { kind: 'group', items: [] };
	const stack = [root];
	const token =
		/[{}]|\\(?:([a-zA-Z]+)(-?\d+)? ?|'([0-9a-fA-F]{2})|([^\r\n]))|[^{}\\\r\n]+|[\r\n]+/gy;
	let count = 0;
	for (let offset = 1; offset < source.length;) {
		if (++count > 1_000_000) throw new Error('RTF contains too many tokens.');
		token.lastIndex = offset;
		const match = token.exec(source);
		if (!match) throw new Error('Invalid RTF control sequence.');
		offset = token.lastIndex;
		const group = stack[stack.length - 1]!;
		const [raw, word, number, hex, symbol] = match;
		if (raw === '{') {
			if (stack.length >= 256) throw new Error('RTF groups are nested too deeply.');
			const child: RtfGroup = { kind: 'group', items: [] };
			group.items.push(child);
			stack.push(child);
		} else if (raw === '}') {
			stack.pop();
			if (!stack.length) {
				if (source.slice(offset).trim()) throw new Error('Unexpected data after the RTF document.');
				return root;
			}
		} else if (word === 'bin') {
			const length = Number(number);
			if (!Number.isSafeInteger(length) || length < 0 || length > source.length - offset)
				throw new Error('Invalid RTF binary data length.');
			group.items.push({ kind: 'binary', data: source.slice(offset, offset + length) });
			offset += length;
		} else if (word || (symbol && !'{}\\'.includes(symbol))) {
			group.items.push({
				kind: 'control',
				word: word ?? symbol!,
				...(number === undefined ? {} : { value: Number(number) }),
			});
		} else if (hex || symbol || !/^[\r\n]/.test(raw)) {
			if (symbol === "'") throw new Error('Invalid RTF hexadecimal escape.');
			group.items.push({
				kind: 'text',
				data: hex ? String.fromCharCode(Number.parseInt(hex, 16)) : (symbol ?? raw),
			});
		}
	}
	throw new Error('Unterminated RTF group.');
}

export function control(group: RtfGroup, word: string): number | undefined {
	return group.items.find(
		(item): item is RtfControl => item.kind === 'control' && item.word === word,
	)?.value;
}

export function destination(group: RtfGroup): string | undefined {
	const first = group.items[0];
	const item = first?.kind === 'control' && first.word === '*' ? group.items[1] : first;
	return item?.kind === 'control' ? item.word : undefined;
}

/** RTF's <data> payload is either a \bin block or plain hexadecimal. */
export function rtfBinaryData(group: RtfGroup, limit: number): Uint8Array | undefined {
	const binary = group.items
		.filter((item) => item.kind === 'binary')
		.map((item) => item.data)
		.join('');
	const hex = binary
		? ''
		: group.items
				.filter((item) => item.kind === 'text')
				.map((item) => item.data)
				.join('')
				.replace(/\s/g, '');
	if (hex.length % 2 || /[^0-9a-f]/i.test(hex)) return;
	const length = binary.length || hex.length / 2;
	if (!length) return;
	if (length > limit) throw new Error('An RTF binary part exceeds the part size limit.');
	const data = new Uint8Array(length);
	for (let i = 0; i < data.length; i++)
		data[i] = binary ? binary.charCodeAt(i) : Number.parseInt(hex.slice(i * 2, i * 2 + 2), 16);
	return data;
}

const CODE_PAGES: Readonly<Record<number, string>> = {
	65001: 'utf-8',
	932: 'shift_jis',
	936: 'gbk',
	949: 'euc-kr',
	950: 'big5',
	10000: 'macintosh',
	874: 'windows-874',
	437: 'ibm437',
	850: 'ibm850',
};

export function rtfDecoder(page: number): (raw: string) => string {
	if (page === 1252)
		return (raw) =>
			raw.replace(/[\x80-\x9f]/g, (c) =>
				String.fromCharCode(windows1252CodePoint(c.charCodeAt(0))),
			);
	const decoder = new TextDecoder(CODE_PAGES[page] ?? `windows-${page}`);
	return (raw) => decoder.decode(Uint8Array.from(raw, (c) => c.charCodeAt(0)));
}
