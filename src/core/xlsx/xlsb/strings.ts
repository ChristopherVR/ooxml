// Strings of [MS-XLSB]: `RichStr` (2.5.125) as the shared string table (`xl/sharedStrings.bin`),
// rich-text cells and comments store it. Formatting runs become model rich text with the run's
// font; phonetic guides (`fExtStr`) are not modelled and are reported.
import type { Font, RichTextRun } from '../model';
import { RT } from './ids';
import { Cursor, readRecords } from './records';

export interface XlsbString {
	text: string;
	runs?: RichTextRun[];
	/** The string carried phonetic guide data, which is not loaded. */
	phonetic?: true;
}

/** `RichStr`: flags, the text, then formatting runs (`StrRun`: start and font index). */
export function readRichStr(cursor: Cursor, fonts: readonly Font[]): XlsbString {
	const flags = cursor.u8();
	const text = cursor.wide();
	const out: XlsbString = { text };
	if (flags & 0x02) out.phonetic = true;
	if (!(flags & 0x01)) return out;
	const count = cursor.u32();
	if (count * 4 > cursor.remaining) cursor.skip(cursor.remaining + 1);
	const starts: { at: number; font: number }[] = [];
	for (let i = 0; i < count; i++) starts.push({ at: cursor.u16(), font: cursor.u16() });
	const runs: RichTextRun[] = [];
	const first = starts[0]?.at ?? text.length;
	if (first > 0) runs.push({ text: text.slice(0, Math.min(first, text.length)) });
	starts.forEach((start, i) => {
		const end = Math.min(starts[i + 1]?.at ?? text.length, text.length);
		if (start.at >= end) return;
		const font = fonts[start.font];
		runs.push(
			font ? { text: text.slice(start.at, end), font } : { text: text.slice(start.at, end) },
		);
	});
	if (runs.length > 1 || runs[0]?.font) out.runs = runs;
	return out;
}

/** Reads `xl/sharedStrings.bin`. */
export function readSharedStrings(
	bytes: Uint8Array | undefined,
	part: string,
	maxRecords: number,
	fonts: readonly Font[],
): XlsbString[] {
	if (!bytes) return [];
	const strings: XlsbString[] = [];
	for (const record of readRecords(bytes, part, maxRecords))
		if (record.type === RT.sstItem) strings.push(readRichStr(new Cursor(record.data, part), fonts));
	return strings;
}
