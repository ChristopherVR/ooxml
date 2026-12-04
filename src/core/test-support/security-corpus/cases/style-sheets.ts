import { normalizeWordClipboardHtml } from '../../../docx/clipboard/index';
import type { SecurityCase } from '../case';

/** A style block of `length` characters without a brace: one pass reads it. */
const braceless = (length: number) => `<style>${'a'.repeat(length)}</style>`;

// `<style>` blocks of pasted HTML are attacker text. The rule reader once matched them
// with a pattern that re-scanned the rest of the block from every position, so a block without
// braces took time quadratic in its length.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a Word clipboard style block without braces is read in linear time',
		limits: { ms: 2_000, heapMb: 128 },
		run() {
			const html = `<html xmlns:w="urn:schemas-microsoft-com:office:word">${braceless(150_000)}<p class=MsoNormal>kept</p></html>`;
			return { kept: normalizeWordClipboardHtml(html)?.includes('kept') ?? false };
		},
		expected: { kept: true },
	},
];
