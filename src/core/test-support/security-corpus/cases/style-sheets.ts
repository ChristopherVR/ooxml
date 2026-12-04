import { normalizeWordClipboardHtml } from '../../../docx/clipboard/index';
import { emailHtmlBlocks } from '../../../email/html-flow';
import type { SecurityCase } from '../case';

/** What printing a mail body does with its style sheet: how many blocks, and whether it was cut. */
function printSheet(html: string) {
	const flow = emailHtmlBlocks(html);
	return {
		blocks: flow.blocks.length,
		limited: flow.simplified.some((note) => /too large/.test(note)),
	};
}

/** A style block of `length` characters without a brace: one pass reads it. */
const braceless = (length: number) => `<style>${'a'.repeat(length)}</style>`;

// `<style>` blocks of pasted HTML are attacker text. The rule reader once matched them
// with a pattern that re-scanned the rest of the block from every position, so a block without
// braces took time quadratic in its length. A mail body's sheet is matched against every element:
// it once gathered and sorted every rule for each element, so rules times elements was unbounded.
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
	{
		name: 'a mail style sheet of universal rules is matched once per kind of element',
		limits: { ms: 3_000, heapMb: 256 },
		run: () =>
			printSheet(
				`<style>${'*{color:#000;margin:1px}'.repeat(2000)}</style>${'<span>a</span>'.repeat(20_000)}`,
			),
		expected: { blocks: 1, limited: true },
	},
	{
		name: 'mail elements with distinct classes stop matching at the cascade work limit',
		limits: { ms: 3_000, heapMb: 256 },
		run() {
			const rules = Array.from({ length: 2000 }, (_, index) => `p.c${index},p{color:red}`);
			const body = Array.from({ length: 20_000 }, (_, index) => `<p class=u${index}>a</p>`);
			return printSheet(`<style>${rules.join('')}</style>${body.join('')}`);
		},
		expected: { blocks: 20_000, limited: true },
	},
];
