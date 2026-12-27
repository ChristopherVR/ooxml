import type { Mark } from 'prosemirror-model';
import { readTablesOfHtml } from '../../../docx/clipboard/page-tables';
import { pastedTable } from '../../../docx/clipboard/pasted-table';
import { readClipboardTable } from '../../../docx/clipboard/table-data';
import { normalizeWordClipboardHtml } from '../../../docx/clipboard/word-html';
import { runPropertiesMark } from '../../../docx/ui/run-extra-mark';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		// A character border's spacing was written into the span's style as it came from the page,
		// so text in its place added a declaration that loaded an address (js/xss-through-dom).
		name: 'run properties pasted from a page cannot add a declaration to the text',
		limits: { ms: 1500, heapMb: 128 },
		run() {
			const runProps = JSON.stringify({
				textBorder: { style: 'single', spacePoints: '0;background:url(https://tracker.test/p);' },
				fontSize: '1pt;background:url(https://tracker.test/p);',
				caps: true,
			});
			const attrs = runPropertiesMark.parseDOM?.[0]?.getAttrs?.({
				dataset: { runProps },
			} as unknown as HTMLElement & string);
			return runPropertiesMark.toDOM?.({ attrs } as unknown as Mark, true);
		},
		expected: [
			'span',
			{
				'data-run-props': '{"caps":true,"textBorder":{"style":"single"}}',
				style: 'text-transform:uppercase;border:0.5pt solid currentColor',
			},
			0,
		],
	},
	{
		// The code of a field was written again around each run of its result, so a small paste with
		// one long code and many runs grew to gigabytes.
		name: 'a long field code is not repeated around every run of a pasted result',
		limits: { ms: 3000, heapMb: 256 },
		run() {
			const runs = 20_000;
			const html =
				'<html xmlns:w="urn:schemas-microsoft-com:office:word"><body><p>' +
				`<!--[if supportFields]><span style='mso-element:field-begin'></span> QUOTE ${'x'.repeat(60_000)}` +
				`<span style='mso-element:field-separator'></span><![endif]-->${'<b>y</b>'.repeat(runs)}` +
				"<!--[if supportFields]><span style='mso-element:field-end'></span><![endif]-->" +
				'</p></body></html>';
			const pasted = normalizeWordClipboardHtml(html) ?? '';
			return { bounded: pasted.length < 2 * html.length, text: pasted.split('y').length - 1 };
		},
		expected: { bounded: true, text: 20_000 },
	},
	{
		// Every tag of a Word fragment went through all the tags still open around it.
		name: 'cells that never close do not make a pasted Word table slow',
		limits: { ms: 4000, heapMb: 256 },
		run() {
			const cells = '<td>a<!--[if x]>y<![endif]--></b>'.repeat(40_000);
			const html = `<html xmlns:w="urn:schemas-microsoft-com:office:word"><body><table><tr>${cells}`;
			return (normalizeWordClipboardHtml(html) ?? '').split('a').length > 40_000;
		},
		expected: true,
	},
	{
		// A table in the slice of a page came into the document with whatever its attributes held,
		// and spans of any size: both are read again and cut to what Word can hold.
		name: 'a pasted table brings only known properties, and no cells beyond its source',
		limits: { ms: 4000, heapMb: 256 },
		run() {
			const long = 'x'.repeat(60_000);
			const html = `<style>td{font-family:${long}}</style><table class=${long}>${'<td>'.repeat(20_000)}</table>`;
			const cell = { data: {}, colSpan: 1, rowSpan: 32_767, content: ['x'] };
			const { table } = pastedTable(
				't',
				readClipboardTable({ widthTwips: 1e12, sourceXml: '<x/>' }),
				[
					{ data: {}, cells: Array.from({ length: 1000 }, () => cell) },
					...Array.from({ length: 100_000 }, () => ({ data: {}, cells: [] })),
				],
			);
			return {
				read: readTablesOfHtml(html).length < 3_000_000,
				cells: table.rows.reduce((sum, cells) => sum + cells.length, 0),
				width: table.widthTwips,
				source: 'sourceXml' in table,
			};
		},
		expected: { read: true, cells: 100_063, width: 31_680, source: false },
	},
];
