import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { exportDocxPdf } from './export-pdf';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const txt = (text: string, props = '') =>
	`<w:p><w:pPr>${props}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const edge = (side: string, style: string) =>
	`<w:${side} w:val="${style}" w:sz="4" w:color="AB1000"/>`;
const cell = (width: number, content: string, border = '') =>
	`<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="${width}"/>${border ? `<w:tcBorders>${border}</w:tcBorders>` : ''}</w:tcPr>${content}</w:tc>`;
async function form(style: string) {
	const zip = new JSZip();
	const table = `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/>
<w:tblW w:type="dxa" w:w="9634"/>
<w:tblBorders>${['top', 'bottom', 'left', 'right'].map((side) => edge(side, 'single')).join('')}<w:insideV w:val="none"/></w:tblBorders></w:tblPr>
<w:tblGrid><w:gridCol w:w="2263"/><w:gridCol w:w="7371"/></w:tblGrid>
<w:tr>${cell(2263, txt('Left') + txt('Right', '<w:jc w:val="right"/>') + txt('Nine words', '<w:ind w:left="164"/>'))}${cell(7371, txt('Neighbor'))}</w:tr>
<w:tr>${cell(2263, txt('Below'), edge('right', style))}${cell(7371, txt('Beside'), edge('left', style))}</w:tr></w:tbl>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body>${table}
<w:sectPr><w:pgSz w:w="11900" w:h="16840"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="${W}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

const measurer = createFakeMeasurer({
	// 'Nine words', including its one space, just fits the correctly inset cell.
	charWidthFactor: 94.02 / (9.6 * 10),
});

function contents(bytes: Uint8Array): string {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (
			/\/Filter \/FlateDecode/.test(match[1]!) &&
			!/\/Subtype \/(Image|Form)|\/Length1|\/N 3/.test(match[1]!)
		)
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return streams.join('\n');
}

function positions(content: string) {
	const glyphs = [
		...content.matchAll(/1 0 0 -1 ([\d.]+) ([\d.]+) Tm[^\n]*? \((Left|Right|Nine ?|words)\) Tj/g),
	];
	return Object.fromEntries(glyphs.map(([, x, y, text]) => [text!.trim(), [Number(x), Number(y)]]));
}

it.each(['dotted', 'dashed', 'dashSmallGap'])(
	'keeps the native text frame and centers the %s vertical rule on the authored column',
	async (style) => {
		const solid = contents((await exportDocxPdf(await form('single'), { measurer })).bytes);
		const patterned = contents((await exportDocxPdf(await form(style), { measurer })).bytes);
		const position = positions(patterned);
		expect(Object.keys(position)).toEqual(['Left', 'Right', 'Nine', 'words']);
		expect(position).toEqual(positions(solid));
		expect(position.Nine?.[1]).toBe(position.words?.[1]);
		expect(position.Left![0]! * 0.75).toBeCloseTo(62.4, 1);
		// The vector PDF's CSS-pixel coordinate is scaled to points by its page transform.
		const [center] = [...patterned.matchAll(/([\d.]+) [\d.]+ m \1 [\d.]+ l S/g)];
		expect(Number(center?.[1]) * 0.75).toBeCloseTo(170.1, 1);
	},
);
