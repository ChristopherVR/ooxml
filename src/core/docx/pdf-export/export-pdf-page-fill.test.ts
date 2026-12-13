// @vitest-environment jsdom
import { inflateSync } from 'node:zlib';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { createFakeMeasurer } from '../layout/index';
import { loadDocx } from '../parse';
import { exportDocxPdf } from './export-pdf';

// Gradient, texture, picture and pattern page fills (Design > Page Color > Fill Effects) over the page
// colour on every page.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"`;
const measurer = createFakeMeasurer();

async function exported(fill: string, png = encodePng(2, 2, new Uint8Array(12).fill(90))) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:background w:color="FFCC00"><v:background fillcolor="#fc0">${fill}</v:background></w:background><w:body><w:p><w:r><w:t>Page</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="${R}/image" Target="media/image1.png"/></Relationships>`,
	);
	zip.file('word/media/image1.png', png);
	const { model, media } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const { bytes, report } = await exportDocxPdf(model, { measurer, media: media! });
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (/\/Subtype \/Image/.test(match[1]!) || /\/Length1/.test(match[1]!)) continue;
		if (/\/Filter \/FlateDecode/.test(match[1]!))
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return { raw, content: streams.join('\n'), notes: report.notes };
}

const draws = (content: string) => content.match(/ Do$/gm)?.length ?? 0;

describe('exportDocxPdf page fills', () => {
	it('shades a gradient page over the page colour', async () => {
		const { raw, content } = await exported('<v:fill color2="#06f" type="gradient"/>');
		expect(content).toMatch(/ sh$/m);
		expect(raw).toMatch(/\/ShadingType 2/);
	});

	it('draws a rectangular radial gradient as a circular one and says so', async () => {
		const { raw, notes } = await exported(
			'<v:fill color2="black" focusposition=".5,.5" type="gradientRadial"/>',
		);
		expect(raw).toMatch(/\/ShadingType 3/);
		expect(notes).toContain('A rectangular radial page gradient is drawn as a circular one.');
	});

	it('stretches a picture over the page and repeats a texture at its own size', async () => {
		const png = encodePng(96, 96, new Uint8Array(96 * 96 * 3).fill(90));
		const frame = await exported('<v:fill r:id="rId9" type="frame"/>', png);
		expect(draws(frame.content)).toBe(1);
		expect(frame.content).toContain('612 0 0 -792 0 792 cm');
		// A 96 px texture is one inch: 9 columns by 11 rows cover a Letter page.
		const tile = await exported('<v:fill r:id="rId9" type="tile"/>', png);
		expect(draws(tile.content)).toBe(99);
		expect(tile.content).toContain('72 0 0 -72 72 216 cm');
	});

	it('repeats a pattern over the page in its two colours', async () => {
		const png = encodePng(8, 8, new Uint8Array(8 * 8 * 3).fill(0));
		const { content } = await exported('<v:fill r:id="rId9" type="pattern" color2="white"/>', png);
		// The 8 px pattern is drawn as 128 px pictures (96 pt): 7 columns by 9 rows.
		expect(draws(content)).toBe(63);
		expect(content).toContain('96 0 0 -96 96 192 cm');
	});

	it('keeps the page colour when the picture cannot be read', async () => {
		const { content, notes } = await exported(
			'<v:fill r:id="rId9" type="frame"/>',
			new Uint8Array([1, 2, 3]),
		);
		expect(draws(content)).toBe(0);
		expect(notes).toContain(
			'The page background fill could not be drawn, so pages show the page colour.',
		);
	});
});
