import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../../docx/model';
import { exportDocxPdf } from '../../docx/pdf-export/index';
import { exportEmailPdf } from '../../email/pdf-export';
import type { EmailMessage } from '../../email/model';
import { exportPptxPdf } from '../../pptx/pdf-export/index';
import type { PptxData } from '../../pptx/core/types';
import { createWorkbook, putCell } from '../../xlsx/index';
import { exportXlsxPdf } from '../../xlsx/pdf-export/index';
import { cffKeying } from '../../text/truetype/cff';
import { entry, join, writeIndex } from '../../text/truetype/cff-write';
import { parseTrueType } from '../../text/truetype/parse';
import { writeSfnt } from '../../text/truetype/sfnt-write';
import { syntheticOpenType } from '../../text/truetype/test-support/synthetic-opentype';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { PdfEmbeddedFont, loadOpenTypeReader } from './pdf-embedded-font';
import { glyphSegments } from './pdf-glyph-outlines';

const latin = (bytes: Uint8Array) => Buffer.from(bytes).toString('latin1');

function otfWithCubicGlyph(): Uint8Array {
	const glyph = [
		139,
		139,
		21, // rmoveto (0, 0)
		149,
		159,
		169,
		179,
		189,
		199,
		8, // rrcurveto (10,20,30,40,50,60)
		14,
	];
	const header = Uint8Array.from([1, 0, 4, 4]);
	const nameIndex = writeIndex([Uint8Array.from([0x53, 0x79, 0x6e])]);
	const stringIndex = writeIndex([]);
	const globalIndex = writeIndex([]);
	const csIndex = writeIndex([
		Uint8Array.from([14]),
		Uint8Array.from(glyph),
		Uint8Array.from([14]),
		Uint8Array.from([14]),
	]);
	const dummyTop = writeIndex([entry(17, 0)]);
	const csAt =
		header.length + nameIndex.length + dummyTop.length + stringIndex.length + globalIndex.length;
	const cff = join([
		header,
		nameIndex,
		writeIndex([entry(17, csAt)]),
		stringIndex,
		globalIndex,
		csIndex,
	]);
	const base = parseTrueType(syntheticTrueType())!;
	const tables = [...base.tables]
		.filter(([name]) => name !== 'glyf' && name !== 'loca')
		.map(([name, { offset, length }]) => [name, base.data.slice(offset, offset + length)] as const);
	const bytes = writeSfnt([['CFF ', cff], ...tables]);
	bytes.set([0x4f, 0x54, 0x54, 0x4f]);
	return bytes;
}

describe('OpenType CFF embedding across PDF exports', () => {
	const otf = syntheticOpenType();
	const fonts = [{ family: 'Synthetic', data: otf }] as const;

	it('maps cubic CFF glyph outlines straight and bent in glyphSegments', async () => {
		const reader = await loadOpenTypeReader();
		const embedded = PdfEmbeddedFont.create(
			{ family: 'Synthetic', data: otfWithCubicGlyph() },
			undefined,
			undefined,
			undefined,
			undefined,
			undefined,
			reader,
		)!;
		const straight = glyphSegments(embedded, 1, 1000, 0, (u, v) => [u, v]);
		expect(straight.filter((s) => s.t === 'C')).toHaveLength(1);
		const bent = glyphSegments(embedded, 1, 1000, 0, (u, v) => [u, v], { bend: true });
		expect(bent.filter((s) => s.t === 'C')).toHaveLength(2);
		expect(parseTrueType(otfWithCubicGlyph(), { cff: cffKeying })).toBeDefined();
	});

	it('embeds OpenType CFF fonts in Word PDF export', async () => {
		const model: DocumentModel = {
			page: {
				width: 816,
				height: 1056,
				marginTop: 96,
				marginBottom: 96,
				marginLeft: 96,
				marginRight: 96,
			},
			blocks: [
				{
					type: 'paragraph',
					id: 'p1',
					runs: [{ text: 'AB', fontFamily: 'Synthetic', fontSize: 12 }],
				},
			],
			warnings: [],
		};
		const { bytes } = await exportDocxPdf(model, { fonts });
		const pdf = latin(bytes);
		expect(pdf.startsWith('%PDF-1.6')).toBe(true);
		expect(pdf).toContain('/Subtype /OpenType');
	});

	it('embeds OpenType CFF fonts in Excel PDF export', async () => {
		const workbook = createWorkbook();
		const sheet = workbook.sheets[0]!;
		putCell(sheet, 0, 0, { value: 'AB' });
		const { bytes } = await exportXlsxPdf(workbook, {
			fonts,
			fontSubstitutions: { Calibri: 'Synthetic', 'Aptos Narrow': 'Synthetic' },
		});
		const pdf = latin(bytes);
		expect(pdf.startsWith('%PDF-1.6')).toBe(true);
		expect(pdf).toContain('/Subtype /OpenType');
	});

	it('embeds OpenType CFF fonts in PowerPoint PDF export', async () => {
		const presentation: PptxData = {
			width: 960,
			height: 540,
			slides: [
				{
					id: 'ppt/slides/slide1.xml',
					rId: 'rId1',
					slideNumber: 1,
					elements: [
						{
							id: 'el1',
							type: 'text',
							x: 40,
							y: 40,
							width: 300,
							height: 80,
							text: 'AB',
							textStyle: { fontFamily: 'Synthetic', fontSize: 24 },
							textSegments: [{ text: 'AB', style: { fontFamily: 'Synthetic', fontSize: 24 } }],
						},
					],
				},
			],
		};
		const { bytes } = await exportPptxPdf(presentation, { fonts });
		const pdf = latin(bytes);
		expect(pdf.startsWith('%PDF-1.6')).toBe(true);
		expect(pdf).toContain('/Subtype /OpenType');
	});

	it('embeds OpenType CFF fonts in e-mail PDF export', async () => {
		const message: EmailMessage = {
			format: 'eml',
			subject: 'AB',
			from: { address: 'a@example.com' },
			to: [],
			cc: [],
			bcc: [],
			headers: [],
			body: { text: 'AB' },
			attachments: [],
			warnings: [],
		};
		const { bytes } = await exportEmailPdf(message, {
			fonts,
			fontFamily: 'Synthetic',
		});
		const pdf = latin(bytes);
		expect(pdf.startsWith('%PDF-1.6')).toBe(true);
		expect(pdf).toContain('/Subtype /OpenType');
	});
});
