import { describe, expect, it } from 'vitest';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import type { PptxData } from '../core/types';
import { exportPptxPdf } from './index';

const latin1 = (bytes: Uint8Array) => Buffer.from(bytes).toString('latin1');

const data: PptxData = {
	width: 960,
	height: 540,
	coreProperties: { title: 'Quarterly review', creator: 'A. Author', subject: 'Results' },
	slides: [
		{
			id: 's1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [
				{
					type: 'text',
					id: 'title',
					placeholderType: 'title',
					x: 20,
					y: 20,
					width: 500,
					height: 60,
					text: 'AB',
					textStyle: { fontFamily: 'Synth', fontSize: 24 },
				},
			],
		},
	],
} as unknown as PptxData;

const fonts = [{ family: 'Synth', data: syntheticTrueType() }];

/**
 * Save as PDF > Options: what each box really writes (the dialog and the vector export hand the
 * same flags to this writer), so a ticked box that wrote nothing would fail here.
 */
describe('Save as PDF publication options', () => {
	it('writes nothing extra by default', async () => {
		const raw = latin1((await exportPptxPdf(data, { fonts })).bytes);
		expect(raw).not.toContain('/StructTreeRoot');
		expect(raw).not.toContain('pdfaid');
		expect(raw).not.toContain('Quarterly review');
	});

	it('Document properties writes the deck title, author and subject', async () => {
		const raw = latin1((await exportPptxPdf(data, { fonts, documentProperties: true })).bytes);
		const hex = (text: string) =>
			Buffer.from(text, 'utf16le').swap16().toString('hex').toUpperCase();
		const has = (text: string) => raw.includes(`(${text})`) || raw.includes(`<FEFF${hex(text)}>`);
		expect(has('Quarterly review')).toBe(true);
		expect(has('A. Author')).toBe(true);
	});

	it('Document structure tags writes a tagged structure tree', async () => {
		const raw = latin1((await exportPptxPdf(data, { fonts, tagged: true })).bytes);
		expect(raw).toContain('/StructTreeRoot');
		expect(raw).toContain('/MarkInfo');
	});

	it('PDF/A-2u declares the part and level, and says when it is not conformant', async () => {
		const embedded = await exportPptxPdf(data, { fonts, pdfA: true });
		expect(latin1(embedded.bytes)).toContain(
			'<pdfaid:part>2</pdfaid:part><pdfaid:conformance>U</pdfaid:conformance>',
		);
		expect(latin1(embedded.bytes)).toContain('/OutputIntents');
		expect(embedded.report.pdfA).toStrictEqual({ part: 2, level: 'U', conformant: true });
		// No font file for the family: a standard font is not embedded, so the level drops to B.
		const standard = await exportPptxPdf(data, { pdfA: true });
		expect(standard.report.pdfA).toMatchObject({ part: 2, conformant: false });
	});
});
