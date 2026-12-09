import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';

const slidePath = 'ppt/slides/slide1.xml';
const schemeFill = '<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>';
const downRgbFill = '<a:srgbClr val="224466"><a:alpha val="75000"/></a:srgbClr>';
const transparentFill = '<a:srgbClr val="CC6633"><a:alpha val="50000"/></a:srgbClr>';

async function fixture({
	themed = false,
	override = false,
}: { themed?: boolean; override?: boolean } = {}): Promise<ArrayBuffer> {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	try {
		data.slides.push(
			createSlide('Blank')
				.addText('Control title', { x: 20, y: 20, width: 180, height: 40 })
				.addTable(
					{ rows: [{ cells: [{ text: 'Original cell' }] }] },
					{
						x: 20,
						y: 80,
						width: 400,
						height: 120,
					},
				)
				.build(),
		);
		if (override) data.slides[0]!.clrMapOverride = { accent1: 'accent2' };
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		const slide = await zip.file(slidePath)!.async('string');
		expect(slide.match(/<a:tcPr\s*\/>|<a:tcPr(?:\s[^>]*?)?>.*?<\/a:tcPr>/gsu)).toHaveLength(1);
		zip.file(
			slidePath,
			slide.replace(
				/<a:tcPr\s*\/>|<a:tcPr(?:\s[^>]*?)?>.*?<\/a:tcPr>/su,
				'<a:tcPr>' +
					`<a:lnTlToBr w="19050"><a:solidFill>${themed ? schemeFill : downRgbFill}</a:solidFill><a:prstDash val="dash"/></a:lnTlToBr>` +
					`<a:lnBlToTr w="28575"><a:solidFill>${transparentFill}</a:solidFill></a:lnBlToTr>` +
					'</a:tcPr>',
			),
		);
		return zip.generateAsync({ type: 'arraybuffer' });
	} finally {
		handler.dispose();
	}
}

function cell(slide: PptxSlide) {
	const table = slide.elements.find((element) => element.type === 'table');
	if (table?.type !== 'table') {
		throw new Error('Expected a table on the test slide');
	}
	return table.tableData!.rows[0]!.cells[0]!;
}

describe('PowerPoint table cell diagonal colour save', () => {
	it.each([
		'move title',
		'edit cell text',
		'edit cell fill',
		'edit down width',
		'edit down colour',
		'edit up colour',
	] as const)('preserves unedited authored paint when we %s', async (edit) => {
		const handler = new PptxHandler();
		const reader = new PptxHandler();
		try {
			const { slides } = await handler.load(await fixture());
			const slide = slides[0]!;
			const title = slide.elements.find((element) => element.type === 'text')!;
			const source = cell(slide);
			const style = source.style!;
			const downColour = style.borderDiagDownColor!;
			expect(downColour).toBe('#224466');
			expect(style.borderDiagUpColor).toBe('#CC6633');

			if (edit === 'move title') title.x += 10;
			if (edit === 'edit cell text') source.text = 'Changed cell';
			if (edit === 'edit cell fill') {
				style.fillMode = 'solid';
				style.backgroundColor = '#553311';
			}
			if (edit === 'edit down width') style.borderDiagDownWidth = 4;
			if (edit === 'edit down colour') style.borderDiagDownColor = '#347931';
			if (edit === 'edit up colour') style.borderDiagUpColor = '#115599';

			const saved = await handler.save(slides);
			const zip = await JSZip.loadAsync(saved);
			const xml = await zip.file(slidePath)!.async('string');
			const down = xml.match(/<a:lnTlToBr\b[^>]*>.*?<\/a:lnTlToBr>/su)?.[0];
			const up = xml.match(/<a:lnBlToTr\b[^>]*>.*?<\/a:lnBlToTr>/su)?.[0];
			expect(down).toMatch(/<a:prstDash val="dash"(?:\/>|><\/a:prstDash>)/u);
			if (edit === 'edit down colour') {
				expect(down).toContain('<a:srgbClr val="347931"');
				expect(down).not.toContain('<a:alpha');
			} else {
				expect(down).toContain('<a:srgbClr val="224466"><a:alpha val="75000"');
			}
			if (edit === 'edit up colour') {
				expect(up).toContain('<a:srgbClr val="115599"');
				expect(up).not.toContain('<a:alpha');
			} else {
				expect(up).toContain('<a:srgbClr val="CC6633"><a:alpha val="50000"');
			}
			const reopened = (await reader.load(new Uint8Array(saved).buffer)).slides[0]!;
			const next = cell(reopened);
			expect(next.style).toMatchObject({
				borderDiagDownColor: edit === 'edit down colour' ? '#347931' : downColour,
				borderDiagUpColor: edit === 'edit up colour' ? '#115599' : '#CC6633',
				borderDiagDownWidth: edit === 'edit down width' ? 4 : 2,
				borderDiagUpWidth: 3,
			});
			expect(next.text).toBe(edit === 'edit cell text' ? 'Changed cell' : 'Original cell');
			if (edit === 'move title') {
				expect(reopened.elements.find((element) => element.type === 'text')?.x).toBe(title.x);
			}
			if (edit === 'edit cell fill') expect(next.style?.backgroundColor).toBe('#553311');
		} finally {
			handler.dispose();
			reader.dispose();
		}
	});

	it('changes a slide override diagonal to an explicit RGB equal to the default theme colour', async () => {
		const standard = new PptxHandler();
		const handler = new PptxHandler();
		const reader = new PptxHandler();
		try {
			const globalRgb = cell((await standard.load(await fixture({ themed: true }))).slides[0]!)
				.style!.borderDiagDownColor!;
			const { slides } = await handler.load(await fixture({ themed: true, override: true }));
			const style = cell(slides[0]!).style!;
			expect(style.borderDiagDownColor).toBeDefined();
			expect(style.borderDiagDownColor).not.toBe(globalRgb);
			style.borderDiagDownColor = globalRgb;
			const bytes = await handler.save(slides);
			const zip = await JSZip.loadAsync(bytes);
			const xml = await zip.file(slidePath)!.async('string');
			const line = xml.match(/<a:lnTlToBr\b[^>]*>.*?<\/a:lnTlToBr>/su)?.[0];
			expect(line).toContain(`<a:srgbClr val="${globalRgb.slice(1)}"`);
			expect(line).not.toContain('<a:schemeClr');
			const saved = await reader.load(new Uint8Array(bytes).buffer);
			expect(cell(saved.slides[0]!).style?.borderDiagDownColor).toBe(globalRgb);
		} finally {
			standard.dispose();
			handler.dispose();
			reader.dispose();
		}
	});
});
