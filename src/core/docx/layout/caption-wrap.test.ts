import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { textBoxLayoutFixture, type FixtureBox } from '../test-support/text-box-layout-fixture';
import { layoutDocumentModel } from './index';

const EMU_PER_INCH = 914400;
const paragraph = (text: string, properties = '') =>
	`<w:p>${properties}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const heading = paragraph('Heading after', '<w:pPr><w:keepNext/></w:pPr>');

async function captionLayout(autofit: NonNullable<FixtureBox['autofit']>, nearPageEnd = false) {
	const caption: FixtureBox = {
		id: 2,
		name: 'Caption',
		x: -82550 / EMU_PER_INCH,
		y: (nearPageEnd ? 3322320 : 4062730) / EMU_PER_INCH,
		width: 5805170 / EMU_PER_INCH,
		height: 635 / EMU_PER_INCH,
		outline: 0,
		autofit,
		bodyPr: { lIns: '0', rIns: '0', tIns: '0', bIns: '0' },
		content: paragraph('Caption line', '<w:pPr><w:pStyle w:val="Caption"/></w:pPr>'),
	};
	const rectangle: FixtureBox = {
		...caption,
		id: 1,
		name: 'Rectangle',
		y: (nearPageEnd ? 415290 : 218440) / EMU_PER_INCH,
		height: (nearPageEnd ? 2849880 : 3785870) / EMU_PER_INCH,
		autofit: 'noAutofit',
		content: '',
	};
	const zip = await JSZip.loadAsync(await textBoxLayoutFixture([rectangle, caption]));
	const doc = await zip.file('word/document.xml')!.async('string');
	zip.file(
		'word/document.xml',
		doc
			.replace('<w:body>', '<w:body>' + (nearPageEnd ? paragraph('Filler').repeat(18) : ''))
			.replaceAll('positionH relativeFrom="page"', 'positionH relativeFrom="column"')
			.replaceAll('positionV relativeFrom="page"', 'positionV relativeFrom="paragraph"')
			.replaceAll('<wp:wrapNone/>', '<wp:wrapTopAndBottom/>')
			.replace('<wps:txbx><w:txbxContent></w:txbxContent></wps:txbx>', '')
			.replace(
				'Text box layout: each box is placed on the page in front of the text.',
				'Anchor paragraph text that runs on. '.repeat(nearPageEnd ? 5 : 10).trimEnd(),
			)
			.replace('<w:sectPr>', heading + paragraph('Body after 1') + '<w:sectPr>')
			.replace('w:w="12240" w:h="15840"', 'w:w="11906" w:h="16658"')
			.replaceAll('="1440"', '="1417"'),
	);
	const styles = await zip.file('word/styles.xml')!.async('string');
	zip.file(
		'word/styles.xml',
		styles
			.replace('w:after="0" w:line="240"', 'w:after="160" w:line="259"')
			.replace(
				'</w:styles>',
				'<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/>' +
					'<w:pPr><w:spacing w:after="200" w:line="240" w:lineRule="auto"/></w:pPr>' +
					'<w:rPr><w:i/><w:sz w:val="18"/></w:rPr></w:style></w:styles>',
			),
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return layoutDocumentModel(model, createEstimatedMeasurer());
}

type Page = Awaited<ReturnType<typeof captionLayout>>['pages'][number];
const paragraphs = (page: Page) =>
	page.columns.flatMap(({ blocks }) => blocks.filter((block) => block.kind === 'paragraph'));

function paragraphNames(page: Page) {
	return paragraphs(page).map(({ lines }) => lines[0]?.fragments.map(({ text }) => text).join(''));
}

describe('top-and-bottom wrapping around a shape-autofit caption (#808)', () => {
	it('moves resumed text by the actual caption growth, not its saved extent', async () => {
		const fitted = (await captionLayout('spAutoFit')).pages[0]!;
		const fixed = (await captionLayout('noAutofit')).pages[0]!;
		const growth = fitted.floats![1]!.heightPx - fixed.floats![1]!.heightPx;
		expect(growth).toBeGreaterThan(10);
		const resumedLineShift =
			paragraphs(fitted)[0]!.lines[1]!.yPx - paragraphs(fixed)[0]!.lines[1]!.yPx;
		expect(resumedLineShift).toBeCloseTo(growth);
	});

	it('keeps a heading and its follower together when a grown caption leaves only one line', async () => {
		const [fixed] = (await captionLayout('noAutofit', true)).pages;
		expect(paragraphNames(fixed!).slice(-2)).toEqual(['Heading after', 'Body after 1']);

		const [before, after] = (await captionLayout('spAutoFit', true)).pages;
		expect(paragraphNames(before!)).not.toContain('Heading after');
		expect(paragraphNames(after!).slice(0, 2)).toEqual(['Heading after', 'Body after 1']);
	});
});
