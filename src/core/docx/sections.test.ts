import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { createFakeMeasurer, layoutDocumentModel } from './layout/index';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

describe('sections', () => {
	it('parses a paragraph-level section break followed by the final body section', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${ns}"><w:body>
<w:p><w:pPr><w:sectPr>
<w:type w:val="continuous"/>
<w:pgSz w:w="12240" w:h="15840"/>
<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
<w:cols w:num="2" w:space="360"/>
</w:sectPr></w:pPr><w:r><w:t>First section</w:t></w:r></w:p>
<w:p><w:r><w:t>Second section</w:t></w:r></w:p>
<w:sectPr>
<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>
<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
<w:pgNumType w:start="1" w:fmt="upperRoman"/>
<w:titlePg/>
<w:vAlign w:val="center"/>
<w:lnNumType/>
<w:pgBorders/>
</w:sectPr>
</w:body></w:document>`,
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const loaded = await loadDocx(bytes);
		const sections = loaded.model.sections;
		expect(sections).toHaveLength(2);
		const [first, second] = sections!;
		expect(first).toMatchObject({
			endsAtBlockId: 'p0',
			type: 'continuous',
			pageWidthTwips: 12240,
			pageHeightTwips: 15840,
			orientation: 'portrait',
			headerDistanceTwips: 720,
			footerDistanceTwips: 720,
			gutterTwips: 0,
			columns: { count: 2, spacingTwips: 360, equalWidth: true },
		});
		expect(second).toMatchObject({
			endsAtBlockId: 'p1',
			type: 'nextPage',
			pageWidthTwips: 15840,
			pageHeightTwips: 12240,
			orientation: 'landscape',
			titlePage: true,
			verticalAlign: 'center',
			lineNumbering: true,
			pageBorders: {},
			pageNumbering: { start: 1, format: 'upperRoman' },
			columns: { count: 1, equalWidth: true },
		});
	});

	it('returns byte-exact source for a no-op save with sections present', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${ns}"><w:body><w:p><w:r><w:t>Only</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const loaded = await loadDocx(bytes);
		expect(loaded.model.sections).toHaveLength(1);
		expect(await loaded.save()).toEqual(bytes);
	});

	it('reads fractional page geometry in whole twips and preserves the source package', async () => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${ns}"><w:body><w:p><w:pPr><w:spacing w:before="60.5"/></w:pPr><w:r><w:t>A4</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11905.511811" w:h="16837.795275"/><w:pgMar w:top="-120.75" w:left="1440.9" w:bottom="72pt" w:right="1.44e3" w:header="720.75"/></w:sectPr></w:body></w:document>`,
		);
		const bytes = await zip.generateAsync({ type: 'uint8array' });
		const loaded = await loadDocx(bytes);
		expect(loaded.model.sections?.[0]).toMatchObject({
			pageWidthTwips: 11905,
			pageHeightTwips: 16837,
			marginTopTwips: -120,
			marginLeftTwips: 1440,
			marginBottomTwips: 1440,
			marginRightTwips: 1440,
			headerDistanceTwips: 720,
		});
		expect(loaded.model.page).toMatchObject({
			width: 11905 / 15,
			height: 16837 / 15,
			marginTop: -8,
		});
		expect(loaded.model.blocks[0]).not.toHaveProperty('spacingBeforeTwips');
		const page = layoutDocumentModel(loaded.model, createFakeMeasurer()).pages[0];
		expect(page?.widthPx).toBeCloseTo(11905 / 15);
		expect(page?.heightPx).toBeCloseTo(16837 / 15);
		expect(await loaded.save()).toEqual(bytes);
	});

	it.each([
		['', '', [100, 68 / 3, 48]],
		['<w:rtlGutter/>', '', [28, 284 / 3, 48]],
		['<w:rtlGutter/>', '<w:gutterAtTop/>', [28, 68 / 3, 120]],
	])(
		'places the gutter outside the Word text area (%s %s)',
		async (rtlGutter, gutterAtTop, margins) => {
			const zip = new JSZip();
			zip.file(
				'word/document.xml',
				`<w:document xmlns:w="${ns}"><w:body><w:p><w:r><w:t>Text</w:t></w:r></w:p><w:sectPr><w:pgMar w:left="420" w:right="340" w:top="720" w:gutter="1080"/>${rtlGutter}</w:sectPr></w:body></w:document>`,
			);
			zip.file('word/settings.xml', `<w:settings xmlns:w="${ns}">${gutterAtTop}</w:settings>`);
			const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
			const page = layoutDocumentModel(loaded.model, createFakeMeasurer()).pages[0];
			expect([page?.marginLeftPx, page?.marginRightPx, page?.marginTopPx]).toEqual(margins);
			const section = loaded.model.sections?.[0];
			expect(section?.rtlGutter ?? false).toBe(Boolean(rtlGutter));
			expect(loaded.model.gutterAtTop ?? false).toBe(Boolean(gutterAtTop));
			if (!section) throw new Error('Expected section');
			section.rtlGutter = !section.rtlGutter;
			loaded.model.gutterAtTop = !loaded.model.gutterAtTop;
			const reopened = (await loadDocx(await loaded.save())).model;
			expect(reopened.sections?.[0]?.rtlGutter ?? false).toBe(!rtlGutter);
			expect(reopened.gutterAtTop ?? false).toBe(!gutterAtTop);
		},
	);

	it.each([
		['', 3],
		['Section end', 4],
	])('lays out a manual page break before a section marker with text %j', async (text, pages) => {
		const section = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
		const breakPage = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${ns}"><w:body>${breakPage}${breakPage}<w:p><w:pPr>${section}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p><w:p><w:r><w:t>Final section</w:t></w:r></w:p>${section}</w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const result = layoutDocumentModel(model, createFakeMeasurer());
		expect(result.pages).toHaveLength(pages);
		expect(result.pages.at(-1)?.sectionIndex).toBe(1);
	});

	it.each([
		{ start: undefined, type: 'oddPage', restart: undefined, pages: 3 },
		{ start: undefined, type: 'oddPage', restart: 1, pages: 2 },
		{ start: undefined, type: 'oddPage', restart: 2, pages: 2 },
		{ start: 2, type: 'oddPage', restart: undefined, pages: 2 },
		{ start: 2, type: 'evenPage', restart: undefined, pages: 3 },
		{ start: 2, type: 'evenPage', restart: 5, pages: 2 },
	])(
		'places a $type section after page $start with numbering restart $restart',
		async ({ start, type, restart, pages }) => {
			const numbering = (number: number | undefined) =>
				number === undefined ? '' : `<w:pgNumType w:start="${number}"/>`;
			const zip = new JSZip();
			zip.file(
				'word/document.xml',
				`<w:document xmlns:w="${ns}"><w:body>
<w:p><w:r><w:t>Before</w:t></w:r></w:p>
<w:p><w:pPr><w:sectPr>${numbering(start)}</w:sectPr></w:pPr></w:p>
<w:p><w:r><w:t>After</w:t></w:r></w:p>
<w:sectPr><w:type w:val="${type}"/>${numbering(restart)}</w:sectPr>
</w:body></w:document>`,
			);
			const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
			const result = layoutDocumentModel(model, createFakeMeasurer());
			expect(result.pages).toHaveLength(pages);
			expect(result.pages.at(-1)?.sectionIndex).toBe(1);
		},
	);
});
