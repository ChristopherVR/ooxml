import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { PptxHandler } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { officeObjectPicture } from './index';

const pictures = 'pptx/__tests__/fixtures/e2e/accessibility-images.pptx';
const metafiles = 'pptx/pdf-export/__fixtures__/metafile-pictures/metafile-pictures.pptx';
const slide = 'ppt/slides/slide1.xml';
const rels = 'ppt/slides/_rels/slide1.xml.rels';
const open = async () => JSZip.loadAsync(await readFile(pictures));
const count = (svg: string) => (svg.match(/<image\b/gu) ?? []).length;
async function preview(zip: JSZip) {
	const picture = await officeObjectPicture(
		await zip.generateAsync({ type: 'uint8array' }),
		'pptx',
	);
	if (!picture) throw new Error('Missing slide preview');
	return picture;
}

describe('the slide shown for an embedded presentation', () => {
	afterEach(() => {
		vi.restoreAllMocks();
	});

	it.each([
		[pictures, 2],
		['pptx/__tests__/fixtures/e2e/image-alpha-effects.pptx', 2],
		[metafiles, 2],
		['pptx/__tests__/integration/fixtures/native-embedded-workbook.pptx', 1],
	] as const)('inlines every picture in %s', async (path, expected) => {
		const result = await officeObjectPicture(await readFile(path), 'pptx');
		expect(count(result?.svg ?? '')).toBe(expected);
		expect(result?.svg.match(/href="data:image\//gu)).toHaveLength(expected);
		expect(result?.svg).not.toMatch(/href="(?:blob:|https?:|ppt\/)/u);
		expect(result?.warnings ?? []).toEqual([]);
	});

	it.each([false, true])(
		'reads only the selected slide once per part (all hidden: %s)',
		async (allHidden) => {
			const zip = await open();
			const xml = await zip.file(slide)!.async('string');
			const hidden = xml.replace('<p:sld ', '<p:sld show="0" ');
			zip.file(slide, hidden);
			zip.file(
				'ppt/slides/slide2.xml',
				(allHidden ? hidden : xml).replace(/<p:pic>.*?<\/p:pic>/u, ''),
			);
			zip.file(
				'ppt/slides/_rels/slide2.xml.rels',
				(await zip.file(rels)!.async('string')).replace('image1.png', 'image2.png'),
			);
			zip.file('ppt/media/image2.png', await zip.file('ppt/media/image1.png')!.async('uint8array'));
			const presentation = 'ppt/presentation.xml';
			const relationships = 'ppt/_rels/presentation.xml.rels';
			zip.file(
				presentation,
				(await zip.file(presentation)!.async('string')).replace(
					'</p:sldIdLst>',
					'<p:sldId id="257" r:id="rId3"/></p:sldIdLst>',
				),
			);
			zip.file(
				relationships,
				(await zip.file(relationships)!.async('string')).replace(
					'</Relationships>',
					'<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>',
				),
			);
			const read = vi.spyOn(PptxHandler.prototype, 'getImageData');
			const result = await preview(zip);
			expect(count(result.svg)).toBe(allHidden ? 2 : 1);
			expect(read.mock.calls).toEqual([
				[allHidden ? 'ppt/media/image1.png' : 'ppt/media/image2.png'],
			]);
		},
	);

	it('keeps an empty deck at slide size', async () => {
		const zip = await open();
		const presentation = 'ppt/presentation.xml';
		zip.file(
			presentation,
			(await zip.file(presentation)!.async('string')).replace(/<p:sldIdLst>.*?<\/p:sldIdLst>/u, ''),
		);
		zip.remove('ppt/slides/');
		const result = await preview(zip);
		expect(count(result.svg)).toBe(0);
		expect([result.widthPx, result.heightPx]).toEqual([640, 360]);
	});

	it('leaves space for the next picture when the first exceeds the preview budget', async () => {
		vi.spyOn(PptxHandler.prototype, 'getImageData').mockResolvedValueOnce(
			'data:image/png;base64,iVBORw0KGgo' + 'A'.repeat(4 * Math.ceil((16 * 1024 * 1024) / 3)),
		);
		const result = await officeObjectPicture(await readFile(metafiles), 'pptx');
		expect(count(result?.svg ?? '')).toBe(1);
		expect(result?.warnings?.length).toBeGreaterThan(0);
	});

	it('counts picture resolution against the export deadline', async () => {
		const read = vi
			.spyOn(PptxHandler.prototype, 'getImageData')
			.mockImplementationOnce(async () => {
				vi.spyOn(Date, 'now').mockReturnValue(Date.now() + 11_000);
				return undefined;
			});
		const result = await officeObjectPicture(await readFile(metafiles), 'pptx');
		expect(read).toHaveBeenCalledOnce();
		expect(result?.warnings).toContainEqual(expect.stringContaining('time limit'));
	});

	it.each(['missing', 'corrupt', 'external'] as const)(
		'leaves out pictures without fetching them (%s)',
		async (kind) => {
			const zip = await open();
			if (kind === 'missing') zip.remove('ppt/media/image1.png');
			if (kind === 'corrupt') zip.file('ppt/media/image1.png', 'broken');
			if (kind === 'external') {
				zip.file(
					rels,
					(await zip.file(rels)!.async('string')).replace(
						'Target="../media/image1.png"',
						'TargetMode="External" Target="https://example.invalid/p.png"',
					),
				);
				zip.file(slide, (await zip.file(slide)!.async('string')).replaceAll('r:embed=', 'r:link='));
			}
			const fetch = vi
				.spyOn(globalThis, 'fetch')
				.mockRejectedValue(new Error('unexpected network request'));
			const result = await preview(zip);
			expect(fetch).not.toHaveBeenCalled();
			expect(count(result.svg)).toBe(0);
			expect(result.svg).not.toContain('example.invalid');
			expect(result.warnings?.length).toBeGreaterThan(0);
		},
	);
});
