import JSZip from 'jszip';
import { Schema } from 'prosemirror-model';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { encodePng } from '../drawingml/raster-encode';
import { createDocument, loadDocx, type InlineImage } from './index';
import { createFakeMeasurer } from './layout/measure';
import { layoutDocumentModel } from './layout/layout';
import { exportDocxPdf } from './pdf-export/export-pdf';
import { saveDocx } from './save';
import { expectParagraph, must } from './test-support/access';
import { imageNodeSpec } from './ui/inline-content-schema';
import { inlineNodeRun, runToInlineNodes } from './ui/run-adapter';
import { markSpecs } from './ui/schema-marks';

const URL_ = 'https://pictures.example/logo.png';
const MEDIA = 'word/media/logo.png';
const DOCUMENT = 'word/document.xml';
const RELS = 'word/_rels/document.xml.rels';

/** A document whose one picture is a link to `target`, as Word's Link to File writes it. */
async function linked(
	target: string,
	{
		floating = false,
		both = false,
		crop = '',
		look = '',
	}: { floating?: boolean; both?: boolean; crop?: string; look?: string } = {},
) {
	const model = createDocument();
	const image: InlineImage = {
		relId: '',
		partName: MEDIA,
		contentType: 'image/png',
		widthPx: 80,
		heightPx: 40,
		altText: 'Logo',
		...(floating
			? {
					anchored: true,
					placement: {
						wrap: 'square',
						relativeFrom: 'column',
						relativeFromV: 'paragraph',
						offsetXPx: 20,
						offsetYPx: 10,
					},
				}
			: {}),
	};
	expectParagraph(model.blocks[0]).runs = [{ text: 'Before ' }, { text: '', image }];
	const bytes = encodePng(1, 1, Uint8Array.of(1, 2, 3));
	const zip = await JSZip.loadAsync(
		await saveDocx(model, new Map([[MEDIA, { bytes, contentType: 'image/png' }]])),
	);
	const xml = await must(zip.file(DOCUMENT)).async('string');
	const rels = await must(zip.file(RELS)).async('string');
	const relId = must(/r:embed="([^"]+)"/u.exec(xml)?.[1]);
	const link = both ? `r:embed="${relId}" r:link="rIdLink"` : 'r:link="rIdLink"';
	const relationship = `<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}" TargetMode="External"/>`;
	zip.file(
		DOCUMENT,
		xml
			.replace(/r:embed="[^"]+"/u, link)
			.replace('<a:stretch>', `${crop}<a:stretch>`)
			.replace(/<a:prstGeom.*?<\/a:prstGeom>/u, (rectangle) => look || rectangle),
	);
	zip.file(RELS, rels.replace('</Relationships>', `${relationship}</Relationships>`));
	return zip.generateAsync({ type: 'uint8array' });
}

/** An outline shape, a border and a shadow, in the order a file has them. */
const LOOK =
	'<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill><a:ln w="38100"><a:solidFill><a:srgbClr val="AA0000"/></a:solidFill></a:ln><a:effectLst><a:outerShdw blurRad="50800"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>';

const imageOf = (model: Awaited<ReturnType<typeof loadDocx>>['model']) =>
	must(expectParagraph(model.blocks[0]).runs.find((run) => run.image)?.image);

afterEach(() => vi.restoreAllMocks());

describe('a picture linked to a web address', () => {
	it('is read with its address, crop and size, and warned about', async () => {
		const { model } = await loadDocx(await linked(URL_, { crop: '<a:srcRect l="25000"/>' }));
		expect(imageOf(model)).toMatchObject({
			partName: '',
			widthPx: 80,
			heightPx: 40,
			altText: 'Logo',
			unsupported: 'Linked picture',
			linkedPicture: { url: URL_, crop: { cropLeft: 0.25 } },
		});
		expect(model.warnings.filter((text) => /linked to a web address/u.test(text))).toHaveLength(1);
		expect(model.warnings.some((text) => text.includes('labeled placeholder'))).toBe(false);
	});

	it.each(['file:///C:/logo.png', 'https://user:secret@a.example/x.png', 'logo.png'])(
		'is no more than a placeholder at %s',
		async (target) => {
			const { model } = await loadDocx(await linked(target));
			expect(imageOf(model).linkedPicture).toBeUndefined();
			expect(imageOf(model).unsupported).toBe('Drawing object');
		},
	);

	it('is drawn from the file when that holds the image too', async () => {
		const { model } = await loadDocx(await linked(URL_, { both: true }));
		expect(imageOf(model).linkedPicture).toBeUndefined();
		expect(imageOf(model).partName).toMatch(/^word\/media\//u);
	});

	it.each([false, true])('keeps its link on save (floating: %s)', async (floating) => {
		const loaded = await loadDocx(await linked(URL_, { floating }));
		const model = structuredClone(loaded.model);
		expectParagraph(model.blocks[0]).runs[0]!.text = 'Edited ';
		const image = imageOf(model);
		image.widthPx = 160;
		if (floating) image.placement = { ...image.placement!, offsetXPx: 50 };
		const saved = await loaded.save(model);
		const zip = await JSZip.loadAsync(saved);
		expect(await must(zip.file(DOCUMENT)).async('string')).toContain('r:link="rIdLink"');
		expect(await must(zip.file(RELS)).async('string')).toContain(
			`Target="${URL_}" TargetMode="External"`,
		);
		const again = imageOf((await loadDocx(saved)).model);
		expect(again).toMatchObject({ widthPx: 160, linkedPicture: { url: URL_ } });
		if (floating) expect(again.placement?.offsetXPx).toBe(50);
	});

	it.each([false, true])('keeps its link in another paragraph (floating: %s)', async (floating) => {
		const crop = '<a:srcRect l="25000"/>';
		const loaded = await loadDocx(
			await linked(`${URL_}?a=1&amp;b=2`, { floating, crop, look: LOOK }),
		);
		const model = structuredClone(loaded.model);
		const first = expectParagraph(model.blocks[0]);
		// What Enter before the picture makes of the paragraph.
		model.blocks.push({ ...first, id: 'split', runs: first.runs.splice(1) });
		const reopened = await loadDocx(await loaded.save(model));
		const [picture] = expectParagraph(reopened.model.blocks[1]).runs;
		expect(picture?.image).toMatchObject({
			widthPx: 80,
			linkedPicture: { url: `${URL_}?a=1&b=2`, crop: { cropLeft: 0.25 } },
			geometry: { preset: 'ellipse' },
			frameFill: { kind: 'solid' },
			outline: { widthEmu: 38100, fill: { color: { value: 'AA0000' } } },
			effects: { effects: [{ kind: 'outerShadow', blurRadiusEmu: 50800 }] },
		});
		expect(Boolean(picture?.image?.anchored)).toBe(floating);
	});

	it('writes no address that a shared room made up', async () => {
		const loaded = await loadDocx(await linked(URL_));
		const model = structuredClone(loaded.model);
		const first = expectParagraph(model.blocks[0]);
		const [run] = first.runs.splice(1);
		must(run?.image).linkedPicture = { url: 'file://server/share/logo.png' };
		model.blocks.push({ ...first, id: 'split', runs: [must(run)] });
		const zip = await JSZip.loadAsync(await loaded.save(model));
		expect(await must(zip.file(RELS)).async('string')).not.toMatch(/share|Target=""/u);
		expect(await must(zip.file(DOCUMENT)).async('string')).toContain('<a:blip/>');
	});

	it.each([false, true])('stays the same through the editor (floating: %s)', async (floating) => {
		const { model } = await loadDocx(await linked(URL_, { floating, look: LOOK }));
		const schema = new Schema({
			nodes: { doc: { content: 'inline*' }, text: { group: 'inline' }, image: imageNodeSpec },
			marks: markSpecs,
		});
		const run = must(expectParagraph(model.blocks[0]).runs.find((each) => each.image));
		const [node] = runToInlineNodes(run, schema);
		// Compared as text: the writer keeps the markup of a drawing whose JSON is unchanged.
		expect(JSON.stringify(inlineNodeRun(node!)?.image)).toBe(JSON.stringify(run.image));
	});

	it.each([false, true])('has its place on the page (floating: %s)', async (floating) => {
		const { model } = await loadDocx(await linked(URL_, { floating, look: LOOK }));
		const [page] = layoutDocumentModel(model, createFakeMeasurer()).pages;
		const block = must(page).columns[0]!.blocks[0]!;
		const objects = floating
			? (page!.floats ?? [])
			: block.kind === 'paragraph'
				? block.lines.flatMap((line) => line.fragments.flatMap(({ object }) => object ?? []))
				: [];
		expect(objects).toHaveLength(1);
		expect(objects[0]).toMatchObject({ linkedPicture: { url: URL_ }, widthPx: 80, heightPx: 40 });
		// Its frame is kept, not drawn.
		for (const name of ['look', 'frameSvg', 'shadow']) expect(objects[0]).not.toHaveProperty(name);
	});

	it('is never requested by the PDF export, which says that it is left out', async () => {
		const request = vi.spyOn(globalThis, 'fetch').mockRejectedValue(new Error('requested'));
		const { model } = await loadDocx(await linked(URL_));
		const { report } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
		expect(request).not.toHaveBeenCalled();
		expect(report.omitted).toEqual([
			{ kind: 'picture', reason: expect.stringContaining('never downloaded'), pages: [1] },
		]);
	});
});
