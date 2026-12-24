import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { acceptAllRevisions, loadDocx, type DocumentModel, type Paragraph } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:wps="${WPS}"`;

const inline = (id: number, uri: string, graphic: string) =>
	`<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="${id}" name="D${id}"/><a:graphic><a:graphicData uri="${uri}">${graphic}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const svg = (id: string) =>
	`<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="${id}"/></a:ext></a:extLst>`;
const picture = (id: number, rel: string, attribute = 'embed', extra = '') =>
	inline(
		id,
		PIC,
		`<pic:pic><pic:blipFill><a:blip r:${attribute}="${rel}">${extra}</a:blip><a:stretch/></pic:blipFill><pic:spPr/></pic:pic>`,
	);
const filledShape = (id: number, rel: string) =>
	inline(
		id,
		WPS,
		`<wps:wsp><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="${rel}"/><a:stretch/></a:blipFill></wps:spPr><wps:bodyPr/></wps:wsp>`,
	);
const rels = (list: Record<string, string>) =>
	`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${Object.entries(
		list,
	)
		.map(([id, target]) => {
			const type = target.startsWith('header') ? 'header' : 'image';
			const mode = target.startsWith('http') ? ' TargetMode="External"' : '';
			return `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${mode}/>`;
		})
		.join('')}</Relationships>`;

/** A document with one paragraph for each of `bodies`; `images` are the parts it holds. */
async function open(
	bodies: string[],
	relationships: Record<string, string>,
	header?: { body: string; relationships: Record<string, string> },
	extra: Record<string, string> = {},
) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="svg" ContentType="image/svg+xml"/><Override PartName="/word/media/one.png" ContentType="image/png"/></Types>',
	);
	const section = header ? '<w:headerReference w:type="default" r:id="rIdH"/>' : '';
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body>${bodies.map((body) => `<w:p>${body}</w:p>`).join('')}<w:p/><w:sectPr>${section}</w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		rels({ ...relationships, ...(header && { rIdH: 'header1.xml' }) }),
	);
	if (header) {
		zip.file('word/header1.xml', `<w:hdr ${NS}><w:p>${header.body}</w:p></w:hdr>`);
		zip.file('word/_rels/header1.xml.rels', rels(header.relationships));
	}
	for (const [name, text] of Object.entries(extra)) zip.file(name, text);
	const targets = { ...relationships, ...header?.relationships };
	for (const target of [...Object.values(targets), 'media/unused.png'])
		if (target.startsWith('media/')) zip.file(`word/${target}`, new TextEncoder().encode(target));
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}
type Loaded = Awaited<ReturnType<typeof open>>;

async function saved(loaded: Loaded, model: DocumentModel) {
	const zip = await JSZip.loadAsync(await loaded.save(model));
	const text = (name: string) => zip.file(name)?.async('string');
	return {
		media: Object.keys(zip.files)
			.filter((name) => /^word\/media\/./.test(name))
			.map((name) => name.slice(11))
			.sort(),
		rels: (await text('word/_rels/document.xml.rels'))!,
		types: (await text('[Content_Types].xml'))!,
	};
}
/** The model with the runs of paragraph `index` replaced by plain text. */
const without = (model: DocumentModel, index: number): DocumentModel => ({
	...model,
	blocks: model.blocks.map((block, at) =>
		at === index ? { ...(block as Paragraph), runs: [{ text: 'gone' }] } : block,
	),
});

describe('the image of a deleted picture', () => {
	it('is not in the saved file, with its relationship and content type', async () => {
		const loaded = await open([picture(1, 'rId1'), picture(2, 'rId2')], {
			rId1: 'media/one.png',
			rId2: 'media/two.png',
		});
		const { media, rels: links, types } = await saved(loaded, without(loaded.model, 0));
		expect(media).toEqual(['two.png', 'unused.png']);
		expect(links).not.toContain('one.png');
		expect(types).not.toContain('one.png');
		// The deletion undone after that save: the opened file still has the image.
		const edited = without(loaded.model, 2);
		expect((await saved(loaded, edited)).media).toEqual(['one.png', 'two.png', 'unused.png']);
	});

	it('stays while another picture shows it', async () => {
		const same = await open([picture(1, 'rId1'), picture(2, 'rId1')], { rId1: 'media/one.png' });
		expect((await saved(same, without(same.model, 0))).media).toContain('one.png');
		const header = { body: picture(3, 'rId7'), relationships: { rId7: 'media/one.png' } };
		const shared = await open([picture(1, 'rId1')], { rId1: 'media/one.png' }, header);
		expect((await saved(shared, without(shared.model, 0))).media).toContain('one.png');
	});

	it('stays, and the file is saved, when relationships elsewhere cannot be read', async () => {
		const loaded = await open([picture(1, 'rId1')], { rId1: 'media/one.png' }, undefined, {
			'customXml/item1.xml': '<a/>',
			'customXml/_rels/item1.xml.rels': '<Relationships><broken',
		});
		expect((await saved(loaded, without(loaded.model, 0))).media).toContain('one.png');
	});

	it('goes from a header', async () => {
		const header = { body: picture(3, 'rId7'), relationships: { rId7: 'media/one.png' } };
		const loaded = await open(['<w:r><w:t>a</w:t></w:r>'], {}, header);
		const model = structuredClone(loaded.model);
		const slot = model.sections![0]!.headers!.default!;
		(slot.blocks[0] as Paragraph).runs = [{ text: 'gone' }];
		expect((await saved(loaded, model)).media).toEqual(['unused.png']);
	});

	it.each([
		[
			'an SVG and its fallback',
			picture(1, 'rId1', 'embed', svg('rId2')),
			{ rId1: 'media/one.png', rId2: 'media/two.svg' },
		],
		['a shape filled with it', filledShape(1, 'rId1'), { rId1: 'media/one.png' }],
	])('goes with %s', async (_name, body, relationships) => {
		const loaded = await open([body], relationships as Record<string, string>);
		expect((await saved(loaded, without(loaded.model, 0))).media).toEqual(['unused.png']);
	});

	it('leaves no address of a linked picture', async () => {
		const loaded = await open([picture(1, 'rId1', 'link')], {
			rId1: 'https://example.com/secret.png',
		});
		expect((await saved(loaded, without(loaded.model, 0))).rels).not.toContain('secret');
	});

	it('stays until a tracked deletion is accepted', async () => {
		const tracked = `<w:del w:id="9" w:author="A">${picture(1, 'rId1')}</w:del>`;
		const loaded = await open([tracked, '<w:r><w:t>a</w:t></w:r>'], { rId1: 'media/one.png' });
		expect((await saved(loaded, without(loaded.model, 1))).media).toContain('one.png');
		expect((await saved(loaded, acceptAllRevisions(loaded.model))).media).toEqual(['unused.png']);
	});
});
