/** `slide.exportAsBase64()`: one slide as a presentation of its own. */
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';

import { decodeBase64 } from '../../../digest/base64';
import { parseRelationships, resolvePartPath } from '../../../opc/relationships';
import { singleSlidePackage } from '../../core/builders/sdk/single-slide-package';
import { PptxHandler } from '../../index';
import {
	PowerPointApiError,
	PresentationSession,
	type ObjectModelLimits,
} from '../object-model/index';
import { createTestPptxBytes } from './helpers/create-test-pptx';

const PIXEL =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

async function load(bytes: Uint8Array) {
	const handler = new PptxHandler();
	try {
		return await handler.load(new Uint8Array(bytes).buffer);
	} finally {
		handler.dispose();
	}
}
async function open(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const names = Object.keys(zip.files).filter((name) => !name.endsWith('/'));
	const text = async (name: string) => (await zip.file(name)?.async('string')) ?? '';
	/** The parts a relationship names that the file does not have, and those that none names. */
	const loose = async () => {
		const named = new Set<string>();
		for (const name of names.filter((part) => part.endsWith('.rels'))) {
			const base = name.replace('_rels/', '').replace(/\.rels$/u, '');
			for (const { mode, target } of parseRelationships(await text(name)).values())
				if (mode !== 'External') named.add(resolvePartPath(base, target));
		}
		const parts = names.filter((name) => !/\.rels$|^\[Content_Types\]/u.test(name));
		return {
			missing: [...named].filter((part) => !names.includes(part)),
			unused: parts.filter((part) => !named.has(part)),
		};
	};
	return { zip, names, text, loose };
}
async function exported(
	session: PresentationSession,
	index: number,
	prepare?: (slide: { shapes: { addTextBox(text: string): unknown } }) => void,
) {
	const value = await session.run(async (context) => {
		const slide = context.presentation.slides.getItemAt(index);
		prepare?.(slide);
		const result = slide.exportAsBase64();
		await context.sync();
		return result.value;
	});
	return { base64: value, bytes: decodeBase64(value)! };
}

/** Three slides with a picture, a chart, notes and a section each; the second links to the third. */
async function richDeck(): Promise<Uint8Array> {
	const { handler, data, createSlide } = await PptxHandler.createBlank();
	data.slides = ['one', 'two', 'three'].map((name) =>
		createSlide('Blank')
			.addText(`Text ${name}`)
			.addImage(PIXEL)
			.addChart('bar', { categories: ['a'], series: [{ name: `Series ${name}`, values: [1] }] })
			.setNotes(`Notes ${name}`)
			.build(),
	);
	data.slides[1]!.elements[0]!.actionClick = {
		action: 'ppaction://hlinksldjump',
		targetSlideIndex: 2,
	};
	const bytes = await handler.save(data.slides);
	handler.dispose();
	return bytes;
}

describe('exporting a slide', () => {
	it('gives a presentation with that slide, its notes, picture and chart', async () => {
		const session = new PresentationSession(await richDeck());
		const before = session.bytes;
		const { bytes } = await exported(session, 1);
		const deck = await load(bytes);
		expect(deck.slides).toHaveLength(1);
		const [slide] = deck.slides;
		expect(slide!.notes).toBe('Notes two');
		expect(slide!.elements.map(({ type }) => type)).toEqual(['text', 'picture', 'chart']);
		expect(slide!.elements[2]).toMatchObject({ chartData: { series: [{ name: 'Series two' }] } });
		// An export is no change.
		expect(session.bytes).toBe(before);
		expect(session.canUndo).toBe(false);
	});

	it('holds nothing of the other slides, and no link to them', async () => {
		const { bytes } = await exported(new PresentationSession(await richDeck()), 1);
		const { names, text, loose } = await open(bytes);
		expect(await loose()).toEqual({ missing: [], unused: [] });
		for (const name of names)
			expect(/(?:Text|Series|Notes) (?:one|three)/u.exec(await text(name)), name).toBeNull();
		expect(await text('ppt/slides/slide2.xml')).not.toContain('hlinkClick');
		const types = await text('[Content_Types].xml');
		for (const [, part] of types.matchAll(/PartName="\/([^"]+)"/gu)) expect(names).toContain(part);
	});

	it('has the changes queued before it and can be inserted elsewhere', async () => {
		const session = new PresentationSession(await createTestPptxBytes(2));
		const { base64 } = await exported(session, 0, (slide) => slide.shapes.addTextBox('Added'));
		const other = new PresentationSession(await createTestPptxBytes(1));
		await other.run((context) => context.presentation.insertSlidesFromBase64(base64));
		const { slides } = await load(other.bytes);
		expect(slides).toHaveLength(2);
		expect(
			JSON.stringify(slides[0]!.elements.map((shape) => 'text' in shape && shape.text)),
		).toContain('Added');
	});

	it('is held to the limits of the session', async () => {
		const bytes = await createTestPptxBytes(1);
		const codeWith = (limits: Partial<ObjectModelLimits>) =>
			exported(new PresentationSession(bytes, { limits }), 0).then(
				() => 'no error',
				(error: unknown) => (error instanceof PowerPointApiError ? error.code : String(error)),
			);
		expect(await codeWith({ packageLength: 1000 })).toBe('LimitExceeded');
		expect(await codeWith({ batchPackageLength: 1000 })).toBe('LimitExceeded');
		expect(await codeWith({ saves: 0 })).toBe('LimitExceeded');
		expect(await codeWith({})).toBe('no error');
	});
});

describe('singleSlidePackage', () => {
	it('drops the custom shows and the links that start one', async () => {
		const source = new Uint8Array(
			await readFile(
				new URL('../../__tests__/fixtures/custom-show-hyperlinks.pptx', import.meta.url),
			),
		);
		expect(await (await open(source)).text('ppt/slides/slide1.xml')).toContain('customshow');
		const { text, loose } = await open(await singleSlidePackage(source, 0));
		expect(await text('ppt/presentation.xml')).not.toContain('custShow');
		expect(await text('ppt/slides/slide1.xml')).not.toContain('customshow');
		expect(await loose()).toEqual({ missing: [], unused: [] });
	});

	it('drops the links of SmartArt to other slides', async () => {
		const zip = await JSZip.loadAsync(await richDeck());
		const relsPart = 'ppt/slides/_rels/slide2.xml.rels';
		const base = 'http://schemas.openxmlformats.org';
		const rels = await zip.file(relsPart)!.async('string');
		zip.file(
			relsPart,
			rels.replace(
				'</Relationships>',
				`<Relationship Id="rId90" Type="${base}/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/></Relationships>`,
			),
		);
		zip.file(
			'ppt/diagrams/data1.xml',
			`<dgm:dataModel xmlns:dgm="${base}/drawingml/2006/diagram" xmlns:a="${base}/drawingml/2006/main" xmlns:r="${base}/officeDocument/2006/relationships"><a:hlinkClick r:id="rId1" action="ppaction://hlinksldjump"/></dgm:dataModel>`,
		);
		zip.file(
			'ppt/diagrams/_rels/data1.xml.rels',
			`<Relationships xmlns="${base}/package/2006/relationships"><Relationship Id="rId1" Type="${base}/officeDocument/2006/relationships/slide" Target="../slides/slide1.xml"/></Relationships>`,
		);
		const deck = await zip.generateAsync({ type: 'uint8array' });
		const { names, text } = await open(await singleSlidePackage(deck, 1));
		expect(await text('ppt/diagrams/data1.xml')).not.toContain('hlinkClick');
		expect(names).not.toContain('ppt/slides/slide1.xml');
	});

	it('leaves sections, macros, ribbons, the show range and zooms out', async () => {
		const { zip, text } = await open(await createTestPptxBytes(2));
		const change = async (name: string, from: string | RegExp, to: string) => {
			const xml = await text(name);
			expect(xml).toMatch(from);
			zip.file(name, xml.replace(from, to));
		};
		const rel = (id: string, type: string, target: string) =>
			`<Relationship Id="${id}" Type="http://schemas.microsoft.com/office/2006/relationships/${type}" Target="${target}"/></Relationships>`;
		await change(
			'ppt/presentation.xml',
			'</p:presentation>',
			'<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="Secret" id="{0}"/></p14:sectionLst></p:ext></p:extLst></p:presentation>',
		);
		await change(
			'ppt/_rels/presentation.xml.rels',
			'</Relationships>',
			rel('rIdV', 'vbaProject', 'vbaProject.bin'),
		);
		await change(
			'_rels/.rels',
			'</Relationships>',
			rel('rIdU', 'ui/extensibility', 'customUI/customUI.xml'),
		);
		zip.file('ppt/vbaProject.bin', 'macros');
		zip.file('customUI/customUI.xml', '<customUI/>');
		await change(
			'ppt/presProps.xml',
			/<p:presentationPr([^>]*?)\/?>/u,
			'<p:presentationPr$1><p:showPr><p:sldRg st="2" end="2"/></p:showPr>',
		);
		if (!(await text('ppt/presProps.xml')).includes('</p:presentationPr>'))
			zip.file('ppt/presProps.xml', `${await text('ppt/presProps.xml')}</p:presentationPr>`);
		await change(
			'ppt/slides/slide1.xml',
			'</p:spTree>',
			'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="pslz" xmlns:pslz="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom"><p:graphicFrame><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom"><pslz:sldZm><pslz:sldZmObj sldId="257" cId="1"/></pslz:sldZm></a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="90" name="Zoom"/></p:nvPicPr></p:pic></mc:Fallback></mc:AlternateContent></p:spTree>',
		);
		const out = await open(
			await singleSlidePackage(await zip.generateAsync({ type: 'uint8array' }), 0),
		);
		expect(out.names.filter((name) => /vba|customUI|app\.xml/u.test(name))).toEqual([]);
		const presentation = await out.text('ppt/presentation.xml');
		expect(presentation).not.toMatch(/Secret|extLst/u);
		expect(await out.text('ppt/presProps.xml')).not.toContain('sldRg');
		const slide = await out.text('ppt/slides/slide1.xml');
		expect(slide).toContain('name="Zoom"');
		expect(slide).not.toMatch(/sldZm|AlternateContent/u);
		expect(await out.loose()).toEqual({ missing: [], unused: [] });
	});

	it('refuses a slide the presentation does not have', async () => {
		await expect(singleSlidePackage(await createTestPptxBytes(1), 1)).rejects.toThrow(
			'no such slide',
		);
	});
});
