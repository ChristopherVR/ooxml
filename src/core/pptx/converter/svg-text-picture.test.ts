// @vitest-environment jsdom
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { encodeBase64 } from '../../digest/base64';
import { encodePng } from '../../drawingml/raster-encode';
import { PptxHandler } from '../core';
import type { PptxData, PptxSlide } from '../core/types/presentation';
import { exportDeckSvg, type DeckSvgOptions } from './deck-svg';

const PNG = encodePng(8, 4, new Uint8Array(96).fill(90));
const PICTURE = `data:image/png;base64,${encodeBase64(PNG)}`;
const OTHER = `data:image/png;base64,${encodeBase64(encodePng(4, 4, new Uint8Array(48)))}`;
const PLAIN = 'Some picture text fills are drawn as a plain colour.';
const FILL = { textFillBlipXml: {}, textFillBlipMode: 'stretch', color: '#123456' };
const box = { x: 10, y: 10, width: 200, height: 100 };

function inspect({ svgs, warnings }: Awaited<ReturnType<typeof exportDeckSvg>>) {
	const svg = svgs[0] ?? '';
	const root = new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;
	const all = (selector: string) => [...root.querySelectorAll(selector)];
	/** The pattern a run of text is filled with. */
	const patternOf = (value: string) => {
		const run = all('tspan').find((span) => span.textContent === value);
		const id = /^url\(#(.+)\)$/u.exec(run?.getAttribute('fill') ?? '')?.[1];
		return all('pattern').find((pattern) => pattern.id === id);
	};
	return { svg, all, patternOf, messages: warnings.map(({ message }) => message) };
}
const draw = async (elements: object[], options?: DeckSvgOptions) =>
	inspect(
		await exportDeckSvg(
			{
				slides: [{ id: 's', rId: 'rId1', slideNumber: 1, elements } as PptxSlide],
				width: 320,
				height: 200,
			} as PptxData,
			options,
		),
	);
const text = (runs: [string, object][], more: object = {}) => ({
	...box,
	id: 'text',
	type: 'text',
	text: runs.map(([value]) => value).join(''),
	textStyle: {},
	textSegments: runs.map(([value, style]) => ({ text: value, style })),
	...more,
});

describe('text filled with a picture in the SVG export', () => {
	it('stretches the picture over the text and writes it once', async () => {
		const fill = { ...FILL, textFillBlipUrl: PICTURE };
		const { svg, all, patternOf, messages } = await draw([
			text([
				['One', fill],
				['Two', fill],
				['Three', { ...FILL, textFillBlipUrl: OTHER }],
			]),
			text([['Four', { ...fill, textGlowColor: '#00FF00', textGlowRadius: 4 }]], { id: 'glow' }),
		]);
		expect(messages).toEqual([]);
		const pattern = patternOf('One')!;
		expect(pattern.getAttribute('viewBox')).toBe('0 0 100 100');
		expect(pattern.querySelector('image')?.getAttribute('href')).toBe(PICTURE);
		expect([patternOf('Two'), patternOf('Four')]).toEqual([pattern, pattern]);
		expect(patternOf('Three')?.querySelector('image')?.getAttribute('href')).toBe(OTHER);
		expect(all('pattern')).toHaveLength(2);
		expect(svg.split(PICTURE)).toHaveLength(2);
	});

	it('repeats a tiled picture at its own size', async () => {
		const { patternOf, messages } = await draw([
			text([['Tiles', { ...FILL, textFillBlipUrl: PICTURE, textFillBlipMode: 'tile' }]]),
		]);
		const pattern = patternOf('Tiles')!;
		expect(pattern.getAttribute('patternUnits')).toBe('userSpaceOnUse');
		expect(Number(pattern.getAttribute('width')) / Number(pattern.getAttribute('height'))).toBe(2);
		expect(messages).toEqual([]);
	});

	it('fills the runs of a table cell', async () => {
		const run = { text: 'Cell', style: { ...FILL, textFillBlipUrl: PICTURE } };
		const { patternOf, messages } = await draw([
			{
				...box,
				id: 'table',
				type: 'table',
				tableData: {
					columnWidths: [1],
					rows: [{ height: 40, cells: [{ text: 'Cell', textSegments: [run] }] }],
				},
			},
		]);
		expect(patternOf('Cell')).toBeDefined();
		expect(messages).toEqual([]);
	});

	it.each([
		['was not read', { textFillBlipUrl: 'ppt/media/image1.png' }],
		['is on the web', { textFillBlipUrl: 'https://example.com/a.png' }],
		['has no address', {}],
	])('keeps the plain colour and warns when the picture %s', async (_, url) => {
		const { svg, all, messages } = await draw([text([['Plain', { ...FILL, ...url }]])]);
		expect(all('pattern')).toHaveLength(0);
		expect(all('tspan')[0]?.getAttribute('fill')).toBe('#123456');
		expect(svg).not.toContain('example.com');
		expect(messages).toEqual([PLAIN]);
	});

	it('defines the picture again after an object that did not fit', async () => {
		const run = (value: string): [string, object] => [value, { ...FILL, textFillBlipUrl: PICTURE }];
		const { patternOf, messages } = await draw(
			[text([run('long'.repeat(2000))], { id: 'large' }), text([run('Fits')])],
			{ limits: { characters: 6000 } },
		);
		expect(patternOf('Fits')).toBeDefined();
		expect(messages).toHaveLength(1);
	});

	it('draws the picture of a deck that was loaded with its pictures', async () => {
		const { handler, data, createSlide } = await PptxHandler.createBlank();
		data.slides = [createSlide('Blank').addText('Filled').build()];
		const zip = await JSZip.loadAsync(await handler.save(data.slides));
		handler.dispose();
		const slide = 'ppt/slides/slide1.xml';
		const fill =
			'<a:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>';
		const xml = (await zip.file(slide)!.async('string')).replace(
			/<a:r>(?:<a:rPr\b[^>]*(?:\/>|>.*?<\/a:rPr>))?<a:t>/gsu,
			`<a:r><a:rPr lang="en-US">${fill}</a:rPr><a:t>`,
		);
		expect(xml).toContain(fill);
		zip.file(slide, xml);
		const rels = 'ppt/slides/_rels/slide1.xml.rels';
		zip.file(
			rels,
			(await zip.file(rels)!.async('string')).replace(
				'</Relationships>',
				'<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/fill.png"/></Relationships>',
			),
		);
		zip.file('ppt/media/fill.png', PNG);
		const loaded = new PptxHandler();
		const deck = await loaded.load(await zip.generateAsync({ type: 'arraybuffer' }), {
			eagerDecodeImages: true,
		});
		const { patternOf, messages } = inspect(await exportDeckSvg(deck));
		expect(patternOf('Filled')?.querySelector('image')?.getAttribute('href')).toBe(PICTURE);
		expect(messages).toEqual([]);
		const saved = await JSZip.loadAsync(await loaded.save(deck.slides));
		loaded.dispose();
		expect(await saved.file(slide)!.async('string')).toContain('r:embed="rIdP"');
	});
});
