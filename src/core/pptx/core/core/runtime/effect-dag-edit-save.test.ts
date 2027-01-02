import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { createTestPptxBytes } from '../../../automation/__tests__/helpers/create-test-pptx';
import { PptxHandler } from '../../PptxHandler';
import type { PptxElementWithShapeStyle, PptxSlide, ShapeStyle } from '../../types';
import { effectPaintGraphOf } from '../../utils/effect-dag-paint';
import { applyThemeToData } from '../../utils/theme-switching';

const SLIDE = 'ppt/slides/slide1.xml';
const DAG =
	'<a:effectDag type="sib"><a:outerShdw dist="95250" dir="2700000"><a:srgbClr val="FF0000"/></a:outerShdw><a:outerShdw dist="95250" dir="13500000"><a:schemeClr val="accent2"/></a:outerShdw></a:effectDag>';
const LINK = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const properties = (preset: string) =>
	`<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${DAG}</p:spPr>`;
const ELEMENTS = {
	shape: `<p:sp><p:nvSpPr><p:cNvPr id="5" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>${properties('rect')}</p:sp>`,
	connector: `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="5" name="C"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>${properties('line')}</p:cxnSp>`,
	picture: `<p:pic><p:nvPicPr><p:cNvPr id="5" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip ${LINK} r:link="rIdNone"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>${properties('rect')}</p:pic>`,
};

async function open(bytes: Uint8Array) {
	const handler = new PptxHandler();
	const data = await handler.load(new Uint8Array(bytes).buffer);
	return { handler, data };
}

async function deckWith(element: string) {
	const zip = await JSZip.loadAsync(await createTestPptxBytes(1));
	const xml = (await zip.file(SLIDE)?.async('string')) ?? '';
	zip.file(SLIDE, xml.replace(/<p:sp>.*<\/p:sp>/su, element));
	return open(await zip.generateAsync({ type: 'uint8array' }));
}

const styleOf = (slides: PptxSlide[]): ShapeStyle =>
	(slides[0]?.elements[0] as PptxElementWithShapeStyle | undefined)?.shapeStyle ?? {};

function edited(slides: PptxSlide[], edit: (style: ShapeStyle) => void): PptxSlide[] {
	const copy = structuredClone(slides);
	edit(styleOf(copy));
	return copy;
}

/** Saves, and returns the element's own effect properties as written. */
async function save(handler: PptxHandler, slides: PptxSlide[]) {
	const bytes = await handler.save(slides);
	const zip = await JSZip.loadAsync(bytes);
	const xml = (await zip.file(SLIDE)?.async('string')) ?? '';
	const effects = /<a:effect(?:Lst|Dag)\b.*(?=<\/p:spPr>)/su.exec(xml)?.[0] ?? '';
	return { bytes, effects };
}

describe('saving an element with an effect DAG', () => {
	it.each(Object.keys(ELEMENTS) as (keyof typeof ELEMENTS)[])(
		'replaces the DAG of a %s by a list after an effect edit, and brings it back on undo',
		async (kind) => {
			const { handler, data } = await deckWith(ELEMENTS[kind]);
			const changed = await save(
				handler,
				edited(data.slides, (style) => {
					style.shadowColor = '#123456';
				}),
			);
			expect(changed.effects).toMatch(/^<a:effectLst>.*123456.*<\/a:effectLst>$/su);
			expect(changed.effects).not.toContain('effectDag');
			const reopened = await open(changed.bytes);
			expect(styleOf(reopened.data.slides).shadowColor).toBe('#123456');
			expect(styleOf(reopened.data.slides).effectDagXml).toBeUndefined();

			const undone = await save(handler, data.slides);
			expect(undone.effects).toMatch(/^<a:effectDag .*accent2.*<\/a:effectDag>$/su);
			expect(undone.effects).not.toContain('effectLst');
			const again = await open(undone.bytes);
			expect(styleOf(again.data.slides).effectDagPaint).toEqual(
				styleOf(data.slides).effectDagPaint,
			);
		},
	);

	it('writes an explicit empty list when the last effect is taken away', async () => {
		const { handler, data } = await deckWith(ELEMENTS.shape);
		const none = edited(data.slides, (style) => {
			for (const key of Object.keys(style)) {
				if (/^(?:shadow|outerShadow)/u.test(key)) delete style[key as keyof ShapeStyle];
			}
			style.effectListXml = {};
		});
		const { effects, bytes } = await save(handler, none);
		expect(effects).toMatch(/^<a:effectLst(?:\/>|><\/a:effectLst>)$/u);
		expect(styleOf((await open(bytes)).data.slides).shadowColor).toBeUndefined();
	});

	it('keeps the one-colour overlay of an edited DAG in the list', async () => {
		const overlay =
			'<a:fillOverlay blend="mult"><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></a:fillOverlay>';
		const { handler, data } = await deckWith(
			ELEMENTS.shape.replace('</a:effectDag>', `${overlay}</a:effectDag>`),
		);
		const slides = edited(data.slides, (style) => {
			style.shadowColor = '#123456';
		});
		const { effects } = await save(handler, slides);
		expect(effects).toMatch(/^<a:effectLst>.*<a:fillOverlay blend="mult">.*00AA00/su);
	});

	it('recolours an untouched DAG with the theme and still writes only the DAG', async () => {
		const { handler, data } = await deckWith(ELEMENTS.shape);
		const scheme = data.theme?.colorScheme;
		expect(scheme).toBeDefined();
		if (!scheme) return;
		const themed = applyThemeToData(data, { ...scheme, accent2: '#00FFFF' });
		const colors = (slides: PptxSlide[]) =>
			effectPaintGraphOf(styleOf(slides))?.steps.flatMap((step) =>
				step.kind === 'matrix' ? [[step.values[4], step.values[9], step.values[14]]] : [],
			);
		expect(colors(data.slides)).not.toContainEqual([0, 1, 1]);
		expect(colors(themed.slides)).toEqual([
			[1, 0, 0],
			[0, 1, 1],
		]);
		const { effects } = await save(handler, themed.slides);
		expect(effects).toMatch(/^<a:effectDag .*<a:schemeClr val="accent2">?.*<\/a:effectDag>$/su);
		expect(effects).not.toContain('effectLst');
	});

	it('leaves the list of an edited DAG a list after a theme change', async () => {
		const { handler, data } = await deckWith(ELEMENTS.shape);
		const scheme = data.theme?.colorScheme;
		if (!scheme) return;
		const slides = edited(data.slides, (style) => {
			style.shadowColor = '#123456';
		});
		const themed = applyThemeToData({ ...data, slides }, { ...scheme, accent2: '#00FFFF' });
		const { effects } = await save(handler, themed.slides);
		expect(effects).toContain('123456');
		expect(effects).not.toContain('effectDag');
	});
});
