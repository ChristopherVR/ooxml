import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { OUTLINE_THEMES, type PresentationOutlineSlide } from '../../../automation/outline-slide';
import { PptxHandler } from '../PptxHandler';
import type { PptxThemeColorScheme } from '../types';
import { createPresentationFromOutline } from '../utils/presentation-outline';
import { deriveSlideTitle } from '../utils/slide-title';
import { reviewSlideLayout } from '../utils/slide-review';
import { DECK_DESIGNS } from './deck-designs';
import { validatePptx } from '../utils/pptx-validator';

const everyLayout: PresentationOutlineSlide[] = [
	{ title: 'Growth is back', subtitle: 'Third quarter', byline: 'Finance, October 2026' },
	{ title: 'Where we stand', subtitle: 'Against plan' },
	{ title: 'Renewals led', bullets: ['Renewals rose 24%', 'New sales grew 9%'], notes: 'CRM' },
	{
		title: 'Build or buy',
		columns: [
			{ heading: 'Build', bullets: ['Fits exactly'] },
			{ heading: 'Buy', bullets: ['Live in ten weeks', 'Costs more'] },
		],
	},
	{
		title: 'The quarter',
		figures: [
			{ value: '$4.2M', label: 'Revenue', detail: 'Up 18%' },
			{ value: '94%', label: 'Renewed' },
		],
	},
	{ title: 'What they say', quote: { text: 'It works.', attribution: 'A customer' } },
	{
		title: 'Revenue grew',
		chart: {
			type: 'column',
			categories: ['Q1', 'Q2'],
			series: [{ name: 'Revenue', values: [3_100_000, 4_200_000] }],
			format: 'currency',
			scale: 'millions',
			highlight: 'Q2',
		},
	},
	{
		title: 'North overtook south',
		chart: {
			type: 'line',
			categories: ['Apr', 'May', 'Jun'],
			series: [
				{ name: 'North', values: [210, 240, 290] },
				{ name: 'South', values: [200, 160, 120] },
			],
		},
		bullets: ['Four new accounts'],
	},
	{
		title: 'Segments',
		table: [
			['Segment', 'Revenue'],
			['Enterprise', '$2.4M'],
		],
	},
	{ title: 'Three steps', steps: [{ title: 'Plan' }, { title: 'Pilot' }, { title: 'Launch' }] },
	{ title: 'Two decisions', layout: 'closing', bullets: ['Approve the purchase'] },
];

const load = async (bytes: Uint8Array) => {
	const handler = new PptxHandler();
	const data = await handler.load(bytes.slice().buffer as ArrayBuffer);
	return { handler, data };
};
const parts = async (bytes: Uint8Array, pattern: RegExp) => {
	const zip = await JSZip.loadAsync(bytes);
	return Promise.all(
		zip.file(pattern).map(async (file) => ({ name: file.name, xml: await file.async('string') })),
	);
};

/** The name of the layout each slide is made from. */
async function layoutNames(bytes: Uint8Array) {
	const layouts = await parts(bytes, /^ppt\/slideLayouts\/[^/]+\.xml$/u);
	const rels = await parts(bytes, /^ppt\/slides\/_rels\/slide\d+\.xml\.rels$/u);
	const number = (name: string) => Number(/(\d+)/u.exec(name)![1]);
	return rels
		.sort((a, b) => number(a.name) - number(b.name))
		.map(({ xml }) => {
			const target = /slideLayouts\/slideLayout\d+\.xml/u.exec(xml)![0];
			const layout = layouts.find(({ name }) => name.endsWith(target))!;
			return /<p:cSld name="([^"]*)"/u.exec(layout.xml)?.[1];
		});
}

describe.each(OUTLINE_THEMES)('a deck in the %s theme', (theme) => {
	it('takes every colour and font from its theme and survives a save', async () => {
		const bytes = await createPresentationFromOutline(everyLayout, { theme, title: 'Review' });
		const styled = await parts(
			bytes,
			/^ppt\/(?:slides|slideLayouts|slideMasters|charts)\/[^/]+\.xml$/u,
		);
		expect(styled.length).toBeGreaterThan(everyLayout.length);
		for (const { name, xml } of styled) {
			expect(xml, name).not.toMatch(/srgbClr/u);
			// Bullets name the font of their character. Text follows the theme's pair.
			expect(xml.replaceAll(/<a:buFont[^>]*>/gu, ''), name).not.toMatch(/typeface="(?!\+m)/u);
			// PowerPoint finds a slide's placeholder in its layout by index alone.
			const slots = [...xml.matchAll(/<p:ph[^>]*idx="(\d+)"/gu)].map(([, idx]) => idx);
			expect(new Set(slots).size, name).toBe(slots.length);
		}
		expect(
			(await validatePptx(bytes.slice().buffer as ArrayBuffer)).issues.filter(
				(i) => i.severity === 'error',
			),
		).toEqual([]);

		const { handler, data } = await load(bytes);
		expect(await layoutNames(bytes)).toEqual([
			'Title Slide',
			'Section Header',
			'Title and Content',
			'Comparison',
			'Two Key Figures',
			'Quote',
			'Title and Content',
			'Content with Caption',
			'Title and Content',
			'Title Only',
			'Closing',
		]);
		expect(data.slides.map(deriveSlideTitle)).toEqual(everyLayout.map(({ title }) => title));
		for (const slide of data.slides) {
			expect(reviewSlideLayout(slide, data).findings).toEqual([]);
		}
		const again = await handler.save(data.slides);
		handler.dispose();
		const reloaded = await load(again);
		expect(
			reloaded.data.slides.map((s) => s.elements.map((e) => ('text' in e ? e.text : e.type))),
		).toEqual(data.slides.map((s) => s.elements.map((e) => ('text' in e ? e.text : e.type))));
		reloaded.handler.dispose();
	});
});

it('puts text, tables and charts in placeholders, and describes the graphics', async () => {
	const bytes = await createPresentationFromOutline(everyLayout);
	const slides = await parts(bytes, /^ppt\/slides\/slide\d+\.xml$/u);
	const xml = (n: number) => slides.find(({ name }) => name.endsWith(`slide${n}.xml`))!.xml;
	expect(xml(1)).toMatch(/type="ctrTitle"[\s\S]*type="subTitle"[\s\S]*Finance, October 2026/u);
	// The title is read first.
	for (const { xml: slide } of slides)
		expect(/<p:ph type="(\w+)"/u.exec(slide)?.[1]).toMatch(/^(?:ctrT|t)itle$/u);
	for (const n of [7, 9])
		expect(xml(n)).toMatch(/<p:nvGraphicFramePr>[\s\S]*descr="[^"]{20,}"[\s\S]*<p:ph idx="1"/u);
	// The list has no formatting of its own: size, bullets and spacing come from the layout.
	expect(xml(3)).not.toMatch(/buChar|sz=|spcBef/u);
	expect(xml(3)).toContain('type="slidenum"');
	expect(xml(10).match(/<p:cxnSp>/gu)).toHaveLength(2);
	expect(xml(10)).toContain('<a:stCxn');
	const embedded = await parts(bytes, /^ppt\/embeddings\/.*\.xlsx$/u);
	expect(embedded).toHaveLength(2);
});

it('decorates the layouts and not the slides', async () => {
	const bytes = await createPresentationFromOutline(everyLayout, { theme: 'vivid' });
	for (const { xml } of await parts(bytes, /^ppt\/slides\/slide\d+\.xml$/u))
		expect(xml).not.toMatch(/Decoration|<a:custGeom|<p:bg>/u);
	const [cover] = await parts(bytes, /^ppt\/slideLayouts\/slideLayout1\.xml$/u);
	expect(cover!.xml).toMatch(/adec:decorative/u);
});

it('builds outlines written before themes and layouts existed', async () => {
	const bytes = await createPresentationFromOutline([
		{ title: 'Quarterly review' },
		{ title: 'Highlights', bullets: ['Revenue up'], notes: 'Keep it short' },
		{
			title: 'Orders',
			bullets: ['17 more'],
			chart: { type: 'bar', categories: ['May'], series: [{ name: 'Orders', values: [26] }] },
		},
	]);
	const { handler, data } = await load(bytes);
	expect((await parts(bytes, /theme1\.xml$/u))[0]!.xml).toMatch(/<a:theme [^>]*name="Business"/u);
	expect(data.slides).toHaveLength(3);
	expect((await layoutNames(bytes))[0]).toBe('Title Slide');
	expect(data.slides[1]?.notes).toBe('Keep it short');
	handler.dispose();
});

it('names the slide in an error and refuses unknown themes', async () => {
	const slide = { title: 'A', chart: { type: 'pie', categories: ['x'], series: [] } };
	await expect(createPresentationFromOutline([{ title: 'Cover' }, slide as never])).rejects.toThrow(
		/^Slide 2: chart\.series/u,
	);
	await expect(
		createPresentationFromOutline([{ title: 'A' }], { theme: 'neon' as never }),
	).rejects.toThrow(/business, editorial/u);
	await expect(
		createPresentationFromOutline([
			{
				title: 'A',
				figures: [
					{ value: 'WWWWWWWWWWWWWWWW', label: 'x' },
					...Array(3).fill({ value: '1', label: 'x' }),
				],
			},
		]),
	).rejects.toThrow(/key figure on slide 1/u);
});

it('follows a theme chosen later, charts included', async () => {
	const { handler, data } = await load(await createPresentationFromOutline(everyLayout));
	const { colors, fonts } = DECK_DESIGNS.forest;
	const font = { majorFont: { latin: fonts.majorFont! }, minorFont: { latin: fonts.minorFont! } };
	await handler.applyTheme(colors as PptxThemeColorScheme, font, 'Forest');
	const saved = await handler.save(data.slides);
	handler.dispose();
	const restyled = await load(saved);
	expect(restyled.data.themeColorMap?.accent1?.toUpperCase()).toBe(colors.accent1);
	const chart = restyled.data.slides[6]!.elements.find((element) => element.type === 'chart');
	const point = chart?.type === 'chart' ? chart.chartData?.series[0]?.dataPoints?.[1] : undefined;
	expect(point?.spPr?.fillColor?.toUpperCase()).toBe(colors.accent1);
	restyled.handler.dispose();
});
