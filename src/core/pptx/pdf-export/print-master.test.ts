import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { EMU_PER_POINT } from '../../units/constants';
import { PresentationBuilder } from '../core/builders/sdk/PresentationBuilder';
import type { PptxData, PptxNotesMaster } from '../core/types';
import { PptxHandler } from '../index';
import JSZip from 'jszip';
import { exportPptxPdf } from './index';

const marker = '#7015c7';

const data: PptxData = {
	width: 960,
	height: 540,
	notesWidthEmu: 540 * EMU_PER_POINT,
	notesHeightEmu: 720 * EMU_PER_POINT,
	slides: Array.from({ length: 7 }, (_, index) => ({
		id: String(index + 1),
		rId: 'rId' + (index + 1),
		slideNumber: index + 1,
		backgroundColor: marker,
		elements: [],
		notes: 'Notes caption ' + (index + 1),
	})),
};

const notesMaster: PptxNotesMaster = {
	path: 'ppt/notesMasters/notesMaster1.xml',
	placeholders: [
		{ type: 'sldImg', x: 55 / 0.75, y: 100, width: 400 / 0.75, height: 300 },
		{ type: 'body', x: 88 / 0.75, y: 440, width: 480, height: 208 / 0.75 },
	],
	elements: [
		{
			type: 'text',
			id: 'body',
			placeholderType: 'body',
			x: 117,
			y: 440,
			width: 480,
			height: 277,
			textStyle: { bodyInsetLeft: 12, bodyInsetTop: 7 / 0.75 },
		},
	],
};

it('positions a selectable notes page with its authored slide and body placeholders', async () => {
	const { bytes } = await exportPptxPdf({ ...data, notesMaster }, { slides: [0], layout: 'notes' });
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(1);
	const page = await pdf.page(0);
	expect(page).toMatchObject({ width: 540, height: 720 });
	const thumbnail = page.rules.find((item) => item.filled && item.color === marker);
	// The same frame in PowerPoint's PDF measured 54.96, 75.00, 454.96, 300.00 pt.
	expect(thumbnail?.x0).toBeCloseTo(55, 3);
	expect(thumbnail?.y0).toBeCloseTo(75, 3);
	expect(thumbnail?.x1).toBeCloseTo(455, 3);
	expect(thumbnail?.y1).toBeCloseTo(300, 3);
	expect(page.spans[0]).toMatchObject({ text: 'Notes caption 1', x: 97, y: 349, fontSize: 12 });
});

it('keeps local notes-page artwork when the speaker-notes body is absent', async () => {
	const textbox = {
		type: 'text',
		id: 'artwork',
		x: 120,
		y: 430,
		width: 360,
		height: 45,
		text: 'Notes artwork only',
		textStyle: { fontSize: 20 },
	} as const;
	const slide = { ...data.slides[0]!, notes: undefined };
	const deck: PptxData = {
		...data,
		slides: [
			{
				...slide,
				notesShapes: [
					textbox,
					{ ...textbox, id: 'hidden', text: 'Hidden notes artwork', hidden: true },
				],
			},
		],
		notesMaster,
	};
	async function printedText(layout: 'notes' | { handouts: 2 }) {
		const { bytes } = await exportPptxPdf(deck, { layout });
		return (await (await openPdf(bytes)).page(0)).spans.map(({ text }) => text).join(' ');
	}
	const notes = await printedText('notes');
	expect(notes).toContain(textbox.text);
	expect(notes).not.toContain('Hidden notes artwork');
	expect(await printedText({ handouts: 2 })).not.toContain(textbox.text);
});

it('prints rich speaker-note runs and ignores stale runs after a plain-text edit', async () => {
	const slides = data.slides.slice(0, 2).map((slide, index) => ({
		...slide,
		notes: index === 0 ? 'Plain Emphasis' : 'Fresh edit',
		notesSegments: [
			{ text: 'Plain ', style: {} },
			{ text: 'Emphasis', style: { bold: true, fontSize: 24, color: marker } },
		],
	}));
	const { bytes } = await exportPptxPdf({ ...data, slides, notesMaster }, { layout: 'notes' });
	const pdf = await openPdf(bytes);
	const [first, second] = [await pdf.page(0), await pdf.page(1)];
	expect(first.spans.find(({ text }) => text === 'Emphasis')).toMatchObject({
		fontSize: 18,
		color: marker,
	});
	expect(second.spans.map(({ text }) => text)).toEqual(['Fresh edit']);
});

it('prints handout master fields once per sheet and resolves inherited notes page numbers', async () => {
	const pageNumber = {
		type: 'text',
		id: 'number',
		placeholderType: 'sldNum',
		x: 600,
		y: 900,
		width: 100,
		height: 40,
		text: 'cached',
		textSegments: [{ text: 'cached', fieldType: 'slidenum', style: { fontSize: 16 } }],
	} as const;
	const header = {
		type: 'text',
		id: 'header',
		placeholderType: 'hdr',
		x: 10,
		y: 10,
		width: 250,
		height: 40,
		text: 'Printed header',
	} as const;
	const footer = { ...header, id: 'footer', placeholderType: 'ftr', text: 'Disabled footer' };
	const date = {
		...header,
		id: 'date',
		placeholderType: 'dt',
		x: 440,
		text: '2020-01-01',
		textSegments: [{ text: '2020-01-01', fieldType: 'datetimeFigureOut', style: {} }],
	};
	const elements = [
		{ ...pageNumber, textSegments: [...pageNumber.textSegments] },
		header,
		footer,
		date,
	];
	const slides = data.slides.map((slide) => ({
		...slide,
		notesShapes: [
			{ ...elements[0]!, x: 0, y: 0, width: 0, height: 0 },
			...notesMaster.elements!,
			{ ...header, id: 'artwork', placeholderType: undefined, y: 120, text: 'Notes artwork' },
		],
	}));
	const deck: PptxData = {
		...data,
		slides,
		firstSlideNumber: 10,
		notesMaster: { ...notesMaster, elements: [...notesMaster.elements!, ...elements] },
		handoutMaster: {
			path: 'ppt/handoutMasters/handoutMaster1.xml',
			elements,
			headerFooter: { hasFooter: false },
		},
	};
	const handouts = await exportPptxPdf(deck, {
		slides: [2, 3, 4],
		layout: { handouts: 2 },
		now: new Date(2026, 11, 1, 12),
	});
	const handoutPdf = await openPdf(handouts.bytes);
	expect((await handoutPdf.page(0)).spans.map(({ text }) => text)).toEqual([
		'1',
		'Printed header',
		'2026-12-01',
	]);
	expect((await handoutPdf.page(1)).spans.map(({ text }) => text)).toEqual([
		'2',
		'Printed header',
		'2026-12-01',
	]);
	const notes = await exportPptxPdf(deck, { slides: [2], layout: 'notes' });
	const notesPage = await (await openPdf(notes.bytes)).page(0);
	expect(notesPage.spans.map(({ text }) => text)).toEqual([
		'12',
		'Notes artwork',
		'Notes caption 3',
	]);
});

it.each([
	{ handouts: 1, columns: 1, nextTop: undefined, first: [37.8, 229.32, 502.3, 490.57] },
	{ handouts: 2, columns: 1, nextTop: 385.92, first: [37.8, 72.72, 502.3, 333.97] },
	{ handouts: 3, columns: 1, nextTop: 297.6, first: [37.8, 88.92, 259.18, 213.42] },
	{ handouts: 4, columns: 2, nextTop: 454.2, first: [37.8, 141.12, 259.18, 265.62] },
	{ handouts: 6, columns: 2, nextTop: 297.6, first: [37.8, 88.92, 259.18, 213.42] },
	{ handouts: 9, columns: 3, nextTop: 320.52, first: [37.8, 111.72, 178.18, 190.59] },
] as const)(
	'uses stored paper size and PowerPoint thumbnail positions for $handouts slides per handout',
	async ({ handouts, columns, nextTop, first }) => {
		const { bytes } = await exportPptxPdf(data, { layout: { handouts } });
		const pdf = await openPdf(bytes);
		expect(pdf.pageCount).toBe(Math.ceil(data.slides.length / handouts));
		const page = await pdf.page(0);
		expect(page).toMatchObject({ width: 540, height: 720 });
		const thumbnails = page.rules.filter((item) => item.filled && item.color === marker);
		expect(thumbnails).toHaveLength(Math.min(data.slides.length, handouts));
		const slot = thumbnails[0];
		expect(slot).toBeDefined();
		if (!slot) throw new Error('Expected the first thumbnail');
		for (const [index, actual] of [slot.x0, slot.y0, slot.x1, slot.y1].entries())
			expect(Math.abs(actual - first[index]!)).toBeLessThan(0.15);
		if (nextTop !== undefined)
			expect(Math.abs((thumbnails[1]?.y0 ?? 0) - nextTop)).toBeLessThan(0.15);
		if (handouts === 3) {
			const rules = page.rules.filter((rule) => rule.kind === 'line' && rule.stroked);
			expect(rules).toHaveLength(21);
			// PowerPoint's first writing rule starts at [280.85, 106.70] pt.
			expect(Math.abs((rules[0]?.x0 ?? 0) - 280.85)).toBeLessThan(0.1);
			expect(Math.abs((rules[0]?.y0 ?? 0) - 106.7)).toBeLessThan(0.1);
			const last = await pdf.page(2);
			expect(last.rules.filter((rule) => rule.kind === 'line' && rule.stroked)).toHaveLength(7);
		}
		if (columns > 1) {
			expect(thumbnails[handouts / columns]?.x0).toBeGreaterThan(slot.x0);
			expect(thumbnails[handouts / columns]?.y0).toBeCloseTo(slot.y0);
		}
	},
);

it.each([
	{ handouts: 1, first: [50.4, 95.88, 669.65, 444.13] },
	{ handouts: 2, first: [50.4, 186.96, 345.65, 352.96] },
	{ handouts: 3, first: [50.4, 99.84, 237.65, 205.09] },
	{ handouts: 4, first: [50.4, 69.48, 345.65, 235.48] },
	{ handouts: 6, first: [50.4, 99.84, 237.65, 205.09] },
	{ handouts: 9, first: [50.4, 60.72, 237.65, 165.97] },
] as const)('matches the native landscape $handouts-up grid', async ({ handouts, first }) => {
	const { bytes } = await exportPptxPdf(
		{ ...data, notesWidthEmu: data.notesHeightEmu, notesHeightEmu: data.notesWidthEmu },
		{ layout: { handouts } },
	);
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(Math.ceil(data.slides.length / handouts));
	const page = await pdf.page(0);
	expect(page).toMatchObject({ width: 720, height: 540 });
	const thumbnails = page.rules.filter((rule) => rule.filled && rule.color === marker);
	expect(thumbnails).toHaveLength(Math.min(handouts, data.slides.length));
	const slot = thumbnails[0]!;
	for (const [index, actual] of [slot.x0, slot.y0, slot.x1, slot.y1].entries())
		expect(Math.abs(actual - first[index]!)).toBeLessThan(0.25);
	if (handouts > 1) {
		expect(thumbnails[1]?.x0).toBeGreaterThan(slot.x1);
		expect(thumbnails[1]?.y0).toBeCloseTo(slot.y0);
	}
	if (handouts === 3) {
		const rules = page.rules.filter((rule) => rule.kind === 'line' && rule.stroked);
		expect(rules).toHaveLength(21);
		expect(rules[0]?.x0).toBeCloseTo(slot.x0);
		expect(Math.abs((rules[0]?.y0 ?? 0) - 349.87)).toBeLessThan(0.25);
		const last = await pdf.page(2);
		expect(last.rules.filter((rule) => rule.kind === 'line' && rule.stroked)).toHaveLength(7);
	}
});

it('uses notes page placeholder frames from the loaded package ahead of the master frames', async () => {
	const { handler, data: deck, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank').build();
	deck.slides.push(slide);
	slide.notes = 'Local speaker notes';
	slide.backgroundColor = marker;
	const saved = await handler.save(deck.slides);
	const zip = await JSZip.loadAsync(saved);
	const path = 'ppt/notesSlides/notesSlide1.xml';
	const notes = await zip.file(path)!.async('string');
	const frame = (x: number, y: number, cx: number, cy: number) =>
		`<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm></p:spPr>`;
	const withFrames = notes
		.replace(/<p:spPr(?:\s*\/>|><\/p:spPr>)/u, frame(1828800, 4572000, 3657600, 1524000))
		.replace(
			'</p:spTree>',
			'<p:sp><p:nvSpPr><p:cNvPr id="42" name="Slide Image"/><p:cNvSpPr/>' +
				'<p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>' +
				frame(914400, 914400, 4572000, 2571750) +
				'</p:sp></p:spTree>',
		);
	zip.file(path, withFrames);
	const loaded = await new PptxHandler().load(await zip.generateAsync({ type: 'arraybuffer' }));
	expect(loaded.slides[0]?.notesShapes).toEqual(
		expect.arrayContaining([
			expect.objectContaining({ placeholderType: 'sldimg', x: 96, y: 96 }),
			expect.objectContaining({ placeholderType: 'body', x: 192, y: 480 }),
		]),
	);
	const { bytes } = await exportPptxPdf({ ...loaded, notesMaster }, { layout: 'notes' });
	const page = await (await openPdf(bytes)).page(0);
	const thumbnail = page.rules.find((rule) => rule.filled && rule.color === marker);
	expect(thumbnail?.x0).toBeCloseTo(72);
	expect(thumbnail?.y0).toBeCloseTo(72);
	expect(page.spans.find((span) => span.text === slide.notes)).toMatchObject({
		x: 153,
		y: 379,
	});
});

it('applies per-level notes master styles, paragraph margin, and underline/strikethrough in notes', async () => {
	const data: PptxData = {
		width: 960,
		height: 540,
		notesMaster: {
			path: 'ppt/notesMasters/notesMaster1.xml',
			notesStyle: {
				0: { fontSize: 16, color: '#112233' },
				1: { fontSize: 12, color: '#CC3300', italic: true },
			},
		},
		slides: [
			{
				id: '1',
				rId: 'rId1',
				slideNumber: 1,
				elements: [],
				notes: 'Top note\nSub note',
				notesSegments: [
					{ text: 'Top note', paragraphLevel: 0, style: { underline: true } },
					{ text: '\n', style: {} },
					{
						text: 'Sub note',
						paragraphLevel: 1,
						style: { paragraphMarginLeft: 32, strikethrough: true },
					},
				],
			},
		],
	};
	const { bytes } = await exportPptxPdf(data, { layout: 'notes' });
	const page = await (await openPdf(bytes)).page(0);
	const top = page.spans.find((span) => span.text === 'Top note');
	const sub = page.spans.find((span) => span.text === 'Sub note');
	expect(top).toBeDefined();
	expect(sub).toBeDefined();
	expect(sub!.x).toBeGreaterThan(top!.x);
	expect(sub!.fontSize).toBeLessThan(top!.fontSize);
	// Underline and strikethrough rules are drawn as filled horizontal bars
	const bars = page.rules.filter((rule) => rule.filled && rule.x1 > rule.x0 && rule.y1 > rule.y0);
	expect(bars.length).toBeGreaterThanOrEqual(2);
});

it('prints handout master artwork once on every handout sheet only', async () => {
	const artwork = {
		type: 'text',
		id: 'handout-artwork',
		text: 'Handout masthead',
		x: 93,
		y: 48,
		width: 373,
		height: 40,
		textStyle: { fontSize: 20 },
	} as const;
	const deck: PptxData = {
		...data,
		handoutMaster: {
			path: 'ppt/handoutMasters/handoutMaster1.xml',
			placeholders: [],
			elements: [artwork, { ...artwork, id: 'hidden', text: 'Hidden masthead', hidden: true }],
		},
	};
	const handouts = await openPdf((await exportPptxPdf(deck, { layout: { handouts: 3 } })).bytes);
	expect(handouts.pageCount).toBe(3);
	for (let i = 0; i < handouts.pageCount; i++) {
		const { spans } = await handouts.page(i);
		expect(spans.filter(({ text }) => text === artwork.text)).toHaveLength(1);
		expect(spans.some(({ text }) => text === 'Hidden masthead')).toBe(false);
	}
	for (const layout of ['slides', 'notes'] as const) {
		const other = await openPdf((await exportPptxPdf(deck, { layout })).bytes);
		expect((await other.page(0)).spans.some(({ text }) => text === artwork.text)).toBe(false);
	}
});
