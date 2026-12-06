// @vitest-environment jsdom
import printStyles from './styles/print.css?raw';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from 'ooxml-core/docx';
import { createFakeMeasurer, layoutDocumentModel, type LayoutResult } from 'ooxml-core/docx/layout';
import { renderPrintLayout } from './print-layout';
import { at } from './test-support';

function sampleResult(): LayoutResult {
	return {
		approximations: ['example approximation'],
		pages: [
			{
				index: 0,
				sectionIndex: 0,
				pageInSection: 0,
				widthPx: 300,
				heightPx: 200,
				marginTopPx: 10,
				marginRightPx: 10,
				marginBottomPx: 10,
				marginLeftPx: 10,
				columns: [
					{
						xPx: 0,
						widthPx: 280,
						blocks: [
							{
								kind: 'paragraph',
								blockId: 'p1',
								yPx: 0,
								heightPx: 20,
								lines: [
									{
										yPx: 0,
										heightPx: 20,
										sourceStart: 0,
										sourceEnd: 5,
										fragments: [{ text: 'hello', xPx: 0, widthPx: 40, runIndex: 0 }],
									},
								],
							},
						],
					},
				],
			},
		],
	};
}

describe('renderPrintLayout', () => {
	it('paints block, row and cell tags in the laid out paragraphs', async () => {
		const file = join(
			import.meta.dirname,
			'../../../core/docx/layout/fixtures/word-layout-reports/block-content-control-tags.docx',
		);
		const { model } = await loadDocx(new Uint8Array(await readFile(file)));
		const { element } = renderPrintLayout(layoutDocumentModel(model, createFakeMeasurer()));
		const tags = [...element.querySelectorAll<HTMLElement>('.dve-print-content-control-tag')];
		expect(tags.map((tag) => [tag.dataset.tagEdge, tag.textContent])).toEqual([
			['start', 'Block'],
			['end', 'Block'],
			['start', 'Rows'],
			['start', 'Cells'],
			['end', 'Cells'],
			['end', 'Rows'],
		]);
		expect(tags.every((tag) => tag.style.fontFamily.includes('Tahoma'))).toBe(true);
		expect(tags.every((tag) => tag.style.fontSize === '8pt')).toBe(true);
		expect(tags.every((tag) => Number.parseFloat(tag.style.width) > 0)).toBe(true);
	});

	it('paints the title and a closing tag in their reserved widths', () => {
		const result = sampleResult();
		const block = at(at(at(result.pages, 0).columns, 0).blocks, 0);
		if (block.kind !== 'paragraph') throw new Error('Expected a paragraph');
		const line = at(block.lines, 0);
		line.fragments = [
			{
				text: 'Condition',
				xPx: 0,
				widthPx: 40,
				runIndex: 0,
				contentControlTag: 'start',
				sourceStart: 0,
				sourceEnd: 0,
			},
			{ text: 'hello', xPx: 40, widthPx: 40, runIndex: 1, sourceStart: 0, sourceEnd: 5 },
			{
				text: '',
				xPx: 80,
				widthPx: 8,
				runIndex: 2,
				contentControlTag: 'end',
				sourceStart: 5,
				sourceEnd: 5,
			},
		];
		const rendered = renderPrintLayout(result);
		const tags = rendered.element.querySelectorAll<HTMLElement>('.dve-print-content-control-tag');
		expect(
			Array.from(tags, (tag) => [
				tag.textContent,
				tag.style.width,
				tag.getAttribute('aria-hidden'),
			]),
		).toEqual([
			['Condition', '40px', 'true'],
			['', '8px', 'true'],
		]);
	});

	it("draws Word's arc-sided tag outlines, marker and title baseline in points", async () => {
		const file = join(
			import.meta.dirname,
			'../../../core/docx/layout/fixtures/word-layout-reports/block-content-control-tags.docx',
		);
		const { model } = await loadDocx(new Uint8Array(await readFile(file)));
		const { element } = renderPrintLayout(layoutDocumentModel(model, createFakeMeasurer()));
		const tags = [...element.querySelectorAll<HTMLElement>('.dve-print-content-control-tag')];
		const [start, end] = tags.map((tag) => {
			const svg = tag.querySelector('svg.dve-print-content-control-tag-shape');
			const [outline, arrow] = [...(svg?.querySelectorAll('path') ?? [])];
			const viewBox = (svg?.getAttribute('viewBox') ?? '').split(' ').map(Number);
			return { tag, svg, outline, arrow, viewBox, text: svg?.querySelector('text') };
		});
		for (const { outline, svg } of [start!, end!]) {
			expect(svg?.getAttribute('height')).toBe(String(Number(((13.44 * 96) / 72).toFixed(3))));
			expect(outline?.getAttribute('fill')).toBe('#fcfcfc');
			expect(outline?.getAttribute('stroke')).toBe('#a0bed7');
			expect(outline?.getAttribute('stroke-width')).toBe('1.08');
		}
		const width = at(start!.viewBox, 2);
		expect(width * (96 / 72)).toBeCloseTo(Number.parseFloat(start!.tag.style.width), 2);
		// The opening tag starts 2.28 pt in at the bottom and bows left to the box edge.
		expect(start!.outline?.getAttribute('d')).toMatch(/^M 2\.28 13\.44 C -0\.\d+ /);
		expect(end!.outline?.getAttribute('d')).toMatch(/^M 0 13\.44 C 3\.\d+ /);
		expect(start!.arrow?.getAttribute('d')).toBe('M 2.34 6.78 L 4.5 5.1 L 4.5 8.46 Z');
		expect(start!.text?.getAttribute('x')).toBe('9');
		expect(start!.text?.getAttribute('y')).toBe('8.76');
		expect(start!.text?.getAttribute('font-size')).toBe('8');
		expect(end!.text?.getAttribute('x')).toBe('5.04');
		expect(start!.tag.textContent).toBe('Block');
	});
	it('limits separators to their continuous-section band and numbers each section', () => {
		const result = sampleResult();
		const page = result.pages[0]!;
		const first = page.columns[0]!;
		page.sectionIndices = [0, 1];
		page.columns = [
			{ ...first, sectionIndex: 0, startYPx: 0, endYPx: 20, separator: false },
			{
				xPx: 0,
				widthPx: 120,
				sectionIndex: 1,
				startYPx: 20,
				endYPx: 80,
				separator: true,
				blocks: first.blocks.map((block) => ({ ...block, blockId: 'p2', yPx: 20 })),
			},
			{
				xPx: 160,
				widthPx: 120,
				sectionIndex: 1,
				startYPx: 20,
				endYPx: 80,
				separator: true,
				blocks: [],
			},
		];
		const rendered = renderPrintLayout(result, undefined, {
			lineNumbers: [
				{ countBy: 1, start: 1, restart: 'newSection' },
				{ countBy: 1, start: 10, restart: 'newSection' },
			],
		});
		const rules = rendered.element.querySelectorAll<HTMLElement>('.dve-print-column-rule');
		expect(rules).toHaveLength(1);
		expect(rules[0]!.style.top).toBe('30px');
		expect(rules[0]!.style.height).toBe('60px');
		expect(
			Array.from(
				rendered.element.querySelectorAll('.dve-print-line-number'),
				(label) => label.textContent,
			),
		).toEqual(['1', '10']);
	});
	it('renders scaled text with independent spacing and threshold-controlled kerning', () => {
		const result = sampleResult();
		const block = result.pages[0]!.columns[0]!.blocks[0]!;
		if (block.kind !== 'paragraph') throw new Error('Expected paragraph');
		Object.assign(block.lines[0]!.fragments[0]!, {
			fontSizePt: 12,
			textScalePercent: 200,
			characterSpacingPx: 2,
			kerningThresholdPt: 12,
			topPx: 4,
			boxHeightPx: 20,
		});
		const rendered = renderPrintLayout(result);
		const span = rendered.element.querySelector('.dve-print-line span') as HTMLElement;
		expect(span.style.transform).toBe('scaleX(2)');
		expect(span.style.transformOrigin).toBe('left center');
		expect(span.style.letterSpacing).toBe('1px');
		expect(span.style.fontKerning).toBe('normal');
		expect(span.style.top).toBe('4px');
		expect(span.style.lineHeight).toBe('20px');
	});
	it('puts text on the baseline the measurer placed in its box (#382, #443)', () => {
		const result = sampleResult();
		const block = result.pages[0]!.columns[0]!.blocks[0]!;
		if (block.kind !== 'paragraph') throw new Error('Expected paragraph');
		Object.assign(block.lines[0]!.fragments[0]!, {
			fontFamily: 'Times New Roman',
			fontSizePt: 72,
			script: 'super',
			topPx: 0,
			boxHeightPx: 72,
		});
		const sizes: number[] = [];
		const rendered = renderPrintLayout(result, undefined, {
			measurer: {
				widthOf: () => 0,
				lineHeightOf: () => 72,
				ascentOf: (font) => {
					sizes.push(font.sizePx);
					return font.family === 'Times New Roman' ? 60 : 50;
				},
			},
		});
		const span = rendered.element.querySelector('.dve-print-line span') as HTMLElement;
		// The box keeps its height, and a strut puts the text's baseline at the measured ascent,
		// whatever the browser rounds the font's own ascent and descent to.
		expect(span.classList.contains('dve-print-text')).toBe(true);
		expect(span.style.height).toBe('72px');
		expect(span.style.getPropertyValue('--dve-print-baseline')).toBe('60px');
		expect(span.style.lineHeight).toBe('');
		// Word rounds 65% of 72 pt to the nearest half-point, which is 47 pt.
		expect(sizes).toHaveLength(1);
		expect(sizes[0]).toBeCloseTo((47 * 96) / 72, 6);
	});
	it('draws a column separator halfway across the gap', () => {
		const result = sampleResult();
		const page = result.pages[0]!;
		page.columns = [
			{ xPx: 0, widthPx: 120, blocks: [] },
			{ xPx: 160, widthPx: 120, blocks: [] },
		];
		page.columnSeparator = true;
		const rendered = renderPrintLayout(result);
		const rule = rendered.element.querySelector<HTMLElement>('.dve-print-column-rule')!;
		expect(rule.style.left).toBe('150px');
		expect(rule.style.height).toBe('180px');
	});
	it('renders one sheet per page sized from the page geometry', () => {
		const handle = renderPrintLayout(sampleResult());
		const pages = handle.element.querySelectorAll('.dve-print-page');
		expect(pages).toHaveLength(1);
		expect(handle.pageCount).toBe(1);
		expect((pages[0] as HTMLElement).style.width).toBe('300px');
		expect((pages[0] as HTMLElement).style.height).toBe('200px');
	});

	it('renders paragraph lines with their fragment text', () => {
		const handle = renderPrintLayout(sampleResult());
		const line = handle.element.querySelector('.dve-print-line')!;
		expect(line.textContent).toBe('hello');
	});

	it('maps a click on a rendered line back to a blockId/offset', () => {
		const handle = renderPrintLayout(sampleResult());
		const line = handle.element.querySelector('.dve-print-line') as HTMLElement;
		document.body.append(handle.element);
		const hit = handle.resolveClick(line, 0);
		expect(hit).not.toBeNull();
		expect(hit?.blockId).toBe('p1');
		expect(hit?.offset).toBeGreaterThanOrEqual(0);
		expect(hit?.offset).toBeLessThanOrEqual(5);
		handle.element.remove();
	});

	it('returns null when the clicked element is not part of a rendered line', () => {
		const handle = renderPrintLayout(sampleResult());
		expect(handle.resolveClick(document.body, 0)).toBeNull();
	});
});

describe('Print Layout paragraph border shadows', () => {
	it('draws the right and bottom lines again outside the frame', async () => {
		const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const side = (name: string) =>
			`<w:${name} w:val="single" w:sz="12" w:space="1" w:color="auto" w:shadow="1"/>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body><w:p><w:pPr><w:pBdr>${['top', 'left', 'bottom', 'right'].map(side).join('')}</w:pBdr></w:pPr><w:r><w:t>Bordered</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const { element } = renderPrintLayout(layoutDocumentModel(model, createFakeMeasurer()));
		const frame = element.querySelector<HTMLElement>('.dve-print-paragraph-frame')!;
		const shadows = [...frame.querySelectorAll<HTMLElement>('.dve-print-paragraph-shadow')];
		expect(shadows).toHaveLength(2);
		const line = (1.5 * 96) / 72;
		// The frame starts a line width down, leaving room for its shadow.
		expect(Number.parseFloat(frame.style.top)).toBeCloseTo(line, 5);
		expect(Number.parseFloat(shadows[0]!.style.width)).toBeCloseTo(line, 5);
		expect(Number.parseFloat(shadows[1]!.style.height)).toBeCloseTo(line, 5);
		expect(shadows[0]!.style.backgroundColor).not.toBe('');
	});
});

describe('Print Layout pictures', () => {
	it('draws the shaded border below a top-and-bottom picture', async () => {
		const fixture = join(
			import.meta.dirname,
			'../../../core/docx/layout/fixtures/float-in-bordered-paragraph/issue-352-picture-in-bordered-paragraph.docx',
		);
		const { model } = await loadDocx(await readFile(fixture));
		const layout = layoutDocumentModel(model, createFakeMeasurer());
		const { element } = renderPrintLayout(layout, () => 'blob:picture');
		const frame = element.querySelector<HTMLElement>('.dve-print-paragraph-frame')!;
		const picture = element.querySelector<HTMLElement>('.dve-print-float-behind')!;
		expect(picture).toBeTruthy();
		expect(Number.parseFloat(frame.style.top)).toBeCloseTo(169.667);
		expect(Number.parseFloat(frame.style.height)).toBeCloseTo(56.95, 1);
		expect(frame.style.borderTopStyle).toBe('solid');
		expect(frame.style.backgroundColor).toBe('rgb(224, 224, 224)');
	});

	const picture = {
		partName: 'word/media/a.png',
		contentType: 'image/png',
		widthPx: 60,
		heightPx: 30,
	};

	it('draws inline pictures on their line and floating pictures at their page position', () => {
		const result = sampleResult();
		const page = at(result.pages, 0);
		const paragraph = at(at(page.columns, 0).blocks, 0);
		if (paragraph.kind === 'paragraph')
			at(paragraph.lines, 0).fragments.push({
				text: '',
				xPx: 40,
				widthPx: 60,
				runIndex: 1,
				object: picture,
			});
		page.floats = [
			{
				blockId: 'p1',
				index: 0,
				originXPx: 100,
				originYPx: 100,
				xPx: 200,
				yPx: 150,
				...picture,
				behindText: false,
			},
			{
				blockId: 'p1',
				index: 1,
				originXPx: 0,
				originYPx: 0,
				xPx: 5,
				yPx: 5,
				...picture,
				partName: 'word/media/missing.png',
				behindText: true,
			},
		];
		const urls: Record<string, string> = { 'word/media/a.png': 'blob:a' };
		const { element } = renderPrintLayout(result, (partName) => urls[partName]);
		const inline = element.querySelector<HTMLImageElement>(
			'.dve-print-line img.dve-print-picture',
		)!;
		expect(inline.getAttribute('src')).toBe('blob:a');
		expect([inline.style.left, inline.style.width, inline.style.height]).toEqual([
			'40px',
			'60px',
			'30px',
		]);
		const floats = element.querySelectorAll<HTMLElement>('.dve-print-page > .dve-print-float');
		expect(floats).toHaveLength(2);
		const [firstFloat, secondFloat] = [at(floats, 0), at(floats, 1)];
		expect([firstFloat.style.left, firstFloat.style.top]).toEqual(['200px', '150px']);
		// The anchor paragraph, picture index and frame origin let a gesture find and move the picture.
		expect({ ...firstFloat.dataset }).toMatchObject({
			blockId: 'p1',
			floatIndex: '0',
			originX: '100',
			originY: '100',
		});
		expect(secondFloat.dataset.floatIndex).toBe('1');
		expect(secondFloat.classList.contains('dve-print-float-behind')).toBe(true);
		expect(secondFloat.classList.contains('dve-print-picture-missing')).toBe(true);
	});
});

describe('Print Layout tab leaders', () => {
	it('fills a tab with its leader across the tab width', () => {
		const result = sampleResult();
		const paragraph = at(at(at(result.pages, 0).columns, 0).blocks, 0);
		if (paragraph.kind === 'paragraph')
			at(paragraph.lines, 0).fragments.push(
				{ text: '', xPx: 40, widthPx: 120, runIndex: 0, leader: 'dot' },
				{ text: '', xPx: 160, widthPx: 30, runIndex: 0, leader: 'underscore' },
			);
		const { element } = renderPrintLayout(result);
		const leaders = element.querySelectorAll<HTMLElement>('.dve-print-leader');
		const [dots, rule] = [at(leaders, 0), at(leaders, 1)];
		expect(dots.style.width).toBe('120px');
		expect(dots.textContent).toMatch(/^\.{10,}$/);
		expect(rule.textContent).toBe('');
		expect(rule.style.borderBottom).toContain('solid');
	});
});

describe('Print Layout dot leaders on Word grid (#449)', () => {
	function leaderOf(originXPx: number, textEndPx: number, textScalePercent?: number) {
		const result = sampleResult();
		const page = at(result.pages, 0);
		page.marginLeftPx = originXPx;
		at(page.columns, 0).xPx = 0;
		const paragraph = at(at(page.columns, 0).blocks, 0);
		if (paragraph.kind === 'paragraph')
			at(paragraph.lines, 0).fragments.push({
				text: '',
				xPx: textEndPx,
				widthPx: 200,
				runIndex: 0,
				leader: 'dot',
				fontFamily: 'Calibri',
				fontSizePt: 11,
				...(textScalePercent ? { textScalePercent } : {}),
			});
		const { element } = renderPrintLayout(result, undefined, { measurer: createFakeMeasurer() });
		return at(element.querySelectorAll<HTMLElement>('.dve-print-leader'), 0);
	}

	it('starts in the first cell of the grid at or after the end of the text', () => {
		const leader = leaderOf(94.45, 40.3);
		const left = parseFloat(leader.style.left);
		const count = leader.textContent!.length;
		const advance = parseFloat(leader.style.width) / count;
		expect(left).toBeGreaterThanOrEqual(40.3);
		expect(left).toBeLessThan(40.3 + advance + 1e-6);
		// The cell starts on a whole multiple of the advance from the page's edge.
		const cell = ((94.45 + left) * 600) / 96 / ((advance * 600) / 96);
		expect(Math.abs(cell - Math.round(cell))).toBeLessThan(1e-6);
		expect(left + parseFloat(leader.style.width)).toBeLessThanOrEqual(240.3 + 1e-6);
		expect(leader.textContent).toBe('.'.repeat(count));
	});

	it('moves with the paragraph on the page: the grid is the page, not the line', () => {
		const a = leaderOf(94.45, 40.3);
		const b = leaderOf(94.45 + 1.1, 40.3);
		expect(a.textContent!.length).toBeGreaterThan(20);
		expect(a.style.left).not.toBe(b.style.left);
	});

	it("draws a scaled leader's dots one scaled cell apart", () => {
		// The span is drawn scaleX(scale): each character plus its letter spacing must come out at
		// the leader's cell, which already holds the tab's character scale.
		const dotPx = createFakeMeasurer().widthOf('.', { family: 'Calibri', sizePx: (11 * 96) / 72 });
		const pitch = (leader: HTMLElement) =>
			parseFloat(leader.style.width) / leader.textContent!.length;
		for (const [percent, dots] of [
			[100, 22],
			[150, 14],
			[90, 24],
		] as const) {
			const leader = leaderOf(94.45, 40.3, percent === 100 ? undefined : percent);
			expect(leader.textContent!.length).toBe(dots);
			expect(dotPx + parseFloat(leader.style.letterSpacing)).toBeCloseTo(pitch(leader), 3);
		}
	});
});

describe('Print Layout small caps (#450)', () => {
	it('draws lowercase letters as capitals at 0.8 of the size, on a half point', () => {
		const result = sampleResult();
		const paragraph = at(at(at(result.pages, 0).columns, 0).blocks, 0);
		if (paragraph.kind === 'paragraph')
			at(paragraph.lines, 0).fragments = [
				{
					text: 'Ab cD',
					xPx: 0,
					widthPx: 60,
					runIndex: 0,
					smallCaps: true,
					fontFamily: 'Arial',
					fontSizePt: 11,
				},
			];
		const { element } = renderPrintLayout(result);
		const span = element.querySelector<HTMLElement>('.dve-print-line span')!;
		const style = document.createElement('style');
		style.textContent = printStyles;
		document.head.append(style);
		document.body.append(element);
		try {
			const small = span.querySelector('.dve-small-caps')!;
			expect(getComputedStyle(span).position).toBe('absolute');
			expect(getComputedStyle(small).position).not.toBe('absolute');
		} finally {
			element.remove();
			style.remove();
		}
		// The source text is kept; the browser's own small caps are not asked for.
		expect(span.textContent).toBe('Ab cD');
		expect(span.style.fontVariantCaps).toBe('');
		const pieces = [...span.querySelectorAll<HTMLElement>('.dve-small-caps')];
		expect(pieces.map((piece) => piece.textContent)).toEqual(['b c']);
		// 11 pt gives 9 pt (8.8 pt on a half point), the way Word's PDF draws it.
		expect(pieces[0]!.style.fontSize).toBe('9pt');
		expect(pieces[0]!.style.textTransform).toBe('uppercase');
	});
});

describe('Print Layout small caps with horizontal scaling (#450)', () => {
	it('scales the small-caps pieces with their run, which keeps its natural width', () => {
		const result = sampleResult();
		const paragraph = at(at(at(result.pages, 0).columns, 0).blocks, 0);
		if (paragraph.kind === 'paragraph')
			at(paragraph.lines, 0).fragments = [
				{
					text: 'Ab cD',
					xPx: 0,
					widthPx: 90,
					runIndex: 0,
					smallCaps: true,
					textScalePercent: 150,
					fontFamily: 'Arial',
					fontSizePt: 11,
				},
			];
		const { element } = renderPrintLayout(result);
		const span = element.querySelector<HTMLElement>('.dve-print-line span')!;
		// The whole run, pieces included, is scaled once from its left edge.
		expect(span.style.transform).toBe('scaleX(1.5)');
		expect(span.style.transformOrigin).toBe('left center');
		expect(span.textContent).toBe('Ab cD');
		const pieces = [...span.querySelectorAll<HTMLElement>('.dve-small-caps')];
		expect(pieces.map((piece) => piece.textContent)).toEqual(['b c']);
		expect(pieces[0]!.style.fontSize).toBe('9pt');
		expect(pieces.some((piece) => piece.style.transform !== '')).toBe(false);
	});
});

describe('Print Layout tables', () => {
	it('draws cells at their grid positions with borders, shading and vertical alignment', () => {
		const line = {
			yPx: 0,
			heightPx: 20,
			sourceStart: 0,
			sourceEnd: 1,
			fragments: [{ text: 'x', xPx: 0, widthPx: 10, runIndex: 0 }],
		};
		const paragraph = {
			kind: 'paragraph' as const,
			blockId: 'c',
			yPx: 1,
			heightPx: 20,
			lines: [line],
		};
		const red = { widthPx: 1, style: 'solid' as const, color: '#ff0000' };
		const result = sampleResult();
		at(at(result.pages, 0).columns, 0).blocks = [
			{
				kind: 'table',
				blockId: 't',
				xPx: 40,
				yPx: 0,
				heightPx: 60,
				rows: [
					{
						yPx: 0,
						heightPx: 60,
						repeated: false,
						cells: [[paragraph], [paragraph]],
						geometry: [
							{
								xPx: 0,
								widthPx: 100,
								paddingLeftPx: 7,
								paddingRightPx: 7,
								contentHeightPx: 21,
								borders: { top: red, left: red, right: red, bottom: red },
							},
							{
								xPx: 100,
								widthPx: 150,
								paddingLeftPx: 7,
								paddingRightPx: 7,
								contentHeightPx: 21,
								shading: '#ffff00',
								verticalAlign: 'bottom',
								borders: { top: red, left: red, right: red, bottom: red },
							},
						],
					},
				],
			},
		];
		const { element } = renderPrintLayout(result);
		const table = element.querySelector<HTMLElement>('.dve-print-table')!;
		expect(table.style.left).toBe('40px');
		const cells = element.querySelectorAll<HTMLElement>('.dve-print-cell');
		const [first, second] = [at(cells, 0), at(cells, 1)];
		expect([first.style.left, first.style.width, second.style.left]).toEqual([
			'0px',
			'100px',
			'100px',
		]);
		// Shared vertical edges are drawn once, centred a quarter point right of each gridline as
		// in Word's PDF, and cost the cells no room.
		expect([first.style.borderLeft, second.style.borderRight]).toEqual(['', '']);
		const rules = [...element.querySelectorAll<HTMLElement>('.dve-print-cell-rule')];
		expect(rules.map((rule) => rule.style.left)).toEqual(['-0.18px', '99.82px', '249.82px']);
		expect(at(rules, 2).style.borderLeft).toBe('1px solid rgb(255, 0, 0)');
		expect(second.style.background).toContain('rgb(255, 255, 0)');
		const content = second.querySelector<HTMLElement>('.dve-print-cell-content')!;
		expect([content.style.left, content.style.top]).toEqual(['8px', '38px']);
	});
});

describe('Print Layout footnotes', () => {
	it('draws the footnote area above the bottom margin with a separator rule', () => {
		const result = sampleResult();
		const line = {
			yPx: 0,
			heightPx: 20,
			sourceStart: 0,
			sourceEnd: 1,
			fragments: [{ text: '1', xPx: 0, widthPx: 6, runIndex: 0, script: 'super' as const }],
		};
		at(result.pages, 0).footnotes = [
			{
				id: '1',
				yPx: 0,
				heightPx: 20,
				paragraphs: [{ kind: 'paragraph', blockId: 'n1', yPx: 0, heightPx: 20, lines: [line] }],
			},
		];
		const { element } = renderPrintLayout(result);
		const area = element.querySelector<HTMLElement>('.dve-print-footnotes')!;
		// 200px page − 10px bottom margin − 20px of notes.
		expect([area.style.top, area.style.left]).toEqual(['170px', '10px']);
		expect(area.querySelector('.dve-print-footnote-separator')).not.toBeNull();
		const mark = area.querySelector<HTMLElement>('.dve-print-line span')!;
		expect(mark.textContent).toBe('1');
		expect(mark.style.fontSize).toBe('6.5pt');
	});
	it('positions balanced columns against the maximum height rather than their combined height', () => {
		const result = sampleResult(),
			page = result.pages[0]!;
		page.footnoteHeightPx = 30;
		page.footnotes = [
			{ id: '1', yPx: 0, heightPx: 30, xPx: 0, widthPx: 120, columnIndex: 0, paragraphs: [] },
			{ id: '1', yPx: 0, heightPx: 20, xPx: 160, widthPx: 120, columnIndex: 1, paragraphs: [] },
		];
		const { element } = renderPrintLayout(result);
		const area = element.querySelector<HTMLElement>('.dve-print-footnotes')!;
		expect(area.style.top).toBe('160px');
		const notes = [...area.querySelectorAll<HTMLElement>('.dve-print-footnote')];
		expect(notes.map((note) => [note.style.left, note.style.width, note.style.top])).toEqual([
			['0px', '120px', '0px'],
			['160px', '120px', '0px'],
		]);
	});
});
