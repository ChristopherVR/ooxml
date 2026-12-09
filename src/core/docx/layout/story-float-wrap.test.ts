import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import {
	createDocument,
	loadDocx,
	signedTwips,
	twips,
	type InlineImage,
	type Paragraph,
} from '../index';
import type { Table } from '../model';
import { createFakeMeasurer, createPageStories, layoutDocumentModel } from './index';
import { flowStory } from './story-flow';
import type { LayoutPageBox } from './result';
import { at } from './test-helpers';
import { floatExclusions } from './wrap';

const measure = createFakeMeasurer();
const load = async (name: string) =>
	(
		await loadDocx(
			await readFile(
				new URL(`./fixtures/story-float-wrap/issue-351-${name}.docx`, import.meta.url),
			),
		)
	).model;

function bodyLines(page: LayoutPageBox) {
	return at(page.columns, 0).blocks.flatMap((box) =>
		box.kind === 'paragraph'
			? box.lines
					.filter((line) => line.fragments.some((fragment) => fragment.text.trim()))
					.map((line) => ({
						...line,
						yPx: page.marginTopPx + box.yPx + line.yPx,
					}))
			: [],
	);
}

it('clears the header text box on every body line beside it', async () => {
	const model = await load('header-shape-wrap-square');
	const { pages } = layoutDocumentModel(model, measure);
	const stories = createPageStories(model, pages, measure);
	for (const [index, page] of pages.entries()) {
		const picture = at(at(stories(index), 0).floats, 0);
		expect(picture).toMatchObject({ wrap: 'square', widthPx: 211, heightPx: 854 });
		const bottom = picture.yPx + picture.heightPx;
		const beside = bodyLines(page).filter(
			(line) => line.yPx < bottom && line.yPx + line.heightPx > picture.yPx,
		);
		expect(beside.length).toBeGreaterThan(0);
		const inset = picture.xPx + picture.widthPx + 12 - page.marginLeftPx;
		expect(inset).toBeCloseTo(141.5333);
		for (const line of beside) {
			expect(at(line.fragments, 0).xPx).toBeCloseTo(inset);
			expect(line.fragments.every((fragment) => fragment.xPx >= inset - 0.01)).toBe(true);
		}
	}
	const first = at(pages, 0);
	const picture = at(at(stories(0), 0).floats, 0);
	const below = bodyLines(first).filter((line) => line.yPx >= picture.yPx + picture.heightPx);
	expect(below.length).toBeGreaterThan(0);
	expect(below.map((line) => at(line.fragments, 0).xPx)).toEqual(below.map(() => 0));
	expect(layoutDocumentModel(model, measure).pages.map(bodyLines)).toEqual(pages.map(bodyLines));
});

it('keeps the body-anchored control wrapping at the same inset', async () => {
	const model = await load('header-shape-wrap-square-control');
	const { pages } = layoutDocumentModel(model, measure);
	expect(pages).toHaveLength(2);
	const first = at(pages, 0);
	const picture = at(first.floats, 0);
	expect(picture.wrap).toBe('square');
	const inset = picture.xPx + picture.widthPx + 12 - first.marginLeftPx;
	expect(bodyLines(first).some((line) => Math.abs(at(line.fragments, 0).xPx - inset) < 0.01)).toBe(
		true,
	);
});

it('lets text use the full width beside a nonwrapping header float', async () => {
	const model = await load('header-shape-wrap-square');
	const header = at(model.sections, 0).headers?.default;
	const run = header?.blocks
		.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
		.find((run) => run.image?.anchored);
	if (!run?.image?.placement) throw new Error('Expected a header float');
	run.image.placement = { ...run.image.placement, wrap: 'none', behindText: true };
	const { pages } = layoutDocumentModel(model, measure);
	const page = at(pages, 0);
	const picture = at(at(createPageStories(model, pages, measure)(0), 0).floats, 0);
	expect(picture).toMatchObject({ wrap: 'none', behindText: true });
	const overlapping = bodyLines(page).filter(
		(line) => line.yPx >= picture.yPx && line.yPx < picture.yPx + picture.heightPx,
	);
	expect(overlapping.length).toBeGreaterThan(0);
	expect(overlapping.every((line) => at(line.fragments, 0).xPx === 0)).toBe(true);
});

it('wraps body lines around the same shape anchored in a footer', async () => {
	const model = await load('header-shape-wrap-square');
	const section = at(model.sections, 0);
	const content = section.headers?.default;
	const run = content?.blocks
		.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
		.find((run) => run.image?.anchored);
	if (!content || !run?.image?.placement) throw new Error('Expected a header float');
	delete section.headers;
	section.footers = { default: content };
	run.image.placement = { ...run.image.placement, relativeFromV: 'page', offsetYPx: 300 };
	const { pages } = layoutDocumentModel(model, measure);
	const page = at(pages, 0);
	const footer = at(createPageStories(model, pages, measure)(0), 0);
	expect(footer.kind).toBe('footer');
	const picture = at(footer.floats, 0);
	expect(picture.yPx).toBe(300);
	const lines = bodyLines(page);
	expect(at(at(lines, 0).fragments, 0).xPx).toBe(0);
	const beside = lines.filter((line) => line.yPx >= picture.yPx);
	expect(beside.length).toBeGreaterThan(0);
	const inset = picture.xPx + picture.widthPx + 12 - page.marginLeftPx;
	expect(beside.every((line) => Math.abs(at(line.fragments, 0).xPx - inset) < 0.01)).toBe(true);
});

it('grows a footer upward around a drawing anchored to the bottom margin', async () => {
	const model = await load('header-shape-wrap-square');
	const section = at(model.sections, 0);
	const paragraph = (id: string): Paragraph => ({
		type: 'paragraph',
		id,
		runs: [{ text: id }],
		spacingBeforeTwips: twips(0),
		spacingAfterTwips: twips(0),
	});
	const drawing = (wrap: 'none' | 'square'): InlineImage => ({
		relId: 'footer-rule',
		partName: 'word/media/footer-rule.png',
		contentType: 'image/png',
		anchored: true,
		widthPx: 720,
		heightPx: 3,
		placement: {
			wrap,
			relativeFrom: 'margin',
			relativeFromV: 'bottomMargin',
			offsetYPx: 30,
			wrapVerticalPx: { top: 5, bottom: 6 },
		},
	});
	model.blocks = [paragraph('body')];
	section.endsAtBlockId = 'body';
	section.marginBottomTwips = twips(1350);
	section.footerDistanceTwips = twips(0);
	delete section.headers;
	const measurer = { widthOf: (text: string) => text.length * 8, lineHeightOf: () => 20 };
	const place = (wrap: 'none' | 'square') => {
		const anchor = paragraph('second');
		anchor.runs.push({ text: '', image: drawing(wrap) });
		section.footers = {
			default: { blocks: [paragraph('first'), anchor, paragraph('third'), paragraph('last')] },
		};
		const { pages } = layoutDocumentModel(model, measurer);
		return { page: at(pages, 0), footer: at(createPageStories(model, pages, measurer)(0), 0) };
	};
	const before = place('none');
	const after = place('square');
	const lineTops = ({ footer }: typeof after) =>
		footer.blocks.flatMap((block) =>
			block.kind === 'paragraph' ? block.lines.map((line) => footer.y + block.yPx + line.yPx) : [],
		);
	const beforeTops = lineTops(before);
	const afterTops = lineTops(after);
	const second = at(beforeTops, 1);
	const growth = 39 - (second - at(beforeTops, 0));
	expect(at(afterTops, 0)).toBeCloseTo(at(beforeTops, 0) - growth);
	for (const index of [1, 2, 3]) expect(at(afterTops, index)).toBeCloseTo(at(beforeTops, index));
	expect(at(after.footer.floats, 0).yPx).toBeCloseTo(second - 9);
	expect(after.footer.heightPx).toBeCloseTo(before.footer.heightPx + growth);
	expect(after.page.marginBottomPx).toBeCloseTo(after.footer.heightPx);
});

it('keeps wrapping on pages that only exist after reflow', async () => {
	const model = await load('header-shape-wrap-square');
	const run = at(model.sections, 0)
		.headers?.default?.blocks.flatMap((block) => (block.type === 'paragraph' ? block.runs : []))
		.find((run) => run.image?.anchored);
	if (!run?.image) throw new Error('Expected a header float');
	run.image.widthPx = 580;
	run.image.heightPx = 950;
	const { pages } = layoutDocumentModel(model, measure);
	expect(pages.length).toBeGreaterThan(4);
	const stories = createPageStories(model, pages, measure);
	for (const [index, page] of pages.entries()) {
		const { xPx, widthPx } = at(at(stories(index), 0).floats, 0);
		const inset = xPx + widthPx + 12 - page.marginLeftPx;
		const lines = bodyLines(page);
		expect(lines.length).toBeGreaterThan(0);
		expect(lines.every((line) => at(line.fragments, 0).xPx >= inset - 0.01)).toBe(true);
	}
});

it('turns only wrapping page floats into exclusions with side and vertical clearance', async () => {
	const model = await load('header-shape-wrap-square');
	const { pages } = layoutDocumentModel(model, measure);
	const picture = at(at(createPageStories(model, pages, measure)(0), 0).floats, 0);
	// distT/distB (45720 EMU) keep the text clear above and below the picture too.
	const { top, bottom } = picture.wrapVerticalPx ?? { top: 0, bottom: 0 };
	expect(top).toBeCloseTo(4.8, 6);
	expect(
		floatExclusions([picture, { ...picture, inCell: true }, { ...picture, wrap: 'none' }]),
	).toEqual([
		{
			anchorParagraphId: picture.blockId,
			xPx: picture.xPx - 12,
			yPx: picture.yPx - top,
			widthPx: picture.widthPx + 24,
			heightPx: picture.heightPx + top + bottom,
			topAndBottom: false,
			bothSides: true,
		},
	]);
});

it('keeps header text over a behind-text picture that also carries a wrap setting', async () => {
	const model = await load('header-shape-wrap-square');
	const text = { text: 'Header' };
	const picture = {
		text: '',
		image: {
			relId: 'rId1',
			partName: 'word/media/background.png',
			contentType: 'image/png',
			widthPx: 400,
			heightPx: 100,
			anchored: true,
			placement: { relativeFromV: 'paragraph', wrap: 'tight', behindText: true },
		},
	};
	const plain = flowStory(
		model,
		[{ type: 'paragraph', id: 'header', runs: [text] }],
		400,
		measure,
		{},
		() => {},
	);
	const withPicture = flowStory(
		model,
		[{ type: 'paragraph', id: 'header', runs: [picture, text] }],
		400,
		measure,
		{},
		() => {},
	);
	expect(withPicture.heightPx).toBe(plain.heightPx);
});

// Word 16, 2462: the default header holds a table floating against the page bottom (tblpYSpec
// bottom), above the body's bottom margin. The body line that would reach the table goes to the
// next page, as beside a header picture: Word starts page 3 with « réception du bon de commande ».
it('keeps body lines off a header table floating against the page', () => {
	const model = createDocument();
	model.blocks = Array.from({ length: 80 }, (_, index) => ({
		type: 'paragraph' as const,
		id: `b${index}`,
		runs: [{ text: `line ${index}` }],
	}));
	const rows = Array.from({ length: 8 }, (_, index) => [
		{ paragraphs: [{ type: 'paragraph' as const, id: `c${index}`, runs: [{ text: 'cell' }] }] },
	]);
	const table: Table = {
		type: 'table',
		id: 'floating',
		grid: [twips(9000)],
		floating: {
			horizontalAnchor: 'page',
			xAlign: 'center',
			verticalAnchor: 'page',
			yAlign: 'bottom',
		},
		rows,
	};
	model.sections = [
		{
			endsAtBlockId: 'b79',
			type: 'nextPage',
			pageWidthTwips: twips(11906),
			pageHeightTwips: twips(16838),
			orientation: 'portrait',
			columns: { count: 1, equalWidth: true },
			marginTopTwips: signedTwips(1417),
			marginRightTwips: twips(1417),
			marginBottomTwips: signedTwips(1417),
			marginLeftTwips: twips(1417),
			headerDistanceTwips: twips(284),
			headers: { default: { blocks: [table, { type: 'paragraph', id: 'h', runs: [] }] } },
		},
	];
	const { pages } = layoutDocumentModel(model, measure);
	const page = at(pages, 0);
	const placed = at(createPageStories(model, pages, measure)(0), 0);
	const box = placed.blocks.find((block) => block.kind === 'table');
	if (!box) throw new Error('Expected the header table');
	const top = placed.y + box.yPx;
	expect(top + box.heightPx).toBeCloseTo(page.heightPx, 3);
	expect(top).toBeLessThan(page.heightPx - page.marginBottomPx);
	const lines = bodyLines(page);
	expect(lines.length).toBeGreaterThan(0);
	// Without the table the page holds lines down to its bottom margin, past the table's top.
	for (const line of lines) expect(line.yPx).toBeLessThan(top);
	const last = at(lines, lines.length - 1);
	expect(last.yPx).toBeGreaterThan(top - 2 * last.heightPx - 12);
});
