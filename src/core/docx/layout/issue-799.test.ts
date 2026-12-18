import { expect, it } from 'vitest';
import { loadDocx, twips, type InlineImage, type Paragraph } from '../index';
import { textBoxLayoutFixture } from '../test-support/text-box-layout-fixture';
import { createPageStories, layoutDocumentModel } from './index';

const measure = { widthOf: (s: string) => s.length * 5, lineHeightOf: () => 12 };

async function story(allowOverlap: false | undefined, rectangleOffset = -29.8) {
	const { model } = await loadDocx(await textBoxLayoutFixture([]));
	const section = model.sections![0]!;
	const image = (
		i: number,
		widthPx: number,
		heightPx: number,
		placement: NonNullable<InlineImage['placement']>,
	): InlineImage => ({
		relId: 'image' + i,
		partName: 'word/media/image' + i + '.png',
		contentType: 'image/png',
		widthPx,
		heightPx,
		anchored: true,
		placement,
	});
	const paragraph: Paragraph = {
		type: 'paragraph',
		id: 'header-anchor',
		align: 'right',
		runs: [
			{
				text: '',
				image: image(1, 286.67, 18, {
					relativeFrom: 'margin',
					relativeFromV: 'topMargin',
					alignV: 'bottom',
					wrap: 'topAndBottom',
					offsetXPx: -1.6,
					...(allowOverlap === false ? { allowOverlap } : {}),
				}),
			},
			{
				text: '',
				image: image(2, 304, 47.87, {
					relativeFrom: 'column',
					relativeFromV: 'paragraph',
					offsetYPx: rectangleOffset,
					wrap: 'square',
					wrapText: 'bothSides',
					offsetXPx: -13.07,
					wrapSidesPx: { left: 12, right: 12 },
				}),
			},
			{ text: 'Right-aligned text' },
		],
	};
	section.headers = { default: { blocks: [paragraph] } };
	section.headerDistanceTwips = twips(720);
	const { pages } = layoutDocumentModel(model, measure);
	const header = createPageStories(model, pages, measure)(0)[0]!;
	const block = header.blocks.find((b) => b.kind === 'paragraph')!;
	const fragment = block.lines[0]!.fragments.filter(({ text }) => !!text.trim()).at(-1)!;
	return { right: fragment.xPx + fragment.widthPx, floats: header.floats, width: header.widthPx };
}

it('wraps a header around the drawn rectangle, not a synthetic overlap', async () => {
	const normal = await story(undefined);
	const prevented = await story(false);
	expect(prevented.floats[1]!.xPx).toBeCloseTo(normal.floats[1]!.xPx);
	expect(prevented.floats[1]!.yPx + prevented.floats[1]!.heightPx).toBeLessThan(
		prevented.floats[0]!.yPx,
	);
	expect(normal.right).toBeCloseTo(normal.width);
	expect(prevented.right).toBeCloseTo(normal.right);
});

it('still moves the later drawing when the header drawings really overlap', async () => {
	const normal = await story(undefined, 19);
	const prevented = await story(false, 19);
	expect(prevented.floats[1]!.xPx).toBeGreaterThan(normal.floats[1]!.xPx);
});
