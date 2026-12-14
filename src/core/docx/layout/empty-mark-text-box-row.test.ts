import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { createEstimatedMeasurer } from '../pdf-export/font-measurer';
import { textBoxLayoutFixture, type FixtureBox } from '../test-support/text-box-layout-fixture';
import { layoutDocumentModel } from './index';

// A row of three square-wrapped text boxes over a run of empty paragraph marks, as in a pathway
// diagram drawn with text boxes. On a Letter page with 1 inch margins the column spans 1 to 7.5
// inches; the boxes leave strips under the mark minimum between them and before the first.
const box = (id: number, x: number, width: number): FixtureBox => ({
	id,
	name: `Box ${id}`,
	x,
	y: 1.1,
	width,
	height: 0.8,
	content: `<w:p><w:r><w:t>Box ${id}</w:t></w:r></w:p>`,
});
const EMPTY = '<w:p/>';

async function afterTop(lastBoxWidth: number) {
	const boxes = [box(1, 1.3, 1.5), box(2, 3, 1.5), box(3, 4.7, lastBoxWidth)];
	const zip = await JSZip.loadAsync(await textBoxLayoutFixture(boxes));
	const doc = await zip.file('word/document.xml')!.async('string');
	zip.file(
		'word/document.xml',
		doc
			.replaceAll('<wp:wrapNone/>', '<wp:wrapSquare wrapText="bothSides"/>')
			.replace(
				'<w:r><w:t>Text box layout: each box is placed on the page in front of the text.</w:t></w:r></w:p>',
				`</w:p>${EMPTY.repeat(3)}<w:p><w:r><w:t>After</w:t></w:r></w:p>`,
			),
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const page = layoutDocumentModel(model, createEstimatedMeasurer()).pages[0]!;
	// The paragraph after the marks: Word sets its text around the boxes, the marks stay put.
	const after = page.columns[0]!.blocks.at(-1)!;
	const boxBottomPx = Math.max(...page.floats!.map((float) => float.yPx + float.heightPx));
	return { afterPx: page.marginTopPx + after.yPx, boxBottomPx };
}

describe('empty paragraph marks beside a row of square text boxes', () => {
	it('stay on their lines while a strip past the last box can hold a mark', async () => {
		// The last box ends 1.3 inches inside the right margin (with its 0.125 inch distR).
		const { afterPx, boxBottomPx } = await afterTop(1.5);
		expect(afterPx).toBeLessThan(boxBottomPx);
	});

	it('move below the boxes when no strip of the column can hold a mark (#809)', async () => {
		// The last box now runs to the right margin, so no strip is wide enough anywhere.
		const { afterPx, boxBottomPx } = await afterTop(2.8);
		expect(afterPx).toBeGreaterThanOrEqual(boxBottomPx);
	});
});
