// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import type { TextBoxLayout } from 'ooxml-core/docx/layout';
import { leaderOriginPx } from 'ooxml-core/docx/ui';
import { textBoxLayer } from './print-text-box';

const layout = (rotation?: 90 | 270): TextBoxLayout =>
	({
		frame: { xPx: 4, yPx: 6, widthPx: 100, heightPx: 300 },
		blocks: [{ kind: 'paragraph' }],
		...(rotation ? { rotation } : {}),
	}) as unknown as TextBoxLayout;

/** The left edge the leaders of the box's paragraph are gridded from (px), as the renderer gets it. */
function leaderOrigin(box: TextBoxLayout) {
	let origin = Number.NaN;
	textBoxLayer(
		box,
		undefined,
		(_block, _width, originXPx) => {
			origin = originXPx;
			return document.createElement('div');
		},
		10,
		20,
	);
	return origin;
}

describe('the leader grid of a text box (#441)', () => {
	it('is the page x of the box for horizontal text', () => {
		expect(leaderOrigin(layout())).toBe(14);
	});

	it('is the page y of the box for text that runs down', () => {
		expect(leaderOrigin(layout(90))).toBe(26);
	});

	it('is measured from the line end, up the page, for text that runs up', () => {
		// Frame top 26 px on the page, the line 300 px long.
		expect(leaderOrigin(layout(270))).toBe(-326);
		expect(leaderOriginPx(270, 14, 26, 300)).toBe(-326);
	});
});
