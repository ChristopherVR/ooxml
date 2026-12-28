import { describe, expect, it } from 'vitest';
import type { VisioShape } from '../model';
import { svgPicture } from '../picture-test-fixtures';
import { demoDocument } from './demo-document';
import { assertViewableDocument } from './scene-validation';

/** A drawing of one page with `count` copies of a plain shape. */
function drawing(count: number, patch: (index: number) => Partial<VisioShape> = () => ({})) {
	const model = structuredClone(demoDocument);
	const page = model.pages[0]!;
	const { image: _image, ...plain } = page.shapes[0]!;
	page.shapes = Array.from({ length: count }, (_, index) => ({
		...plain,
		id: String(index + 1),
		children: [],
		...patch(index),
	}));
	model.pages = [page];
	return model;
}

describe('limits of large drawings', () => {
	it('counts an SVG picture in every place, and a shared bitmap once', () => {
		const padded = svgPicture(`<!--${' '.repeat(200 * 1024)}--><rect width="2" height="1"/>`);
		const size = { pixelWidth: 2, pixelHeight: 1 };
		const svg = { bytes: padded, mimeType: 'image/svg+xml' as const, ...size };
		expect(() => assertViewableDocument(drawing(300, () => ({ image: svg })))).not.toThrow();
		expect(() => assertViewableDocument(drawing(340, () => ({ image: svg })))).toThrow(
			'safe image limits',
		);
		const bitmap = { ...svg, mimeType: 'image/png' as const };
		// The limit is passed; the check of the bytes behind it finds that this is no PNG.
		expect(() => assertViewableDocument(drawing(340, () => ({ image: bitmap })))).toThrow(
			'do not match',
		);
	});
});
