import type { TextSegment } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { remapTextToSegments } from './remap-text';

const format = { align: 'right', paragraphMarginLeft: 24, paragraphSpacingAfter: 9 } as const;
const source = (): TextSegment[] => [
	{ text: 'One', style: {}, paragraphLevel: 1, paragraphProperties: { ...format } },
	{ text: '\n', style: {}, isParagraphBreak: true },
	{ text: 'Two', style: {}, paragraphProperties: { paragraphSpacingAfter: 3 } },
];
/** The first segment of each paragraph of `text`. */
const heads = (text: string, segments = source()) =>
	remapTextToSegments(text, segments, {}).filter(
		(segment, index, all) =>
			!segment.isParagraphBreak && (!index || all[index - 1]!.isParagraphBreak),
	);

describe('a paragraph started with Enter', () => {
	it('carries on the level and format of the one above it', () => {
		const [one, added, two] = heads('One\nAdded\nTwo');
		expect(one).toMatchObject({ paragraphLevel: 1, paragraphProperties: format });
		expect(added).toMatchObject({ paragraphLevel: 1, paragraphProperties: format });
		expect(two!.paragraphProperties).toEqual({ paragraphSpacingAfter: 3 });
		expect(two!.paragraphLevel).toBeUndefined();
	});

	it('takes the format of the first paragraph when opened above it', () => {
		const [added, one] = heads('Added\nOne\nTwo');
		expect(added).toMatchObject({ paragraphLevel: 1, paragraphProperties: format });
		expect(one).toMatchObject({ text: 'One', paragraphProperties: format });
	});

	it('takes it from the paragraph, not from a line after a soft break', () => {
		const segments = source();
		segments.splice(
			1,
			0,
			{ text: '\n', style: {}, isLineBreak: true },
			{ text: 'more', style: {} },
		);
		const added = remapTextToSegments('One\nmore\nAdded\nTwo', segments, {}).find(
			(segment) => segment.text === 'Added',
		);
		expect(added).toMatchObject({ paragraphLevel: 1, paragraphProperties: format });
	});

	it('leaves plain paragraphs plain', () => {
		const [, added] = heads('One\nAdded', [{ text: 'One', style: {} }]);
		expect(added!.paragraphProperties).toBeUndefined();
		expect(added!.paragraphLevel).toBeUndefined();
	});
});
