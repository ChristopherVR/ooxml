import { describe, expect, it } from 'vitest';
import { isBlockedPicture } from './blocked-picture';
import { linkedContentView, restoreLinkedContent } from './options/linked-content';

const WEB = 'https://cdn.test/picture.png';

describe('isBlockedPicture', () => {
	const linked = { id: 'p', type: 'picture', imagePath: WEB, imageData: WEB };

	it('marks the view of a linked picture until the viewer allows it', () => {
		expect(isBlockedPicture(linkedContentView(linked, false))).toBe(true);
		expect(isBlockedPicture(linkedContentView(linked, true))).toBe(false);
		expect(isBlockedPicture(linked)).toBe(false);
	});

	it('survives a copy a surface makes, and never reaches what is saved', () => {
		const view = linkedContentView(linked, false);
		expect(isBlockedPicture({ ...view, x: 5 })).toBe(true);
		expect(JSON.parse(JSON.stringify(view))).toStrictEqual({ id: 'p', type: 'picture' });
		expect(isBlockedPicture(structuredClone(view))).toBe(false);
		expect(restoreLinkedContent(view)).toBe(linked);
	});

	it('marks a picture inside a group', () => {
		const view = linkedContentView({ type: 'group', children: [linked] }, false);
		expect(isBlockedPicture(view)).toBe(false);
		expect(isBlockedPicture(view.children[0]!)).toBe(true);
	});

	it('leaves a picture that still has an embedded source, and other linked content', () => {
		const fallback = { type: 'picture', svgData: WEB, imagePath: 'ppt/media/a.png' };
		expect(isBlockedPicture(linkedContentView(fallback, false))).toBe(false);
		const shape = { type: 'shape', shapeStyle: { fillImageUrl: WEB } };
		expect(isBlockedPicture(linkedContentView(shape, false))).toBe(false);
	});
});
