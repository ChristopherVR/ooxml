import { describe, expect, it } from 'vitest';

import { inlinePictureTarget } from './inline-picture-target';

describe('inlinePictureTarget', () => {
	it('keeps a picture that its relationship carries', () => {
		expect(inlinePictureTarget('data:image/png;base64,AAAA')).toBe('data:image/png;base64,AAAA');
	});

	it('leaves out inline data of another type and any other target', () => {
		for (const target of ['data:text/html,<p>', 'data:,x', 'data:x"y', 'media/image1.png', '']) {
			expect(inlinePictureTarget(target), target).toBeUndefined();
		}
	});
});
