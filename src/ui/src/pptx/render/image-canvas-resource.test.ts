import { afterEach, expect, it, vi } from 'vitest';

import { applyColorChange } from './image-color-change';
import { applyDuotone } from './image-duotone-canvas';

afterEach(() => vi.unstubAllGlobals());

it.each([
	{ name: 'color change', apply: applyColorChange },
	{ name: 'duotone', apply: applyDuotone },
])('does not load a package part name for $name', async ({ apply }) => {
	const createImage = vi.fn();
	vi.stubGlobal('Image', createImage);

	await expect(apply('ppt/media/texture.png', '#00FF00', '#FF0000')).rejects.toThrow(
		'Unsupported image source',
	);
	expect(createImage).not.toHaveBeenCalled();
});
