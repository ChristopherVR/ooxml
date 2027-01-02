import type { ImagePptxElement } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';
import { cameoView } from './cameo-view';

const picture: ImagePptxElement = {
	...{ type: 'image', id: 'cam', x: 0, y: 0, width: 10, height: 10 },
};
const t = (key: string) => key;

it('shows the camera on a live slide and its last picture on a still of it', () => {
	const cameo = { ...picture, liveFeed: true };
	expect(cameoView(cameo, true, t)).toMatchObject({
		tag: 'pptx-ui-cameo-preview',
		attributes: { 'cameo-id': 'cam', 'choice-label': 'pptx.cameo.camera' },
	});
	expect(cameoView(cameo, false, t)).toEqual({
		tag: 'pptx-ui-cameo-still',
		attributes: { 'cameo-id': 'cam' },
	});
	expect(cameoView(picture, true, t)).toBeUndefined();
});
