// @vitest-environment happy-dom
import type { ImagePptxElement } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';

import type { ElementRenderContext } from '../types';
import { withReusableCameos } from './cameo-reuse';
import { renderImageElement } from './image';

const cameo: ImagePptxElement = {
	...{ type: 'image', id: 'camera', x: 0, y: 0, width: 100, height: 100, liveFeed: true },
};
const on = (slide: string, interactive = true) =>
	({
		...{ document, mediaDataUrls: new Map(), renderElement: () => null, t: (key: string) => key },
		...{ slide: { id: slide }, interactive },
	}) as unknown as ElementRenderContext;
const live = (root: ParentNode | null) => root?.querySelector('pptx-ui-cameo-preview') ?? null;

it('moves the live camera into the next drawing of the same slide', () => {
	const stage = document.createElement('div');
	stage.append(renderImageElement(cameo, 0, on('one'))!);
	const camera = live(stage);
	expect(camera?.getAttribute('cameo-id')).toBe('camera');
	const moved = { ...cameo, x: 5 };
	const next = withReusableCameos(stage, () => renderImageElement(moved, 0, on('one')));
	expect(live(next) === camera).toBe(true);
	// Another slide, even a copy with the same ids, and a still of the slide get their own.
	const copy = withReusableCameos(next!, () => renderImageElement(cameo, 0, on('two')));
	expect(live(copy) === camera).toBe(false);
	const still = withReusableCameos(next!, () => renderImageElement(cameo, 0, on('one', false)));
	expect(live(still) === null).toBe(true);
	expect(still?.querySelector('pptx-ui-cameo-still')?.getAttribute('cameo-id')).toBe('camera');
	expect(live(next) === camera).toBe(true);
	expect(live(renderImageElement(cameo, 0, on('one'))) === camera).toBe(false);
});
