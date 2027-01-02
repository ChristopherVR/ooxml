// @vitest-environment happy-dom
/**
 * A stage rebuild that throws (outside any one element, which the stage omits on its own) must
 * leave the last good canvas on screen, not an emptied stage host.
 */
import type { PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import type { Translator } from './i18n';
import { createDefaultRegistry } from './render';
import { createRenderController } from './render-controller';
import type { RenderControllerDeps } from './render-controller';
import { createInitialViewerState, createStore } from './state';
import type { ViewerChrome } from './ui';

const slide: PptxSlide = {
	id: 's1',
	rId: 'r1',
	slideNumber: 1,
	elements: [{ id: 'a', type: 'shape', x: 0, y: 0, width: 50, height: 50, shapeType: 'rect' }],
};

const translator: Translator = ((key: string) => key) as Translator;

function setup(slides: PptxSlide[], getTranslator: () => Translator = () => translator) {
	const store = createStore({ ...createInitialViewerState(), slides, zoom: 1 });
	const stageWrap = document.createElement('div');
	const chrome = {
		stageWrap,
		viewport: document.createElement('div'),
		setEmpty: () => {},
		presentationTouchControls: { update: () => {} },
		notes: { update: () => {} },
	} as unknown as ViewerChrome;
	const deps = {
		doc: document,
		store,
		registry: createDefaultRegistry(),
		getChrome: () => chrome,
		getTranslator,
	};
	// Every other dependency is a getter or callback this render does not need.
	const renderer = createRenderController(
		new Proxy(deps, {
			get: (target, key) => (key in target ? target[key as keyof typeof target] : () => undefined),
		}) as unknown as RenderControllerDeps,
	);
	return { renderer, stageWrap, store };
}

describe('vanilla stage rebuild', () => {
	it('keeps the previous stage when the rebuild throws', () => {
		let fail = false;
		const { renderer, stageWrap } = setup([slide], () => {
			if (fail) throw new Error('translator unavailable');
			return translator;
		});
		renderer.renderStage();
		const stage = stageWrap.querySelector('.pptxv-stage');
		expect(stage?.querySelector('[data-element-id="a"]')).not.toBeNull();
		fail = true;
		expect(() => renderer.renderStage()).toThrow('translator unavailable');
		expect(stageWrap.querySelector('.pptxv-stage')).toBe(stage);
	});

	it('keeps the live camera of a Cameo while it is moved, and not on another slide', () => {
		const withCameo = (id: string, x: number): PptxSlide => ({
			...slide,
			id,
			elements: [{ id: 'cam', type: 'image', x, y: 0, width: 50, height: 50, liveFeed: true }],
		});
		const { renderer, stageWrap, store } = setup([withCameo('s1', 0), withCameo('s2', 0)]);
		const camera = () => stageWrap.querySelector('pptx-ui-cameo-preview');
		renderer.renderStage();
		const first = camera();
		expect(first?.getAttribute('cameo-id')).toBe('cam');
		store.set({ slides: [withCameo('s1', 20), withCameo('s2', 0)] });
		renderer.renderStage();
		expect(camera() === first).toBeTruthy();
		store.set({ currentSlide: 1 });
		renderer.renderStage();
		expect(camera() === first).toBeFalsy();
	});
});
