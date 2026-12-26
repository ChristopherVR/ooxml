import { DIRECTION_VALUES, registerPptxWebControls } from 'ooxml-ui/pptx';
// @vitest-environment happy-dom
import {
	PptxAnimationWriteService,
	PptxNativeAnimationService,
	type PptxElement,
	type PptxElementAnimation,
	type PptxSlide,
} from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { AnimationPanel } from './AnimationPanel';

vi.mock(import('../../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => {
		root.unmount();
	});
	container.remove();
});

function renderWith(
	animation: Omit<PptxElementAnimation, 'elementId'>,
	animationTimelineAnchors?: PptxSlide['animationTimelineAnchors'],
): HTMLButtonElement[] {
	const element = { id: 'el1', type: 'shape', x: 0, y: 0, width: 10, height: 10 } as PptxElement;
	const slide = {
		id: 's1',
		rId: 'rId1',
		slideNumber: 1,
		elements: [element],
		animations: [{ elementId: 'el1', order: 0, ...animation }],
		animationTimelineAnchors,
	} as PptxSlide;
	act(() => {
		root.render(
			<AnimationPanel
				selectedElement={element}
				activeSlide={slide}
				canEdit
				onUpdateSlide={() => undefined}
			/>,
		);
	});
	return [
		...container.querySelectorAll<HTMLButtonElement>('button[title^="pptx.animation.direction."]'),
	];
}

describe('animationPanel direction picker', () => {
	it('mounts selectable effects in the imported click group', () => {
		renderWith({}, [{ order: 1, targetIds: ['el1'], presetClasses: ['entr'] }]);
		expect(
			container.querySelector('pptx-ui-animation-effect-rows[group-order="1"]'),
		).not.toBeNull();
	});

	it('offers the four Split variants and reflects a saved variant', () => {
		const buttons = renderWith({ entrance: 'splitIn', direction: 'horizontalOut' });
		expect(buttons).toHaveLength(4);
		expect(buttons.find((button) => button.className.includes('border-primary'))?.title).toBe(
			'pptx.animation.direction.horizontalOut',
		);
	});

	it("offers a Wipe's four edges and marks PowerPoint's default From Bottom active", () => {
		const buttons = renderWith({ entrance: 'wipeIn' });
		expect(buttons.map((button) => button.title)).toStrictEqual([
			'pptx.animation.direction.fromTop',
			'pptx.animation.direction.fromBottom',
			'pptx.animation.direction.fromLeft',
			'pptx.animation.direction.fromRight',
		]);
		const active = buttons.find((button) => button.className.includes('border-primary'));
		expect(active?.title).toBe('pptx.animation.direction.fromBottom');
	});

	it.each(['flyIn', 'crawlIn', 'flyOut', 'crawlOut'] as const)(
		'offers all eight directions, corners included, for %s',
		(preset) => {
			const key = preset.endsWith('In') ? 'entrance' : 'exit';
			const buttons = renderWith({ [key]: preset });
			expect(buttons.map((button) => button.title)).toStrictEqual(
				DIRECTION_VALUES.map((value) => `pptx.animation.direction.${value}`),
			);
		},
	);

	it('hides the picker for Float In, which PowerPoint saves with no direction', () => {
		expect(renderWith({ entrance: 'floatIn', direction: 'fromLeft' })).toHaveLength(0);
	});

	it('exposes behavior-attribute selects when a native effect row is selected', async () => {
		registerPptxWebControls();
		const rawTiming = new PptxAnimationWriteService().buildTimingXml(
			[{ elementId: 'el1', entrance: 'flyIn', durationMs: 500 }],
			undefined,
		)!;
		delete rawTiming['p:extLst'];
		const nativeAnimations = new PptxNativeAnimationService().parseNativeAnimations({
			'p:sld': { 'p:timing': rawTiming },
		})!;
		const element = { id: 'el1', type: 'shape', x: 0, y: 0, width: 10, height: 10 } as PptxElement;
		const slide = {
			id: 's1',
			rId: 'rId1',
			slideNumber: 1,
			elements: [element],
			animations: [],
			rawTiming,
			nativeAnimations,
			animationTimelineAnchors: [{ order: 0, targetIds: ['el1'], presetClasses: ['entr'] }],
		} as PptxSlide;
		const commit = vi.fn();
		const viewer = document.createElement('div');
		viewer.setAttribute('data-pptx-theme-root', '');
		const ribbon = document.createElement('pptx-ui-ribbon-animations');
		ribbon.state = {
			editable: true,
			hasSelection: true,
			paneOpen: true,
			editing: { slide, elementId: 'el1', commit },
		};
		viewer.append(ribbon, container);
		document.body.append(viewer);
		try {
			act(() => {
				root.render(
					<AnimationPanel
						selectedElement={element}
						activeSlide={slide}
						canEdit
						onUpdateSlide={() => undefined}
					/>,
				);
			});
			const rows = container.querySelector('pptx-ui-animation-effect-rows[group-order="0"]')!;
			await (rows as unknown as { updateComplete: Promise<boolean> }).updateComplete;
			rows.shadowRoot!.querySelector<HTMLButtonElement>('button[data-native-effect-id]')!.click();
			await (rows as unknown as { updateComplete: Promise<boolean> }).updateComplete;

			const selects = [
				...rows.shadowRoot!.querySelectorAll<HTMLSelectElement>(
					'pptx-ui-select[data-behavior-attr]',
				),
			];
			expect(selects.map((s) => s.dataset.behaviorAttr)).toStrictEqual([
				'additive',
				'accumulate',
				'xfrmType',
				'override',
				'calcMode',
			]);
			const accumulate = rows.shadowRoot!.querySelector<HTMLSelectElement>(
				'pptx-ui-select[data-behavior-attr="accumulate"]',
			)!;
			accumulate.value = 'always';
			accumulate.dispatchEvent(new Event('change'));
			expect(commit).toHaveBeenCalledOnce();
			expect(commit.mock.calls[0]?.[1]?.nativeAnimations?.[0]?.cBhvrAccumulate).toBe('always');
		} finally {
			viewer.remove();
		}
	});
});
