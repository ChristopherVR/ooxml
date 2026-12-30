import type { PptxElement, PptxSlide } from '../../index';
import { cloneSlide } from '../../core/utils/clone-utils';
import { removedTemplateShapes } from '../../core/utils/slide-part-mark';
import { describe, expect, it } from 'vitest';

import {
	buildSaveSlides,
	findTemplateElement,
	isElementIdInteractive,
	partitionTemplateElements,
	restoreTemplateHistory,
	setTemplateElements,
	slideWithTemplateElements,
	visibleTemplateElements,
} from './template-editing';

const element = (id: string): PptxElement =>
	({ id, type: 'shape', x: 0, y: 0, width: 10, height: 10 }) as PptxElement;
const slide = (elements: PptxElement[]): PptxSlide => ({ id: 'slide-1', elements }) as PptxSlide;

describe('template editing helpers', () => {
	it('partitions inherited elements and merges edited values for save', () => {
		const input = [slide([element('master-bg'), element('layout-title'), element('shape-1')])];
		const partition = partitionTemplateElements(input);
		expect(partition.slides[0].elements.map(({ id }) => id)).toStrictEqual(['shape-1']);
		expect(partition.templateElementsBySlideId['slide-1'].map(({ id }) => id)).toStrictEqual([
			'master-bg',
			'layout-title',
		]);

		partition.templateElementsBySlideId['slide-1'][1] = {
			...partition.templateElementsBySlideId['slide-1'][1],
			x: 42,
		};
		const saved = buildSaveSlides(partition.slides, partition.templateElementsBySlideId);
		expect(saved[0].elements.map(({ id }) => id)).toStrictEqual([
			'master-bg',
			'layout-title',
			'shape-1',
		]);
		expect(saved[0].elements[1].x).toBe(42);
	});

	it('preserves slide identity when no template elements exist', () => {
		const original = slide([element('shape-1')]);
		const partition = partitionTemplateElements([original]);
		expect(partition.slides[0]).toBe(original);
		expect(buildSaveSlides(partition.slides, {})[0]).toBe(original);
	});

	it('gives the slide as it is painted, template elements behind its own', () => {
		const original = slide([element('shape-1')]);
		const painted = slideWithTemplateElements(original, [element('master-bg')]);
		expect(painted.elements.map(({ id }) => id)).toStrictEqual(['master-bg', 'shape-1']);
		expect(slideWithTemplateElements(original, undefined)).toBe(original);
		const hidden = { ...original, showMasterShapes: false };
		expect(slideWithTemplateElements(hidden, [element('master-bg')])).toBe(hidden);
	});

	it('supports immutable lookup updates and interaction gating', () => {
		const original = { 'slide-1': [element('layout-title')] };
		const updated = setTemplateElements(original, 'slide-1', [element('master-bg')]);
		expect(updated).not.toBe(original);
		expect(findTemplateElement(updated, 'slide-1', 'master-bg')?.id).toBe('master-bg');
		expect(isElementIdInteractive('layout-title', false)).toBeFalsy();
		expect(isElementIdInteractive('layout-title', true)).toBeTruthy();
		expect(isElementIdInteractive('shape-1', false)).toBeTruthy();
	});

	it('visibleTemplateElements hides the template layer only when showMasterShapes is explicitly false', () => {
		const template = [element('master-bg')];
		expect(visibleTemplateElements({ showMasterShapes: false }, template)).toStrictEqual([]);
		expect(visibleTemplateElements({ showMasterShapes: true }, template)).toBe(template);
		expect(visibleTemplateElements({ showMasterShapes: undefined }, template)).toBe(template);
		expect(visibleTemplateElements(undefined, template)).toBe(template);
	});
});

describe('template history during save', () => {
	const snapshot = (...ids: string[]) => partitionTemplateElements([slide(ids.map(element))]);

	it('carries two unsaved undo steps through a viewer clone and clears the restored id on redo', () => {
		const both = snapshot('layout-a', 'layout-b');
		const one = snapshot('layout-a');
		const empty = snapshot();
		const first = restoreTemplateHistory(both, one);
		const restored = restoreTemplateHistory(
			{ ...first, slides: first.slides.map(cloneSlide) },
			empty,
		);
		const marked = restored.slides[0]!;
		expect(removedTemplateShapes(marked)).toEqual(['layout-b', 'layout-a']);
		expect(removedTemplateShapes(restoreTemplateHistory(restored, one).slides[0]!)).toEqual([
			'layout-b',
		]);
		expect(removedTemplateShapes(empty.slides[0]!)).toBeUndefined();
		expect(JSON.stringify(marked)).not.toContain('layout-a');
	});

	it('never treats switching layouts or removing a slide as a deletion from the old layout', () => {
		const state = snapshot('layout-a');
		const other = snapshot();
		other.slides[0]!.layoutPath = 'ppt/slideLayouts/slideLayout2.xml';
		expect(restoreTemplateHistory(state, other)).toBe(other);
		other.slides = [];
		expect(restoreTemplateHistory(state, other)).toBe(other);
	});
});
