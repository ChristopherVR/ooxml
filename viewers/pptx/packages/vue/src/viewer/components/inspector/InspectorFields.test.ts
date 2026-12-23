// oxlint-disable react-hooks/rules-of-hooks
import { mount } from '@vue/test-utils';
import { SHAPE_EFFECT_SECTIONS, SHAPE_LINE_SECTIONS, shapeStyleTarget } from 'ooxml-ui/pptx';
import type { PptxElement, ShapeStyle } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

import { FormatSelectionKey } from '../../composables/format-selection-context';
import InspectorFields from './InspectorFields.vue';
import { setControlValue } from './test-control-value';

/**
 * The Vue generic field renderer draws the shared shape Effects descriptors:
 * one toggle per section, its fields only while on, and every change goes out
 * as the descriptor's `Partial<ShapeStyle>` patch.
 */
function mountFields(target: ShapeStyle | undefined) {
	return mount(InspectorFields, { props: { sections: SHAPE_EFFECT_SECTIONS, target } });
}

function lastPatch(wrapper: ReturnType<typeof mountFields>): Partial<ShapeStyle> {
	const events = wrapper.emitted('patch') as unknown[][] | undefined;
	expect(events).toBeTruthy();
	return events![events!.length - 1]![0] as Partial<ShapeStyle>;
}

describe('inspectorFields (effects)', () => {
	it('draws a toggle per effect section and no fields while every effect is off', () => {
		const wrapper = mountFields({});
		for (const id of [
			'fx-outer-shadow-toggle',
			'fx-inner-shadow-toggle',
			'fx-glow-toggle',
			'fx-soft-edge-toggle',
			'fx-reflection-toggle',
			'fx-blur-toggle',
			'fx-bevel-toggle',
		]) {
			expect(wrapper.find(`[data-testid="${id}"]`).exists()).toBeTruthy();
		}
		expect(wrapper.find('input').exists()).toBeFalsy();
	});

	it('emits the enable patch when a toggle is ticked', async () => {
		const wrapper = mountFields({});
		await setControlValue(wrapper.find('[data-testid="fx-soft-edge-toggle"]'), true);
		expect(lastPatch(wrapper)).toStrictEqual({ softEdgeRadius: 6 });
	});

	it("shows an enabled effect's fields and writes a clamped number", async () => {
		const wrapper = mountFields({ innerShadowColor: '#123456', innerShadowBlur: 2 });
		const blur = wrapper.find('[data-testid="fx-inner-shadow-blur"]');
		expect((blur.element as HTMLInputElement).value).toBe('2');
		await setControlValue(blur, '-4');
		expect(lastPatch(wrapper)).toMatchObject({ innerShadowBlur: 0 });
		await setControlValue(wrapper.find('[data-testid="fx-inner-shadow-opacity"]'), '20');
		expect(lastPatch(wrapper)).toMatchObject({ innerShadowOpacity: 0.2 });
	});

	it('writes a bevel type from its drop-down', async () => {
		const wrapper = mountFields({ shape3d: { bevelTopType: 'circle' } });
		await setControlValue(wrapper.find('[data-testid="fx-bevel-type"]'), 'slope');
		expect(lastPatch(wrapper).shape3d).toMatchObject({ bevelTopType: 'slope' });
	});
});

it('leaves a number the selection disagrees on empty, and unchanged when left so', async () => {
	const shape = (id: string, strokeWidth: number) =>
		({
			id,
			type: 'shape',
			x: 0,
			y: 0,
			width: 1,
			height: 1,
			shapeStyle: { strokeWidth, strokeDash: strokeWidth === 2 ? 'solid' : 'dash' },
		}) as PptxElement;
	const selection = [shape('a', 2), shape('b', 5)];
	const wrapper = mount(InspectorFields, {
		props: { sections: SHAPE_LINE_SECTIONS, target: { strokeWidth: 2 }, read: shapeStyleTarget },
		global: { provide: { [FormatSelectionKey as symbol]: () => selection } },
	});
	const width = wrapper.find('[data-testid="line-width"]');
	expect((width.element as HTMLInputElement).value).toBe('');
	expect(width.attributes('aria-description')).toBeTruthy();
	const dash = wrapper.find('[data-testid="line-dash"]');
	expect(dash.attributes('data-mixed')).toBe('');
	expect(dash.attributes('aria-description')).toBeTruthy();
	expect(wrapper.find('[data-testid="line-cap"]').attributes('data-mixed')).toBeUndefined();
	await width.trigger('change');
	expect(wrapper.emitted('patch')).toBeUndefined();
});
