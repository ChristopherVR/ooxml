// @vitest-environment jsdom
import type { PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { planFormatFanOut } from './format-fan-out';
import {
	inspectorFieldPatch,
	inspectorTogglePatch,
	resolveInspectorSections,
} from './inspector-field-model';
import type { InspectorSectionDescriptor } from './inspector-field-model';
import { selectionTarget, textStyleTarget } from './mixed-target';
import { isControlMixed, mixedControlAttributes, showMixedControl } from './mixed-control';
import { PICTURE_DUOTONE_SECTION, PICTURE_RECOLOR_SECTION } from './picture-effect-fields';
import { TEXT_EFFECT_SECTIONS } from './text-effect-fields';

const element = (id: string, extra: object, type = 'shape') =>
	({ id, type, x: 0, y: 0, width: 1, height: 1, ...extra }) as PptxElement;

describe('controls a binding draws itself', () => {
	it('compares the elements that have what the control shows', () => {
		const a = element('a', { shapeStyle: { strokeColor: '#FF0000' } });
		const same = element('b', { shapeStyle: { strokeColor: '#ff0000' } });
		const other = element('c', { shapeStyle: { strokeColor: '#00ff00' } });
		const media = element('m', {}, 'media');
		expect(isControlMixed([a], 'strokeColor')).toBe(false);
		expect(isControlMixed([a, same, media], 'strokeColor')).toBe(false);
		expect(isControlMixed([a, same, other], 'strokeColor')).toBe(true);
	});

	it('has no common fill colour for a solid and a gradient fill', () => {
		const solid = element('a', { shapeStyle: { fillMode: 'solid', fillColor: '#ff0000' } });
		const gradient = element('b', { shapeStyle: { fillMode: 'gradient', fillColor: '#ff0000' } });
		expect(isControlMixed([solid, gradient], 'fillColor')).toBe(true);
	});

	it('says so on the control, and takes it back', () => {
		expect(mixedControlAttributes(false, 'color', 'Mixed')).toEqual({});
		const input = document.createElement('input');
		input.type = 'range';
		showMixedControl(input, true, 'Mixed');
		expect(input.dataset.mixed).toBe('');
		expect(input.getAttribute('aria-valuetext')).toBe('Mixed');
		showMixedControl(input, false, 'Mixed');
		expect(input.getAttributeNames()).toEqual(['type']);
	});

	it('says in words what an empty number box or drop-down does not', () => {
		const said = { 'data-mixed': '', title: 'Mixed', 'aria-description': 'Mixed' };
		expect(mixedControlAttributes(true, 'number', 'Mixed')).toEqual(said);
		expect(mixedControlAttributes(true, 'select', 'Mixed')).toEqual(said);
		const select = document.createElement('pptx-ui-select');
		showMixedControl(select, true, 'Mixed');
		expect(select.getAttribute('aria-description')).toBe('Mixed');
	});
});

describe('checkboxes of a mixed selection', () => {
	const glow = { textGlowColor: '#ffff00', textGlowRadius: 6 };

	it('marks a section whose switch the selection disagrees on', () => {
		const selection = [element('a', { textStyle: glow }), element('b', { textStyle: {} })];
		const target = selectionTarget(glow, selection, textStyleTarget);
		const views = resolveInspectorSections(TEXT_EFFECT_SECTIONS, target);
		expect(views.map(({ id, on, mixed }) => [id, on, mixed])).toEqual([
			['shadow', false, false],
			['glow', true, true],
			['reflection', false, false],
		]);
	});

	it('switches the others on when the first element is on already', () => {
		const duotone = { color1: '#000000', color2: '#ffffff' };
		const on = element('a', { imageEffects: { brightness: 10, duotone } }, 'picture');
		const off = element('b', { imageEffects: { brightness: 40 } }, 'picture');
		const patch = inspectorTogglePatch([PICTURE_DUOTONE_SECTION], 'pictureDuotone', on, true)!;
		const [entry] = planFormatFanOut(on, patch, [on, off]);
		expect(entry).toMatchObject({ id: 'b', patch: { imageEffects: { brightness: 40 } } });
		expect(
			(entry!.patch as { imageEffects: { duotone?: unknown } }).imageEffects.duotone,
		).toBeDefined();
	});

	it('gives a field the value the first element has to the others', () => {
		const effects = (clrTo: string) => ({
			imageEffects: { clrChange: { clrFrom: '#ffffff', clrTo, clrToTransparent: false } },
		});
		const a = element('a', effects('#112233'), 'picture');
		const b = element('b', effects('#445566'), 'picture');
		const sections = [PICTURE_RECOLOR_SECTION] as InspectorSectionDescriptor<
			PptxElement,
			Partial<PptxElement>
		>[];
		const patch = inspectorFieldPatch(sections, 'pictureRecolor', 'clrTo', a, '#112233')!;
		expect(planFormatFanOut(a, patch, [a, b])).toMatchObject([
			{ id: 'b', patch: { imageEffects: { clrChange: { clrTo: '#112233' } } } },
		]);
	});
});
