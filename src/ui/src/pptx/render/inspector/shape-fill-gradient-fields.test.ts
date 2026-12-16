import type { ShapeStyle } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { translationsEn } from '../../i18n/translations-en';
import { inspectorFieldPatch, resolveInspectorSections } from './inspector-field-model';
import { inspectorOptionLabel } from './inspector-option-label';
import { shapeFillOptionsSections } from './shape-fill-fields';
import {
	shapeGradientDirectionChange,
	shapeGradientDirectionOf,
	shapeGradientDirectionOptions,
	shapeGradientKindChange,
	shapeGradientKindOf,
	shapeGradientPresetChange,
	shapeGradientPresetOptions,
} from './shape-fill-gradient-fields';

const THEME = {
	accent1: '#4472c4',
	accent2: '#ed7d31',
	accent3: '#a5a5a5',
	accent4: '#ffc000',
	accent5: '#5b9bd5',
	accent6: '#70ad47',
};

const gradient: ShapeStyle = {
	fillMode: 'gradient',
	fillGradientStops: [
		{ color: '#ff0000', position: 0 },
		{ color: '#0000ff', position: 100 },
	],
};

const english = (key: string, params?: Record<string, string>): string =>
	(translationsEn[key] ?? key).replace(
		/\{\{(\w+)\}\}/gu,
		(_m, name: string) => params?.[name] ?? '',
	);

describe('preset gradients gallery', () => {
	it('offers the five kinds in each accent, named and previewed from the theme', () => {
		const options = shapeGradientPresetOptions(THEME);
		expect(options).toHaveLength(30);
		expect(inspectorOptionLabel(options[0]!, english)).toBe('Light Gradient - Accent 1');
		expect(inspectorOptionLabel(options[29]!, english)).toBe('Radial Gradient - Accent 6');
		expect(
			options.every(
				(option) =>
					option.previewBackground?.includes('gradient') ||
					option.previewBackground?.startsWith('url('),
			),
		).toBe(true);
	});

	it('is absent without a deck theme', () => {
		expect(shapeGradientPresetOptions(undefined)).toStrictEqual([]);
		const ids = resolveInspectorSections(shapeFillOptionsSections(), gradient)[0]!.fields.map(
			(f) => f.id,
		);
		expect(ids).not.toContain('fillGradientPreset');
		const themed = resolveInspectorSections(shapeFillOptionsSections(THEME), gradient)[0]!.fields;
		expect(themed.map((f) => f.id)).toContain('fillGradientPreset');
	});

	it('applies a preset as theme stops that keep following the theme', () => {
		const patch = shapeGradientPresetChange('light-accent2', THEME);
		expect(patch).toMatchObject({
			fillMode: 'gradient',
			fillGradientType: 'linear',
			fillGradientAngle: 90,
		});
		expect(patch.fillGradientStops?.map((stop) => stop.colorRef?.scheme)).toStrictEqual([
			'accent2',
			'accent2',
			'accent2',
			'accent2',
		]);
		expect(patch.fillGradientStops?.[0]?.colorRef).toStrictEqual({
			scheme: 'accent2',
			lumMod: 0.05,
			lumOff: 0.95,
		});
		const radial = shapeGradientPresetChange('topSpotlight-accent1', THEME);
		expect(radial).toMatchObject({
			fillGradientType: 'radial',
			fillGradientPathType: 'circle',
			fillGradientFillToRect: { l: 0.5, t: 0, r: 0.5, b: 1 },
		});
		expect(shapeGradientPresetChange('nope', THEME)).toStrictEqual({});
		expect(shapeGradientPresetChange('light-accent1', {})).toStrictEqual({});
	});

	it('is what the gallery field writes', () => {
		const patch = inspectorFieldPatch(
			shapeFillOptionsSections(THEME),
			'fillOptions',
			'fillGradientPreset',
			gradient,
			'medium-accent3',
		);
		expect(patch?.fillGradientStops?.[1]?.colorRef).toStrictEqual({ scheme: 'accent3' });
	});
});

describe('gradient type', () => {
	it('reads and writes the four kinds through the path type', () => {
		expect(shapeGradientKindOf(gradient)).toBe('linear');
		expect(shapeGradientKindOf({ ...gradient, fillGradientType: 'radial' })).toBe('radial');
		expect(
			shapeGradientKindOf({
				...gradient,
				fillGradientType: 'radial',
				fillGradientPathType: 'rect',
			}),
		).toBe('rectangular');
		expect(
			shapeGradientKindOf({
				...gradient,
				fillGradientType: 'radial',
				fillGradientPathType: 'shape',
			}),
		).toBe('path');
		expect(shapeGradientKindChange(gradient, 'path')).toStrictEqual({
			fillMode: 'gradient',
			fillGradientType: 'radial',
			fillGradientPathType: 'shape',
			fillGradientFillToRect: { l: 0.5, t: 0.5, r: 0.5, b: 0.5 },
		});
		expect(
			shapeGradientKindChange(
				{ ...gradient, fillGradientFocalPoint: { x: 0, y: 1 } },
				'rectangular',
			).fillGradientFillToRect,
		).toStrictEqual({ l: 0, t: 1, r: 1, b: 0 });
		expect(shapeGradientKindChange({ ...gradient, fillGradientAngle: 30 }, 'linear')).toStrictEqual(
			{
				fillMode: 'gradient',
				fillGradientType: 'linear',
				fillGradientAngle: 30,
			},
		);
	});
});

describe('direction gallery', () => {
	it('offers eight linear directions previewed with the current stops', () => {
		const options = shapeGradientDirectionOptions(gradient);
		expect(options.map((o) => o.value)).toStrictEqual([
			'angle:45',
			'angle:90',
			'angle:135',
			'angle:0',
			'angle:180',
			'angle:315',
			'angle:270',
			'angle:225',
		]);
		expect(options[1]?.previewBackground).toContain('linear-gradient');
		expect(shapeGradientDirectionOf(gradient)).toBe('angle:90');
		expect(shapeGradientDirectionOf({ ...gradient, fillGradientAngle: 33 })).toBe('');
		expect(shapeGradientDirectionChange('angle:315')).toStrictEqual({
			fillMode: 'gradient',
			fillGradientAngle: 315,
		});
	});

	it('offers the centre and corners for radial and rectangular gradients, none for a path', () => {
		const rect: ShapeStyle = {
			...gradient,
			fillGradientType: 'radial',
			fillGradientPathType: 'rect',
			fillGradientFillToRect: { l: 1, t: 0, r: 0, b: 1 },
		};
		expect(shapeGradientDirectionOptions(rect).map((o) => o.value)).toStrictEqual([
			'focus:center',
			'focus:top-left',
			'focus:top-right',
			'focus:bottom-left',
			'focus:bottom-right',
		]);
		expect(shapeGradientDirectionOf(rect)).toBe('focus:top-right');
		expect(shapeGradientDirectionChange('focus:bottom-left')).toStrictEqual({
			fillMode: 'gradient',
			fillGradientFillToRect: { l: 0, t: 1, r: 1, b: 0 },
			fillGradientFocalPoint: undefined,
			fillGradientTileRect: { l: -1, t: 0, r: 0, b: -1 },
		});
		expect(shapeGradientDirectionOptions({ ...rect, fillGradientPathType: 'shape' })).toStrictEqual(
			[],
		);
		expect(shapeGradientDirectionChange('focus:nowhere')).toStrictEqual({});
	});
});
