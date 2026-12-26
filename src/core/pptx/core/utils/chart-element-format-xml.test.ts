import { describe, expect, it } from 'vitest';

import type { XmlObject } from '../types';
import { shadowPlacement } from './chart-element-format-effects-xml';
import { readChartElementFormatFromSpPr } from './chart-element-format-read-xml';
import { applyChartElementFormatToSpPr } from './chart-element-format-xml';

const local = (key: string) => key.replace(/^.*:/u, '');

describe('applyChartElementFormatToSpPr', () => {
	it('adds transparency to an authored theme colour without replacing it', () => {
		const spPr: XmlObject = { 'a:solidFill': { 'a:schemeClr': { '@_val': 'accent2' } } };
		const out = applyChartElementFormatToSpPr(
			spPr,
			{ fill: { kind: 'solid', transparency: 40 } },
			local,
		);
		expect(out).toEqual({
			'a:solidFill': { 'a:schemeClr': { '@_val': 'accent2', 'a:alpha': { '@_val': '60000' } } },
		});
		expect(spPr['a:solidFill']).toEqual({ 'a:schemeClr': { '@_val': 'accent2' } });
	});

	it('puts the fill before the line and keeps passthrough children in order', () => {
		const spPr: XmlObject = { 'a:ln': { '@_w': '9525' }, 'a:scene3d': {}, 'a:extLst': {} };
		const out = applyChartElementFormatToSpPr(spPr, { fill: { kind: 'none' } }, local)!;
		expect(Object.keys(out)).toEqual(['a:noFill', 'a:ln', 'a:scene3d', 'a:extLst']);
	});

	it('removes the fill for Automatic and the whole node when nothing is left', () => {
		const spPr: XmlObject = { 'a:solidFill': { 'a:srgbClr': { '@_val': 'FF0000' } } };
		expect(
			applyChartElementFormatToSpPr(spPr, { fill: { kind: 'automatic' } }, local),
		).toBeUndefined();
	});

	it('replaces the join and writes arrows in CT_LineProperties order', () => {
		const spPr: XmlObject = {
			'a:ln': {
				'a:miter': { '@_lim': '800000' },
				'a:solidFill': { 'a:srgbClr': { '@_val': '000000' } },
			},
		};
		const out = applyChartElementFormatToSpPr(
			spPr,
			{ line: { kind: 'solid', join: 'bevel', beginArrow: 'oval', dash: 'sysDot' } },
			local,
		)!;
		const ln = out['a:ln'] as XmlObject;
		expect(Object.keys(ln).filter((k) => !k.startsWith('@_'))).toEqual([
			'a:solidFill',
			'a:prstDash',
			'a:bevel',
			'a:headEnd',
		]);
	});

	it('removes a single effect with null and drops an emptied effect list', () => {
		const spPr: XmlObject = {
			'a:effectLst': { 'a:glow': { '@_rad': '1' }, 'a:softEdge': { '@_rad': '2' } },
		};
		const out = applyChartElementFormatToSpPr(spPr, { effects: { glow: null } }, local)!;
		expect(out['a:effectLst']).toEqual({ 'a:softEdge': { '@_rad': '2' } });
		expect(
			applyChartElementFormatToSpPr(out, { effects: { softEdge: null } }, local),
		).toBeUndefined();
	});

	it('Reset drops the authored node before applying later edits', () => {
		const spPr: XmlObject = { 'a:solidFill': {}, 'a:effectLst': { 'a:glow': {} } };
		expect(applyChartElementFormatToSpPr(spPr, { reset: true }, local)).toBeUndefined();
		expect(
			applyChartElementFormatToSpPr(spPr, { reset: true, line: { kind: 'none' } }, local),
		).toEqual({ 'a:ln': { 'a:noFill': {} } });
	});

	it('notes the effects the panes do not offer and never writes the note', () => {
		const spPr: XmlObject = { 'a:effectLst': { 'a:innerShdw': { '@_dist': '12700' } } };
		const format = readChartElementFormatFromSpPr(spPr, local, () => undefined);
		expect(format).toEqual({ moreEffects: true });
		expect(applyChartElementFormatToSpPr(spPr, format!, local)).toEqual(spPr);
		expect(
			readChartElementFormatFromSpPr({ 'a:effectLst': {} }, local, () => undefined),
		).toBeUndefined();
	});

	it('writes no number that XML cannot hold for a hostile angle', () => {
		const shadow = { '@_dir': '1e999', '@_sx': 'NaN', 'a:srgbClr': { '@_val': 'FF0000' } };
		const spPr: XmlObject = { 'a:effectLst': { 'a:outerShdw': shadow } };
		const format = readChartElementFormatFromSpPr(spPr, local, () => '#FF0000')!;
		expect(format.effects?.shadow).toEqual({
			color: '#FF0000',
			blur: 0,
			distance: 0,
			angle: 0,
		});
		const saved = applyChartElementFormatToSpPr(spPr, format, local);
		expect(JSON.stringify(saved)).not.toMatch(/NaN|Infinity|null/u);
	});

	it('keeps the place of a scaled or skewed shadow', () => {
		const shadow = {
			color: '#000000',
			transparency: 60,
			blur: 4,
			distance: 0,
			angle: 0,
			scaleY: 23000,
			skewX: -1200000,
			alignment: 'bl',
		};
		const out = applyChartElementFormatToSpPr({}, { effects: { shadow } }, local)!;
		const outer = (out['a:effectLst'] as XmlObject)['a:outerShdw'] as XmlObject;
		expect(outer).toMatchObject({ '@_sy': '23000', '@_kx': '-1200000', '@_algn': 'bl' });
		expect(outer).not.toHaveProperty('@_sx');
		expect(shadowPlacement({ scaleX: 100000, scaleY: 23000, skewX: -1200000 }, 'bl')).toEqual({
			scaleY: 23000,
			skewX: -1200000,
			alignment: 'bl',
		});
		expect(shadowPlacement({ scaleX: 100000, skewY: 0, scaleY: Number.NaN }, 'bl')).toEqual({});
	});
});
