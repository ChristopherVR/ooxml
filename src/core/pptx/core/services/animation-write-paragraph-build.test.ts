import { describe, expect, it } from 'vitest';

import type { PptxElementAnimation, XmlObject } from '../types';
import { indexEffectNodes } from './animation-timing-tree';
import { paragraphBuildRanges, paragraphRangeOf } from './animation-write-paragraph-build';
import { PptxAnimationWriteService } from './PptxAnimationWriteService';
import { ensureArray } from './native-animation-helpers';

const seg = (text: string, paragraphLevel?: number) => ({ text, paragraphLevel });
const BREAK = { text: '\n' };

const ranges = new Map([
	[
		'7',
		[
			{ start: 0, end: 0 },
			{ start: 1, end: 1 },
			{ start: 2, end: 3 },
		],
	],
]);

const fade = (overrides: Partial<PptxElementAnimation> = {}): PptxElementAnimation => ({
	elementId: '7',
	entrance: 'fadeIn',
	durationMs: 500,
	trigger: 'onClick',
	sequence: 'byParagraph',
	...overrides,
});

function steps(timing: XmlObject | undefined) {
	return indexEffectNodes(timing ?? {}).map((ref) => ({
		spid: ref.spid,
		presetClass: ref.presetClass,
		nodeType: ref.cTn['@_nodeType'],
		grpId: ref.cTn['@_grpId'],
		dur: ref.cTn['@_dur'],
		range: paragraphRangeOf(ref.cTn),
	}));
}

function clickGroupCount(timing: XmlObject | undefined): number {
	const root = ((timing ?? {})['p:tnLst'] as XmlObject)['p:par'] as XmlObject;
	const mainSeq = ((root['p:cTn'] as XmlObject)['p:childTnLst'] as XmlObject)['p:seq'] as XmlObject;
	return ensureArray(
		((mainSeq['p:cTn'] as XmlObject)['p:childTnLst'] as XmlObject | undefined)?.['p:par'],
	).length;
}

describe('paragraphBuildRanges', () => {
	it('starts a step at each non-empty first-level paragraph', () => {
		expect(
			paragraphBuildRanges([
				seg('One'),
				BREAK,
				seg(''),
				BREAK,
				seg('Two'),
				BREAK,
				seg('Two detail', 1),
				BREAK,
				seg('Three'),
			]),
		).toStrictEqual([
			{ start: 0, end: 0 },
			{ start: 2, end: 3 },
			{ start: 4, end: 4 },
		]);
	});

	it('keeps a soft line break inside its paragraph', () => {
		expect(
			paragraphBuildRanges([seg('One'), { text: '\n', isLineBreak: true }, seg('still one')]),
		).toStrictEqual([{ start: 0, end: 0 }]);
	});
});

describe('by-paragraph build on a new timing tree', () => {
	it('writes one effect per paragraph step, each waiting for its own click', () => {
		const timing = new PptxAnimationWriteService().buildTimingXml([fade()], undefined, ranges);
		expect(steps(timing)).toStrictEqual([
			{
				spid: '7',
				presetClass: 'entr',
				nodeType: 'clickEffect',
				grpId: '0',
				dur: '500',
				range: { start: 0, end: 0 },
			},
			{
				spid: '7',
				presetClass: 'entr',
				nodeType: 'clickEffect',
				grpId: '0',
				dur: '500',
				range: { start: 1, end: 1 },
			},
			{
				spid: '7',
				presetClass: 'entr',
				nodeType: 'clickEffect',
				grpId: '0',
				dur: '500',
				range: { start: 2, end: 3 },
			},
		]);
		expect(clickGroupCount(timing)).toBe(3);
		expect(((timing ?? {})['p:bldLst'] as XmlObject)['p:bldP']).toMatchObject({
			'@_spid': '7',
			'@_grpId': '0',
			'@_build': 'p',
		});
	});

	it('runs the steps of an After Previous build in one group', () => {
		const timing = new PptxAnimationWriteService().buildTimingXml(
			[fade({ trigger: 'afterPrevious' })],
			undefined,
			ranges,
		);
		expect(steps(timing).map((step) => step.nodeType)).toStrictEqual([
			'afterEffect',
			'afterEffect',
			'afterEffect',
		]);
		expect(clickGroupCount(timing)).toBe(1);
	});

	it('gives every time node its own id', () => {
		const timing = new PptxAnimationWriteService().buildTimingXml([fade()], undefined, ranges);
		const ids = JSON.stringify(timing).match(/"@_id":"\d+"/g) ?? [];
		expect(new Set(ids).size).toBe(ids.length);
	});

	it('splits a build that waits for a click on another shape', () => {
		const timing = new PptxAnimationWriteService().buildTimingXml(
			[fade({ trigger: 'onShapeClick', triggerShapeId: '9' })],
			undefined,
			ranges,
		);
		expect(steps(timing).map((step) => step.range)).toStrictEqual([
			{ start: 0, end: 0 },
			{ start: 1, end: 1 },
			{ start: 2, end: 3 },
		]);
	});

	it('keeps a one-paragraph shape as one whole-shape effect', () => {
		const timing = new PptxAnimationWriteService().buildTimingXml(
			[fade()],
			undefined,
			new Map([['7', [{ start: 0, end: 0 }]]]),
		);
		expect(steps(timing)).toHaveLength(1);
		expect(steps(timing)[0]!.range).toBeUndefined();
	});
});

describe('by-paragraph build on an existing timing tree', () => {
	const service = new PptxAnimationWriteService();
	const whole = service.buildTimingXml([fade({ sequence: 'asOne' })], undefined)!;

	it('replaces a whole-shape effect with one effect per step', () => {
		const timing = service.buildTimingXml([fade()], whole, ranges);
		expect(steps(timing).map((step) => step.range)).toStrictEqual([
			{ start: 0, end: 0 },
			{ start: 1, end: 1 },
			{ start: 2, end: 3 },
		]);
		expect(clickGroupCount(timing)).toBe(3);
	});

	it('retimes every step and keeps each one on its paragraphs', () => {
		const byParagraph = service.buildTimingXml([fade()], whole, ranges)!;
		const timing = service.buildTimingXml([fade({ durationMs: 900 })], byParagraph, ranges);
		expect(steps(timing).map((step) => [step.dur, step.range])).toStrictEqual([
			['900', { start: 0, end: 0 }],
			['900', { start: 1, end: 1 }],
			['900', { start: 2, end: 3 }],
		]);
	});

	it('rebuilds the steps when the paragraphs change', () => {
		const byParagraph = service.buildTimingXml([fade()], whole, ranges)!;
		const timing = service.buildTimingXml(
			[fade()],
			byParagraph,
			new Map([
				[
					'7',
					[
						{ start: 0, end: 0 },
						{ start: 1, end: 1 },
					],
				],
			]),
		);
		expect(steps(timing).map((step) => step.range)).toStrictEqual([
			{ start: 0, end: 0 },
			{ start: 1, end: 1 },
		]);
	});

	it('goes back to one whole-shape effect', () => {
		const byParagraph = service.buildTimingXml([fade()], whole, ranges)!;
		const timing = service.buildTimingXml([fade({ sequence: 'asOne' })], byParagraph, ranges);
		expect(steps(timing)).toHaveLength(1);
		expect(steps(timing)[0]!.range).toBeUndefined();
		expect(timing?.['p:bldLst']).toBeUndefined();
	});

	it('deletes every step when the effect is removed', () => {
		const byParagraph = service.buildTimingXml([fade()], whole, ranges)!;
		expect(steps(service.buildTimingXml([], byParagraph, ranges))).toStrictEqual([]);
	});
});
