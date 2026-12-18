import { describe, expect, it } from 'vitest';

import { must } from '../../test-support/access';
import type { PptxElementAnimation, XmlObject } from '../types';
import { findMainSequenceCTn, indexEffectNodes } from './animation-timing-tree';
import { writeOwnedEffectKeys } from './animation-timing-ownership';
import { simpleCondition } from './native-animation-click-timing';
import {
	editNativeEffectTiming,
	nativeAnimationStartAvailability,
	type NativeEffectTimingEdit,
} from './native-animation-edit';
import { ensureArray } from './native-animation-helpers';
import { PptxAnimationWriteService } from './PptxAnimationWriteService';
import { PptxNativeAnimationService } from './PptxNativeAnimationService';

const writer = new PptxAnimationWriteService();
const parser = new PptxNativeAnimationService();
const parse = (rawTiming: XmlObject) =>
	must(parser.parseNativeAnimations({ 'p:sld': { 'p:timing': rawTiming } }));

/** A main-sequence deck whose only click group is turned into a shape-click interactive sequence. */
function interactive(effects: PptxElementAnimation[]): XmlObject {
	const source = must(writer.buildTimingXml(effects, undefined));
	writeOwnedEffectKeys(source, new Set());
	const seq = must(findMainSequenceCTn(source));
	seq['@_nodeType'] = 'interactiveSeq';
	seq['@_restart'] = 'whenNotActive';
	seq['p:stCondLst'] = {
		'p:cond': { '@_evt': 'onClick', '@_delay': '0', 'p:tgtEl': { 'p:spTgt': { '@_spid': '5' } } },
	};
	const group = ensureArray((seq['p:childTnLst'] as XmlObject)['p:par'])[0]!;
	must(simpleCondition(group))['@_delay'] = '0';
	return source;
}

function wrappers(rawTiming: XmlObject) {
	const link = must(
		indexEffectNodes(rawTiming)[0]?.chain.find(
			(item) => (item.node['p:cTn'] as XmlObject)['@_nodeType'] === 'interactiveSeq',
		),
	);
	const seq = link.node['p:cTn'] as XmlObject;
	const [group] = ensureArray((seq['p:childTnLst'] as XmlObject)['p:par']);
	return ensureArray(((group!['p:cTn'] as XmlObject)['p:childTnLst'] as XmlObject)['p:par']).map(
		(wrapper) => ({
			offset: String(simpleCondition(wrapper)?.['@_delay']),
			targets: indexEffectNodes({ 'p:tnLst': { 'p:par': wrapper } }).map((ref) => ref.spid),
		}),
	);
}

function edit(rawTiming: XmlObject, target: string, change: NativeEffectTimingEdit) {
	const animations = parse(rawTiming);
	const nodeId = must(animations.find((item) => item.targetId === target)?.nodeId);
	const result = must(editNativeEffectTiming(rawTiming, animations, nodeId, change));
	const saved = must(writer.buildTimingXml([], result.rawTiming));
	return { result, saved, reloaded: parse(saved) };
}

const deck = () =>
	interactive([
		{ elementId: '7', entrance: 'fadeIn', durationMs: 1000 },
		{ elementId: '8', entrance: 'fadeIn', durationMs: 400, trigger: 'withPrevious' },
		{ elementId: '9', entrance: 'fadeIn', durationMs: 300, trigger: 'afterPrevious' },
	]);

describe('Start changes inside an interactive sequence', () => {
	it('is imported as a triggered sequence', () => {
		expect(parse(deck()).every((item) => item.interactiveSequence)).toBe(true);
	});

	it('offers With and After Previous for later effects, never On Click', () => {
		const source = deck();
		const animations = parse(source);
		const middle = must(animations.find((item) => item.targetId === '8')?.nodeId);
		expect(nativeAnimationStartAvailability(source, animations, middle).options).toEqual([
			'afterPrevious',
		]);
		const first = must(animations.find((item) => item.targetId === '7')?.nodeId);
		expect(nativeAnimationStartAvailability(source, animations, first)).toEqual({
			options: [],
			refusal: 'eventTiming',
		});
	});

	it('moves a With Previous effect to After Previous and reflows the next wrapper', () => {
		const source = deck();
		const original = structuredClone(source);
		const { saved, reloaded } = edit(source, '8', { field: 'start', value: 'afterPrevious' });
		expect(wrappers(saved)).toEqual([
			{ offset: '0', targets: ['7'] },
			{ offset: '1000', targets: ['8'] },
			{ offset: '1400', targets: ['9'] },
		]);
		expect(reloaded.every((item) => item.interactiveSequence)).toBe(true);
		expect(reloaded.map((item) => [item.targetId, item.startMode])).toEqual([
			['7', 'onClick'],
			['8', 'afterPrevious'],
			['9', 'afterPrevious'],
		]);
		expect(source).toEqual(original);
	});

	it('moves an After Previous effect back to With Previous', () => {
		const { saved, reloaded } = edit(deck(), '9', { field: 'start', value: 'withPrevious' });
		expect(wrappers(saved)).toEqual([
			{ offset: '0', targets: ['7'] },
			{ offset: '0', targets: ['8', '9'] },
		]);
		expect(reloaded.find((item) => item.targetId === '9')?.startMode).toBe('withPrevious');
	});

	it('refuses On Click, which would start a second trigger click', () => {
		const source = deck();
		const animations = parse(source);
		const nodeId = must(animations.find((item) => item.targetId === '9')?.nodeId);
		expect(
			editNativeEffectTiming(source, animations, nodeId, { field: 'start', value: 'onClick' }),
		).toBeUndefined();
	});
});
