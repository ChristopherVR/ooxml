import {
	PptxAnimationWriteService,
	PptxNativeAnimationService,
	type PptxNativeAnimation,
	type XmlObject,
} from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import {
	buildNativeBehaviorAttributeEdit,
	getNativeBehaviorAttributesState,
	NATIVE_BEHAVIOR_ATTRIBUTE_FIELDS,
} from '../animation-behavior-attributes';
import type { RibbonAnimationsViewState } from '../ribbon-animations-state';
import { createAnimationPaneController } from './animation-pane-controller';

/** A by-paragraph build as PowerPoint writes it: three steps, not owned by this editor. */
function powerPointBuild(): { rawTiming: XmlObject; nativeAnimations: PptxNativeAnimation[] } {
	const rawTiming = new PptxAnimationWriteService().buildTimingXml(
		[{ elementId: '4', entrance: 'fadeIn', trigger: 'onClick', sequence: 'byParagraph' }],
		undefined,
		new Map([
			[
				'4',
				[
					{ start: 0, end: 0 },
					{ start: 1, end: 1 },
					{ start: 2, end: 2 },
				],
			],
		]),
	)!;
	delete rawTiming['p:extLst'];
	const ids = [...JSON.stringify(rawTiming).matchAll(/"@_id":"(\d+)","@_presetID"/g)].map((match) =>
		Number(match[1]),
	);
	const nativeAnimations = ids.map(
		(nodeId, index) =>
			({
				nodeId,
				targetId: '4',
				presetClass: 'entr',
				presetId: 10,
				groupId: '0',
				textTarget: { type: 'pRg', start: index, end: index + 1 },
			}) as PptxNativeAnimation,
	);
	return { rawTiming, nativeAnimations };
}

describe('animation pane rows', () => {
	it('lists a by-paragraph build once, as PowerPoint does', () => {
		const { rawTiming, nativeAnimations } = powerPointBuild();
		expect(nativeAnimations).toHaveLength(3);
		const pane = createAnimationPaneController();
		pane.sync({
			editable: true,
			hasSelection: false,
			editing: {
				slide: { id: 'slide-1', rawTiming, nativeAnimations, elements: [] },
			},
		} as unknown as RibbonAnimationsViewState);
		const rows = pane.getSnapshot().rows;
		expect(rows).toHaveLength(1);
		expect(rows[0]!.nodeId).toBe(nativeAnimations[0]!.nodeId);
	});

	it('reads and edits additive, accumulate, xfrmType, override, and calcMode on a selected native effect', () => {
		const rawTiming = new PptxAnimationWriteService().buildTimingXml(
			[{ elementId: '4', entrance: 'flyIn', durationMs: 500 }],
			undefined,
		)!;
		delete rawTiming['p:extLst'];
		const nativeAnimations = new PptxNativeAnimationService().parseNativeAnimations({
			'p:sld': { 'p:timing': rawTiming },
		})!;
		const nodeId = nativeAnimations[0]!.nodeId!;

		expect(NATIVE_BEHAVIOR_ATTRIBUTE_FIELDS.map((spec) => spec.field)).toStrictEqual([
			'additive',
			'accumulate',
			'xfrmType',
			'override',
			'calcMode',
		]);
		expect(buildNativeBehaviorAttributeEdit('accumulate', 'always')).toStrictEqual({
			accumulate: 'always',
		});
		expect(buildNativeBehaviorAttributeEdit('accumulate', 'default')).toStrictEqual({
			accumulate: null,
		});
		expect(buildNativeBehaviorAttributeEdit('accumulate', 'bogus')).toBeUndefined();

		let currentSlide = {
			id: 'slide-1',
			rawTiming,
			nativeAnimations,
			elements: [],
			animations: [],
		};
		const pane = createAnimationPaneController();
		const makeState = (editable = true): RibbonAnimationsViewState => ({
			editable,
			hasSelection: true,
			paneOpen: true,
			editing: {
				slide: currentSlide,
				elementId: '4',
				commit: (_animations, timing) => {
					if (timing) {
						currentSlide = { ...currentSlide, ...timing };
					}
				},
			},
		});

		pane.sync(makeState());
		pane.select(nodeId);
		expect(pane.getSnapshot().behaviorAttributes).toStrictEqual(
			getNativeBehaviorAttributesState(nativeAnimations[0]),
		);

		for (const [field, value] of [
			['additive', 'sum'],
			['accumulate', 'always'],
			['xfrmType', 'img'],
			['override', 'childStyle'],
			['calcMode', 'discrete'],
		] as const) {
			expect(pane.editBehaviorAttribute(field, value)).toBe(true);
			pane.sync(makeState());
			// Own commit preserves the active selection and reflects the new value.
			expect(pane.getSnapshot().nodeId).toBe(nodeId);
			expect(pane.getSnapshot().behaviorAttributes?.[field]).toBe(value);
		}

		// Resetting back to default removes the attribute.
		expect(pane.editBehaviorAttribute('override', 'default')).toBe(true);
		pane.sync(makeState());
		expect(pane.getSnapshot().behaviorAttributes?.override).toBe('default');
		expect(currentSlide.nativeAnimations[0]?.cBhvrOverride).toBeUndefined();

		// Read-only state rejects edits.
		const readonlyCommit = vi.fn();
		pane.sync({
			...makeState(false),
			editing: { slide: currentSlide, elementId: '4', commit: readonlyCommit },
		});
		pane.select(nodeId);
		expect(pane.editBehaviorAttribute('accumulate', 'none')).toBe(false);
		expect(readonlyCommit).not.toHaveBeenCalled();
	});
});
