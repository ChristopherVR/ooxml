import {
	PptxAnimationWriteService,
	type PptxNativeAnimation,
	type XmlObject,
} from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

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
});
