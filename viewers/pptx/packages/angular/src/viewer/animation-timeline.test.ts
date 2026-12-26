import { readFileSync } from 'node:fs';
import path from 'node:path';

import {
	buildAnimationTimelineRows,
	moveAnimationTimelineRowBy,
	registerPptxWebControls,
	reorderAnimationTo,
} from 'ooxml-ui/pptx';
/* oxlint-disable eslint/one-var -- each `it` block below declares its own
   independent fixture locals; merging unrelated declarations across these
   test cases would hurt readability, not help it. */
import type { PptxElement, PptxElementAnimation, PptxNativeAnimation } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';

import { getAnimationElementLabel, getAnimationTriggerElements } from './animation-author-view';
import { buildAnimationTimelineBars } from './animation-timeline.component';

const animations = [
	{ elementId: 'a', order: 0, durationMs: 200 },
	{ elementId: 'b', order: 1, durationMs: 400, delayMs: 100 },
	{ elementId: 'c', order: 2, durationMs: 300 },
] as PptxElementAnimation[];

describe('angular animation timeline', () => {
	it('reorders a dragged animation and normalizes every order', () => {
		const reordered = reorderAnimationTo(animations, 2, 0);
		expect(reordered.map((animation) => animation.elementId)).toStrictEqual(['c', 'a', 'b']);
		expect(reordered.map((animation) => animation.order)).toStrictEqual([0, 1, 2]);
	});

	it('builds proportional duration and delay bars', () => {
		const bars = buildAnimationTimelineBars(animations);
		expect(bars[1]).toMatchObject({ elementId: 'b', leftPercent: 20, widthPercent: 80 });
	});

	it('offers unanimated active-slide elements as trigger shapes', () => {
		const elements = [
			{ id: 'selected', type: 'shape', x: 0, y: 0, width: 10, height: 10 },
			{ id: 'animated', type: 'shape', x: 0, y: 0, width: 10, height: 10 },
			{ id: 'not-animated', type: 'text', x: 0, y: 0, width: 10, height: 10 },
		] as never[];
		expect(
			getAnimationTriggerElements(elements, 'selected').map((element) => element.id),
		).toStrictEqual(['animated', 'not-animated']);
	});

	it('uses authored names and text for animation labels', () => {
		const named = { id: 'a', name: 'Named shape' } as PptxElement;
		const text = { id: 'b', type: 'text', text: 'Trigger text' } as PptxElement;
		expect(getAnimationElementLabel(named)).toBe('Named shape');
		expect(getAnimationElementLabel(text)).toBe('Trigger text');
	});

	describe('full-sequence reorder (editor-authored + deck-native anchors)', () => {
		const anchors = [{ order: 0, targetIds: ['native-1'], presetClasses: ['entr'] }] as const;

		it('merges editor rows and native anchors into one sorted timeline', () => {
			const editorOnly = [
				{ elementId: 'a', entrance: 'fadeIn', order: 1 },
			] as PptxElementAnimation[];
			const rows = buildAnimationTimelineRows(editorOnly, [...anchors]);
			expect(rows.map((row) => row.key)).toStrictEqual(['native:0', 'editor:a']);
		});

		it('moves an editor-authored effect ahead of a deck-native anchor via the move-up button', () => {
			const editorOnly = [
				{ elementId: 'a', entrance: 'fadeIn', order: 1 },
			] as PptxElementAnimation[];
			const moved = moveAnimationTimelineRowBy(editorOnly, [...anchors], 'a', -1);
			expect(moved[0]).toMatchObject({ elementId: 'a', order: 0 });
		});

		it('mounts pptx-ui-animation-effect-rows and exposes behavior-attribute selects when selected', async () => {
			const templateSource = readFileSync(
				path.join(__dirname, 'animation-timeline.component.ts'),
				'utf8',
			);
			expect(templateSource).toContain('<pptx-ui-animation-effect-rows');

			registerPptxWebControls();
			const rawTiming = {
				'p:tnLst': {
					'p:par': {
						'p:cTn': {
							'@_id': '1',
							'@_nodeType': 'tmRoot',
							'p:childTnLst': {
								'p:seq': {
									'p:cTn': {
										'@_id': '2',
										'@_nodeType': 'mainSeq',
										'p:childTnLst': {
											'p:par': {
												'p:cTn': {
													'@_id': '3',
													'p:childTnLst': {
														'p:par': {
															'p:cTn': {
																'@_id': '4',
																'p:childTnLst': {
																	'p:par': {
																		'p:cTn': {
																			'@_id': '5',
																			'@_presetID': '2',
																			'@_presetClass': 'entr',
																			'@_nodeType': 'clickEffect',
																			'p:childTnLst': {
																				'p:anim': {
																					'@_calcmode': 'lin',
																					'p:cBhvr': {
																						'p:cTn': { '@_id': '6', '@_dur': '500' },
																						'p:tgtEl': { 'p:spTgt': { '@_spid': 'a' } },
																						'p:attrNameLst': { 'p:attrName': 'ppt_x' },
																					},
																				},
																			},
																		},
																	},
																},
															},
														},
													},
												},
											},
										},
									},
								},
							},
						},
					},
				},
			};
			const nativeAnimations = [
				{ nodeId: 5, targetId: 'a', presetClass: 'entr', presetId: 2, calcMode: 'lin' },
			] as PptxNativeAnimation[];
			const commit = vi.fn();
			const viewer = document.createElement('div');
			viewer.setAttribute('data-pptx-theme-root', '');
			const ribbon = document.createElement('pptx-ui-ribbon-animations');
			ribbon.state = {
				editable: true,
				hasSelection: true,
				paneOpen: true,
				editing: {
					slide: {
						id: 's1',
						elements: [],
						animations: [],
						rawTiming,
						nativeAnimations,
						animationTimelineAnchors: [{ order: 0, targetIds: ['a'], presetClasses: ['entr'] }],
					},
					elementId: 'a',
					commit,
				},
			};
			const rows = document.createElement('pptx-ui-animation-effect-rows');
			rows.setAttribute('group-order', '0');
			viewer.append(ribbon, rows);
			document.body.append(viewer);
			try {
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
				const calcMode = rows.shadowRoot!.querySelector<HTMLSelectElement>(
					'pptx-ui-select[data-behavior-attr="calcMode"]',
				)!;
				calcMode.value = 'discrete';
				calcMode.dispatchEvent(new Event('change'));
				expect(commit).toHaveBeenCalledOnce();
				expect(commit.mock.calls[0]?.[1]?.nativeAnimations?.[0]?.calcMode).toBe('discrete');
			} finally {
				viewer.remove();
			}
		});
	});
});
