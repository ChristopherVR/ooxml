/**
 * Ideas for a slide with one chart, table or diagram: a framed page around it.
 *
 * @module pptx/designer/rules/object
 */
import type { PptxThemeColorRef } from '../../core/types';
import type { SlideFacts } from '../facts';
import type { DesignPlan } from '../types';
import { pageFrames } from './frames';

export function objectPlans(facts: SlideFacts, color: PptxThemeColorRef): DesignPlan[] {
	const { object } = facts;
	if (!object) return [];
	return pageFrames(facts, color).map((frame) => ({
		family: frame.family,
		variant: frame.variant,
		place: [...(frame.title ? [frame.title] : []), { elementId: object.id, ...frame.content }],
		decorate: frame.decorate,
	}));
}
