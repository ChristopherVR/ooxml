/**
 * Ideas for a cover: a title with at most a short subtitle.
 *
 * @module pptx/designer/rules/cover
 */
import type { PptxThemeColorRef } from '../../core/types';
import type { SlideFacts } from '../facts';
import type { DesignBox, DesignPlacement, DesignPlan } from '../types';
import { pageOf } from './frames';

export function coverPlans(facts: SlideFacts, color: PptxThemeColorRef): DesignPlan[] {
	const { title, body } = facts;
	if (!facts.isCover || !title) return [];
	const { width, height, margin, gap, bottom } = pageOf(facts);
	const inner = width - 2 * margin;

	/** Title over subtitle in one area; without a subtitle the title takes all of it. */
	const stack = (area: DesignBox, share = 0.62): DesignPlacement[] => {
		if (!body) return [{ elementId: title.id, ...area, verticalAlign: 'middle' }];
		const upper = (area.height - gap) * share;
		return [
			{ elementId: title.id, ...area, height: upper, verticalAlign: 'bottom' },
			{
				elementId: body.id,
				...area,
				y: area.y + upper + gap,
				height: area.height - upper - gap,
				verticalAlign: 'top',
			},
		];
	};
	/** Title on the coloured area, subtitle outside it. */
	const apart = (first: DesignBox, second: DesignBox): DesignPlacement[] => [
		{ elementId: title.id, ...first, verticalAlign: 'middle' },
		...(body ? [{ elementId: body.id, ...second, verticalAlign: 'middle' as const }] : []),
	];

	const wide = Math.round(width * 0.62);
	const narrow = Math.round(width * 0.3);
	const bandTop = Math.round(height * 0.28);
	const bandHeight = Math.round(height * 0.4);
	const low = Math.round(height * 0.56);
	const bar = Math.round(width * 0.012);
	const side = narrow + margin;
	return [
		{
			family: 'titlePanel',
			variant: 'cover-wide',
			place: apart(
				{ x: margin, y: margin, width: wide - 2 * margin, height: bottom - margin },
				{ x: wide + gap, y: margin, width: width - wide - 2 * gap, height: bottom - margin },
			),
			decorate: [{ shape: 'rect', x: 0, y: 0, width: wide, height, fill: color }],
		},
		{
			family: 'titlePanel',
			variant: 'cover-side',
			place: stack({ x: side, y: margin, width: width - side - margin, height: bottom - margin }),
			decorate: [{ shape: 'rect', x: 0, y: 0, width: narrow, height, fill: color }],
		},
		{
			family: 'titleBand',
			variant: 'cover-middle',
			place: apart(
				{ x: margin, y: bandTop + gap / 2, width: inner, height: bandHeight - gap },
				{
					x: margin,
					y: bandTop + bandHeight + gap,
					width: inner,
					height: bottom - bandTop - bandHeight - gap,
				},
			),
			decorate: [{ shape: 'rect', x: 0, y: bandTop, width, height: bandHeight, fill: color }],
		},
		{
			family: 'titleBand',
			variant: 'cover-top',
			place: apart(
				{ x: margin, y: margin, width: inner, height: low - margin - gap },
				{ x: margin, y: low + gap, width: inner, height: bottom - low - gap },
			),
			decorate: [{ shape: 'rect', x: 0, y: 0, width, height: low, fill: color }],
		},
		{
			family: 'accentLine',
			variant: 'cover-bar',
			place: stack({
				x: margin + bar + gap,
				y: height * 0.22,
				width: inner - bar - gap,
				height: Math.min(bottom, height * 0.78) - height * 0.22,
			}),
			decorate: [
				{
					shape: 'rect',
					x: margin,
					y: height * 0.22,
					width: bar,
					height: Math.min(bottom, height * 0.78) - height * 0.22,
					fill: color,
				},
			],
		},
	];
}
