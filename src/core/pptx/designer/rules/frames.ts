/**
 * The page frames ideas share: where the title and the content go, and the coloured areas around
 * them. Every rule fills the content area of a frame with its own arrangement.
 *
 * @module pptx/designer/rules/frames
 */
import type { PptxThemeColorRef } from '../../core/types';
import type { SlideFacts } from '../facts';
import { textHeight } from '../text';
import type { DesignBox, DesignDecoration, DesignFamily, DesignPlacement } from '../types';

export interface Page {
	width: number;
	height: number;
	margin: number;
	gap: number;
	/** Lower edge of what may hold content: above the footer, date and slide number. */
	bottom: number;
}

export function pageOf({ input, fixed }: SlideFacts): Page {
	const { width, height } = input;
	const margin = Math.round(Math.min(width, height) * 0.08);
	const gap = Math.round(margin / 2);
	const low = fixed.filter(({ y }) => y > height * 0.7).map(({ y }) => y - gap / 2);
	return { width, height, margin, gap, bottom: Math.min(height - margin, ...low) };
}

export interface PageFrame {
	family: DesignFamily;
	variant: string;
	/** Missing on a slide without a title. */
	title?: DesignPlacement | undefined;
	content: DesignBox;
	decorate: DesignDecoration[];
}

export const accent = (index: number): PptxThemeColorRef => ({
	scheme: (['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const)[index - 1]!,
});

/** Room for the title across `width`: what it needs, between one line and a third of the slide. */
export function titleHeight(facts: SlideFacts, width: number): number {
	const needed = facts.title && textHeight(facts.title, { width });
	const { height } = facts.input;
	return Math.min(height * 0.34, Math.max(height * 0.12, needed ?? height * 0.34));
}

/** Title above content, without colour. */
export function plainFrame(
	facts: SlideFacts,
	area: DesignBox,
): Pick<PageFrame, 'title' | 'content'> {
	if (!facts.title) return { content: area };
	const { gap } = pageOf(facts);
	const height = titleHeight(facts, area.width);
	const top = height + gap;
	return {
		title: {
			elementId: facts.title.id,
			x: area.x,
			y: area.y,
			width: area.width,
			height,
			verticalAlign: 'middle',
		},
		content: { ...area, y: area.y + top, height: area.height - top },
	};
}

/** The frames for a slide with a title and content, in one accent colour. */
export function pageFrames(facts: SlideFacts, color: PptxThemeColorRef): PageFrame[] {
	const page = pageOf(facts);
	const { width, height, margin, gap, bottom } = page;
	const area = { x: margin, y: margin, width: width - 2 * margin, height: bottom - margin };
	if (!facts.title) {
		const strip = Math.round(width * 0.02);
		return [
			{
				family: 'accentLine',
				variant: 'edge',
				content: { ...area, x: area.x + strip, width: area.width - strip },
				decorate: [{ shape: 'rect', x: 0, y: 0, width: strip, height, fill: color }],
			},
		];
	}
	const elementId = facts.title.id;
	const lined = plainFrame(facts, { ...area, y: area.y - gap, height: area.height + gap });
	const lineY = lined.title!.y + lined.title!.height + gap / 4;
	const band = titleHeight(facts, area.width) + gap;
	const panel = Math.round(width * 0.34);
	const panelTitle = { elementId, y: margin, width: panel - 2 * gap, height: bottom - margin };
	const side = { y: margin, width: width - panel - 2 * margin, height: bottom - margin };
	return [
		{
			family: 'accentLine',
			variant: 'under-title',
			...lined,
			decorate: [
				{ shape: 'rect', x: area.x, y: lineY, width: area.width, height: gap / 6, fill: color },
			],
		},
		{
			family: 'titleBand',
			variant: 'top',
			title: { elementId, ...area, y: gap / 2, height: band - gap, verticalAlign: 'middle' },
			content: { ...area, y: band + gap, height: bottom - band - gap },
			decorate: [{ shape: 'rect', x: 0, y: 0, width, height: band, fill: color }],
		},
		{
			family: 'titlePanel',
			variant: 'left',
			title: { ...panelTitle, x: gap, verticalAlign: 'middle' },
			content: { ...side, x: panel + margin },
			decorate: [{ shape: 'rect', x: 0, y: 0, width: panel, height, fill: color }],
		},
		{
			family: 'titlePanel',
			variant: 'right',
			title: { ...panelTitle, x: width - panel + gap, verticalAlign: 'middle' },
			content: { ...side, x: margin },
			decorate: [{ shape: 'rect', x: width - panel, y: 0, width: panel, height, fill: color }],
		},
	];
}
