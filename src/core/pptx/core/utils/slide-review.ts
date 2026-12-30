import { hasUprightText, isTextElement, textHeight } from '../../designer/text';
import type { PptxSlide } from '../types';

interface SlideFinding {
	elementId: string;
	issue: 'outside-slide' | 'text-may-overflow';
}

/**
 * Quick checks an agent can run before inspecting a rendering. Geometry uses the
 * unrotated frame in CSS pixels. Layering, bleed and auto-fit may be intentional.
 * Report at most ten examples per slide, and count everything left out.
 */
export function reviewSlideLayout(slide: PptxSlide, canvas: { width: number; height: number }) {
	const findings: SlideFinding[] = [];
	let omitted = 0;
	const flag = (elementId: string, issue: SlideFinding['issue']) => {
		if (findings.length < 10) findings.push({ elementId, issue });
		else omitted++;
	};
	for (const element of slide.elements) {
		if (element.hidden || element.rotation) continue;
		const { id, x, y, width, height } = element;
		// Allow a pixel of rounding through the file's integer units.
		if (x < -1 || y < -1 || x + width > canvas.width + 1 || y + height > canvas.height + 1)
			flag(id, 'outside-slide');
		if (!isTextElement(element) || !hasUprightText(element) || !element.text?.trim()) continue;
		const needed = textHeight(element, { width });
		if (needed === undefined || needed > height + 1) flag(id, 'text-may-overflow');
	}
	return { findings, omitted };
}
