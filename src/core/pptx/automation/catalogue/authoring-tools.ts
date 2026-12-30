import { z } from 'zod';
import { presentationSlides } from '../../../automation/outline-input';
import { createTool, index } from '../../../automation/tools/define';
import { createPresentationFromOutline } from '../../core/utils/presentation-outline';
import { reviewSlideLayout } from '../../core/utils/slide-review';
import { deckTool } from './deck-tool';

export const createPresentation = createTool({
	name: 'create_presentation',
	description:
		'Create an editable 16:9 PowerPoint deck. Use short slide titles, optional bullets and speaker notes, and at most one native chart or table per slide. Put column headings in the first table row. Use one number per category in each chart series.',
	format: 'pptx',
	extensions: ['.pptx'],
	input: { slides: presentationSlides, title: z.string().max(500).optional() },
	run: ({ slides, title }) => createPresentationFromOutline(slides, title ? { title } : {}),
});

export const reviewPresentation = deckTool(
	'read',
	'review_presentation',
	'Start here for a compact slide inventory, canvas size in pixels and likely layout problems. Checks visible, unrotated top-level frames and estimates horizontal text fit. Inspect flagged slides with get_slide and export_slide_svg before editing. This is not a rendering.',
	z.object({
		filePath: z.string(),
		startSlide: index.describe('Zero-based index of the first slide, default 0').optional(),
		maxSlides: z
			.number()
			.int()
			.min(1)
			.max(50)
			.describe('Number of slides to inspect, default 20')
			.optional(),
	}),
	({ pptxData }, { startSlide = 0, maxSlides = 20 }) => {
		const { width, height, slides } = pptxData;
		if (startSlide && startSlide >= slides.length) throw new Error('Slide index out of range');
		const end = Math.min(startSlide + maxSlides, slides.length);
		return {
			pptxData,
			dirty: false,
			result: {
				width,
				height,
				slideCount: slides.length,
				nextSlide: end < slides.length ? end : null,
				slides: slides.slice(startSlide, end).map((slide, i) => {
					const title = slide.elements.find(
						(element) =>
							!element.hidden &&
							['title', 'ctrtitle'].includes(element.placeholderType?.toLowerCase() ?? ''),
					);
					return {
						slideIndex: startSlide + i,
						title: title && 'text' in title ? title.text?.slice(0, 160) : undefined,
						layout: slide.layoutName?.slice(0, 80),
						hidden: !!slide.hidden,
						hasNotes: !!slide.notes?.trim(),
						elements: slide.elements.length,
						charts: slide.elements.filter((e) => e.type === 'chart').length,
						tables: slide.elements.filter((e) => e.type === 'table').length,
						...reviewSlideLayout(slide, pptxData),
					};
				}),
			},
		};
	},
);
