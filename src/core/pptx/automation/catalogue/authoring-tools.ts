import { z } from 'zod';
import { presentationSlides, presentationTheme } from '../../../automation/outline-input';
import { createTool, index } from '../../../automation/tools/define';
import { createPresentationFromOutline } from '../../core/utils/suite-text';
import { reviewSlideLayout } from '../../core/utils/slide-review';
import { deckTool } from './deck-tool';

export const createPresentation = createTool({
	name: 'create_presentation',
	description:
		'Create a designed, editable 16:9 PowerPoint deck. Pick a theme that suits the topic and vary the slides: each shows one of bullets, a native chart or table (with optional bullets as takeaways), two columns to compare, 1 to 4 key figures, a quote or 3 to 6 steps. Title and subtitle alone make a cover, section or closing. Write titles that state the point. Put column headings in the first table row and one number per category in each chart series. Long lists and tables continue on further slides.',
	format: 'pptx',
	extensions: ['.pptx'],
	input: {
		slides: presentationSlides,
		title: z.string().max(500).optional(),
		theme: presentationTheme
			.describe(
				'business (navy, default), editorial (burgundy, serif), midnight (dark), forest (green, serif), vivid (violet, geometric) or minimal (white, light type)',
			)
			.optional(),
	},
	run: ({ slides, title, theme }) =>
		createPresentationFromOutline(slides, { ...(title && { title }), ...(theme && { theme }) }),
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
