import { z } from 'zod';

import { MAX_LINK_ADDRESS, MAX_LINK_TIP } from '../tools/link-address';

export const ManageHyperlinksSchema = z.object({
	filePath: z.string().describe('Path to the PPTX file'),
	slideIndex: z.number().int().min(0).describe('Zero-based slide index'),
	action: z.enum(['list', 'set', 'remove']).describe('Hyperlink action'),
	elementId: z.string().max(1000).optional().describe('Element ID (for set/remove)'),
	trigger: z.enum(['click', 'hover']).optional().describe('Action trigger (default: click)'),
	text: z
		.string()
		.min(1)
		.max(1000)
		.optional()
		.describe(
			'Link or unlink these words in the text of the element (first match), not the element',
		),
	url: z
		.string()
		.max(MAX_LINK_ADDRESS)
		.optional()
		.describe('Full address with its scheme, such as https://example.com or mailto:a@example.com'),
	tooltip: z.string().max(MAX_LINK_TIP).optional().describe('Tooltip text'),
	targetSlideIndex: z
		.number()
		.int()
		.min(0)
		.optional()
		.describe('Target slide index for internal links'),
	actionType: z
		.enum(['url', 'slide', 'nextSlide', 'prevSlide', 'firstSlide', 'lastSlide', 'endShow'])
		.optional()
		.describe('Link action type'),
});
