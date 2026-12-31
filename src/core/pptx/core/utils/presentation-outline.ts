import { presentationSlides, presentationTheme } from '../../../automation/outline-input';
import type { PresentationOutlineSlide } from '../../../automation/outline-slide';
import { PresentationBuilder } from '../builders/sdk/PresentationBuilder';
import { DECK_DESIGNS, type DeckDesignName } from '../outline/deck-designs';
import { deckDesignParts } from '../outline/deck-layouts';
import { planPresentation } from '../outline/plan';
import { fillSlide, layoutName } from '../outline/slides';

export type { PresentationOutlineSlide } from '../../../automation/outline-slide';
export { planPresentation } from '../outline/plan';

export interface PresentationOutlineOptions {
	title?: string;
	/** One of the built-in designs, `business` when omitted. */
	theme?: DeckDesignName;
}

function check(slides: readonly PresentationOutlineSlide[], theme: unknown): void {
	if (!presentationTheme.optional().safeParse(theme).success)
		throw new Error(`Unknown theme. Use one of ${Object.keys(DECK_DESIGNS).join(', ')}`);
	const { error } = presentationSlides.safeParse(slides);
	const issue = error?.issues[0];
	if (!issue) return;
	const [slide, ...field] = issue.path;
	const place = typeof slide === 'number' ? `Slide ${slide + 1}: ` : '';
	throw new Error(`${place}${field.length ? `${field.join('.')}: ` : ''}${issue.message}`);
}

/**
 * Builds a designed 16:9 deck from an outline: editable text in the layouts' placeholders, native
 * tables, charts and shapes, and optional speaker notes. Colours and fonts are the theme's, so
 * PowerPoint's Design tab restyles the deck.
 */
export async function createPresentationFromOutline(
	slides: readonly PresentationOutlineSlide[],
	options: PresentationOutlineOptions = {},
): Promise<Uint8Array> {
	check(slides, options.theme);
	const design = DECK_DESIGNS[options.theme ?? 'business'];
	const planned = planPresentation(slides, options.theme);
	const { handler, data, createSlide } = await PresentationBuilder.create({
		...(options.title ? { title: options.title } : {}),
		theme: { name: design.name, colors: design.colors, fonts: design.fonts },
		design: deckDesignParts(design),
	});
	try {
		for (const slide of planned) {
			const builder = createSlide(layoutName(slide));
			fillSlide(builder, slide, design);
			if (slide.content.notes) builder.setNotes(slide.content.notes);
			data.slides.push(builder.build());
		}
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}
