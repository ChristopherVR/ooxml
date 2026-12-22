/**
 * File > New as a package of its own.
 *
 * New normally swaps the slides of the open deck and keeps its package. While a deck is still
 * loading there is no package to keep, and after a failed load there never will be one, so the new
 * presentation is opened from bytes like any other file, which also drops what the old one left. A
 * host that opens the new presentation itself (`onNewFile`) gets the same bytes.
 *
 * @module loader/backstage-deck
 */
import { PptxHandler } from 'ooxml-core/pptx';
import type { BackgroundInput } from 'ooxml-core/pptx';

const stop = (color: string, percent: number) => ({ color, position: percent / 100 });

/**
 * The template backgrounds of `createBackstagePresentation` in a form a file can hold. A slide has
 * no repeating gradient, so Future Forward is its plain white.
 */
const BACKGROUNDS: Readonly<Record<string, BackgroundInput>> = {
	warm: {
		type: 'gradient',
		angle: 135,
		stops: [stop('#d94b20', 0), stop('#d94b20', 62), stop('#f4b183', 62), stop('#f4b183', 100)],
	},
	geometry: {
		type: 'gradient',
		angle: 135,
		stops: [stop('#173b8f', 0), stop('#dce6ff', 54), stop('#efb7bd', 100)],
	},
	mono: {
		type: 'gradient',
		angle: 125,
		stops: [stop('#171717', 0), stop('#eeeeee', 49), stop('#777777', 50), stop('#fafafa', 100)],
	},
	earth: {
		type: 'gradient',
		path: 'circle',
		focus: { l: 0.7, t: 0.3, r: 0.3, b: 0.7 },
		stops: [stop('#be9473', 0), stop('#34271f', 38), stop('#111111', 70), stop('#111111', 100)],
	},
};

/** A one-slide presentation for a backstage template, to open through the normal load path. */
export async function buildBackstagePresentation(templateId: string): Promise<Uint8Array> {
	const { handler, createSlide } = await PptxHandler.createBlank();
	try {
		const slide = createSlide('Blank')
			.setBackground(BACKGROUNDS[templateId] ?? { type: 'solid', color: '#ffffff' })
			.build();
		return await handler.save([slide]);
	} finally {
		handler.dispose();
	}
}
