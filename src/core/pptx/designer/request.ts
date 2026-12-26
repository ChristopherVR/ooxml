/**
 * What a host's provider is told about a slide: where things are and what they say. Picture
 * content, notes, file names and people never leave through here.
 *
 * @module pptx/designer/request
 */
import type { PptxElement } from '../core/types';
import { readSlideFacts } from './facts';
import type { DesignIdeasElement, DesignIdeasRequest } from './host';
import { paragraphsOf } from './text';
import type { DesignInput } from './types';

/** Some programs write the name of a picture's file, or its whole path, as its alternative text. */
const FILE_NAME = /\.(?:avif|bmp|emf|gif|heic|jpe?g|png|svgz?|tiff?|webp|wmf)$/iu;

/** The request for a slide that can get ideas; `undefined` for any other, so nothing is sent. */
export function designIdeasRequest(input: DesignInput): DesignIdeasRequest | undefined {
	const facts = readSlideFacts(input);
	if (typeof facts === 'string') return undefined;
	const describe = (
		element: PptxElement | undefined,
		kind: DesignIdeasElement['kind'],
	): DesignIdeasElement[] => {
		if (!element) return [];
		const { id, x, y, width, height } = element;
		const { altText } = element as { altText?: string };
		return [
			{
				id,
				kind,
				x,
				y,
				width,
				height,
				...((kind === 'title' || kind === 'text') && {
					text: paragraphsOf(element).map(({ text }) => text),
				}),
				...(altText && !FILE_NAME.test(altText.trim()) && { altText }),
			},
		];
	};
	return {
		width: input.width,
		height: input.height,
		elements: [
			...describe(facts.title, 'title'),
			...describe(facts.body, 'text'),
			...facts.pictures.flatMap((picture) => describe(picture, 'picture')),
			...describe(facts.object, 'object'),
			...facts.fixed.flatMap((element) => describe(element, 'fixed')),
		],
		themeColors: Object.fromEntries(
			Object.entries(input.themeColorMap ?? {}).map(([name, color]) => [
				name,
				`#${color.replace(/^#/u, '')}`,
			]),
		),
		language: input.language ?? 'en',
	};
}
