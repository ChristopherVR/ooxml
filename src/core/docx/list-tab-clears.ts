import type { Paragraph, ParagraphStyleCatalog, ParagraphStyleDefinition } from './model';
import { cachedResolver, chainResolver } from './style-inheritance';

/** The last word on each tab position: `true` when it clears the stop there. */
type Clears = Record<number, boolean>;

const resolvers = new WeakMap<object, (id: string | undefined) => { clears: Clears } | undefined>();

function own(stops: Paragraph['tabStops']): Clears {
	const clears: Clears = {};
	for (const stop of stops ?? []) clears[stop.posTwips] = stop.align === 'clear';
	return clears;
}

/**
 * The tab positions a numbered paragraph clears for its numbering level's tab (`w:lvl/w:pPr/w:tabs`).
 * Like the level's indents, the level's tab sits below the tab stops set along the paragraph's
 * style chain since the last style that defines numbering (that style's own included) and below
 * the paragraph's own: a `w:tab w:val="clear"` there at the level's position removes it. M-104:
 * Heading 1 numbers through its style, whose `w:tabs` clears the level's stop at 1851 twips, and
 * Word puts the text after "2." at the next default stop (35.4 pt), not at 92.55 pt.
 * `levelWins` (a paragraph numbered directly) leaves only the paragraph's own stops.
 */
export function listTabClears(
	paragraph: Paragraph,
	catalog: ParagraphStyleCatalog | undefined,
	levelWins: boolean,
): Set<number> {
	const fromStyles =
		!levelWins && catalog
			? cachedResolver(resolvers, catalog.styles, () =>
					chainResolver<ParagraphStyleDefinition, { clears: Clears; numbered?: true }>(
						catalog.styles,
						({ numbering, formatting }) => ({
							clears: own(formatting.tabStops),
							...(numbering ? { numbered: true as const } : {}),
						}),
						(base, { clears, numbered }) => ({
							clears: { ...(numbered ? {} : base.clears), ...clears },
						}),
						{ clears: {} },
					),
				)(paragraph.style || undefined)?.clears
			: undefined;
	const clears = { ...fromStyles, ...own(paragraph.tabStops) };
	return new Set(
		Object.entries(clears)
			.filter(([, cleared]) => cleared)
			.map(([position]) => Number(position)),
	);
}
