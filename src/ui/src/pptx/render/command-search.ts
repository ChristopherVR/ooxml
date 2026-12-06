/**
 * Command-search data for the PowerPoint-style "Tell me what you want to do"
 * search bar. Provides searchable command entries grouped by category, each
 * mapping a label translation key to a command identifier that bindings can
 * dispatch.
 */

import {
	COMMAND_SEARCH_KEYWORDS,
	COMMAND_SEARCH_SYNONYMS,
	RIBBON_COMMAND_SEARCH_ENTRIES,
} from './command-search-ribbon';

export interface CommandSearchEntry {
	/** Translation key for the display label. */
	labelKey: string;
	/** Label shown when `labelKey` has no translation (the ribbon catalogue's English label). */
	label?: string;
	/** Where the command sits on the ribbon: `[tab label key, English group label]`. */
	location?: readonly [tabKey: string, group: string];
	/** English search terms matched as well as the label, never shown. */
	keywords?: readonly string[];
	/** Command identifier dispatched to the host binding. */
	command: string;
	/** Optional icon hint (binding resolves to framework icon component). */
	icon?: string;
	/** Category grouping key; hosts with their own short list may omit it. */
	category?: 'format' | 'insert' | 'view' | 'slideShow' | 'design' | 'arrange';
}

/**
 * The hand-picked commands, routed by each binding's own dispatcher. They come first in
 * {@link COMMAND_SEARCH_ENTRIES}, ahead of the ribbon catalogue.
 */
export const CURATED_COMMAND_SEARCH_ENTRIES: readonly CommandSearchEntry[] = [
	// Format
	{ labelKey: 'pptx.textPanel.bold', command: 'format.bold', icon: 'bold', category: 'format' },
	{
		labelKey: 'pptx.textPanel.italic',
		command: 'format.italic',
		icon: 'italic',
		category: 'format',
	},
	{
		labelKey: 'pptx.textPanel.underline',
		command: 'format.underline',
		icon: 'underline',
		category: 'format',
	},
	{
		labelKey: 'pptx.ribbon.alignLeft',
		command: 'format.alignLeft',
		icon: 'alignLeft',
		category: 'format',
	},
	{
		labelKey: 'pptx.ribbon.alignCenter',
		command: 'format.alignCenter',
		icon: 'alignCenter',
		category: 'format',
	},
	{
		labelKey: 'pptx.ribbon.alignRight',
		command: 'format.alignRight',
		icon: 'alignRight',
		category: 'format',
	},
	{
		labelKey: 'pptx.ribbon.clearFormatting',
		command: 'format.clear',
		icon: 'eraser',
		category: 'format',
	},
	// Insert
	{
		labelKey: 'pptx.insert.addTextBox',
		command: 'insert.textBox',
		icon: 'type',
		category: 'insert',
	},
	{ labelKey: 'pptx.insert.addShape', command: 'insert.shape', icon: 'square', category: 'insert' },
	{
		labelKey: 'pptx.ribbon.insertImage',
		command: 'insert.image',
		icon: 'image',
		category: 'insert',
	},
	{
		labelKey: 'pptx.ribbon.insertMedia',
		command: 'insert.media',
		icon: 'video',
		category: 'insert',
	},
	{
		labelKey: 'pptx.insert.insertTable',
		command: 'insert.table',
		icon: 'table',
		category: 'insert',
	},
	{
		labelKey: 'pptx.ribbon.insertChart',
		command: 'insert.chart',
		icon: 'barChart',
		category: 'insert',
	},
	{
		labelKey: 'pptx.insert.insertSmartArt',
		command: 'insert.smartArt',
		icon: 'layers',
		category: 'insert',
	},
	{
		labelKey: 'pptx.insert.insertEquation',
		command: 'insert.equation',
		icon: 'sigma',
		category: 'insert',
	},
	// View
	{ labelKey: 'pptx.grid.grid', command: 'view.toggleGrid', icon: 'grid', category: 'view' },
	{ labelKey: 'pptx.ruler.rulers', command: 'view.toggleRulers', icon: 'ruler', category: 'view' },
	{
		labelKey: 'pptx.slideSorter.title',
		command: 'view.slideSorter',
		icon: 'layoutGrid',
		category: 'view',
	},
	{
		labelKey: 'pptx.view.zoomToFit',
		command: 'view.zoomToFit',
		icon: 'maximize',
		category: 'view',
	},
	// Slide Show
	{
		labelKey: 'pptx.slideShow.fromBeginning',
		command: 'slideShow.fromBeginning',
		icon: 'play',
		category: 'slideShow',
	},
	{
		labelKey: 'pptx.slideShow.presenterView',
		command: 'slideShow.presenterView',
		icon: 'monitor',
		category: 'slideShow',
	},
	// Design
	{
		labelKey: 'pptx.ribbon.browseThemes',
		command: 'design.browseThemes',
		icon: 'palette',
		category: 'design',
	},
	{
		labelKey: 'pptx.ribbon.slideSize',
		command: 'design.slideSize',
		icon: 'monitor',
		category: 'design',
	},
	// Arrange
	{
		labelKey: 'pptx.arrange.bringToFront',
		command: 'arrange.bringToFront',
		icon: 'layers',
		category: 'arrange',
	},
	{
		labelKey: 'pptx.arrange.sendToBack',
		command: 'arrange.sendToBack',
		icon: 'layers',
		category: 'arrange',
	},
	{
		labelKey: 'pptx.arrange.duplicate',
		command: 'arrange.duplicate',
		icon: 'copy',
		category: 'arrange',
	},
	// Review
	{
		labelKey: 'pptx.review.spelling',
		command: 'review.spelling',
		icon: 'spellCheck',
		category: 'format',
	},
	{
		labelKey: 'pptx.review.language',
		command: 'review.language',
		icon: 'globe',
		category: 'format',
	},
	{
		labelKey: 'pptx.review.accessibilityCheck',
		command: 'review.accessibility',
		icon: 'shieldCheck',
		category: 'view',
	},
	{
		labelKey: 'pptx.ribbon.link',
		command: 'insert.link',
		icon: 'link',
		category: 'insert',
	},
] as const;

/**
 * Static catalogue of searchable commands: the hand-picked ones, then every command on the
 * fixed ribbon tabs (`ribbon:<control id>`, run by the shared title bar on the ribbon itself).
 */
export const COMMAND_SEARCH_ENTRIES: readonly CommandSearchEntry[] = [
	...CURATED_COMMAND_SEARCH_ENTRIES,
	...RIBBON_COMMAND_SEARCH_ENTRIES,
];

/** The most results the search list shows, as PowerPoint's Tell me does. */
export const COMMAND_SEARCH_LIMIT = 10;

/** The text a search entry shows: its translation, or the catalogue label when it has none. */
export function commandSearchLabel(
	entry: CommandSearchEntry,
	resolveLabel: (key: string) => string,
): string {
	const translated = entry.labelKey ? resolveLabel(entry.labelKey) : '';
	const label =
		translated && translated !== entry.labelKey ? translated : (entry.label ?? translated);
	// A field caption ("Duration:") reads as a command without its colon.
	const trimmed = label.trimEnd();
	return /[:：]$/u.test(trimmed) ? trimmed.slice(0, -1).trimEnd() : label;
}

/** Each query word with the words it also finds (`picture` finds "Image"). */
function queryWords(query: string): string[][] {
	return query
		.toLowerCase()
		.split(/\s+/u)
		.filter(Boolean)
		.map((word) => [word, ...(COMMAND_SEARCH_SYNONYMS[word] ?? [])]);
}

/**
 * Filter the command catalogue by a search query. Every word of the query must appear in the
 * resolved label, the command's search terms or the tab and group it sits in (with synonyms:
 * "picture" finds "Insert Image"); exact and leading label matches rank first, a label found
 * twice is shown once, and at most `limit` results come back. The `resolveLabel` callback is
 * provided by the binding to translate the key into the current locale's text.
 */
export function filterCommands(
	query: string,
	resolveLabel: (key: string) => string,
	entries: readonly CommandSearchEntry[] = COMMAND_SEARCH_ENTRIES,
	limit = COMMAND_SEARCH_LIMIT,
): CommandSearchEntry[] {
	const phrase = query.trim().toLowerCase();
	if (!phrase) {
		return [];
	}
	const words = queryWords(phrase);
	const scored: { entry: CommandSearchEntry; score: number; index: number; label: string }[] = [];
	entries.forEach((entry, index) => {
		const label = commandSearchLabel(entry, resolveLabel).toLowerCase();
		const [tabKey, group] = entry.location ?? ['', ''];
		const tab = tabKey ? resolveLabel(tabKey).toLowerCase() : '';
		const terms = [...(entry.keywords ?? []), ...(COMMAND_SEARCH_KEYWORDS[entry.command] ?? [])];
		const haystack = [label, tab, group.toLowerCase(), ...terms].join(' | ');
		if (!words.every((alternatives) => alternatives.some((word) => haystack.includes(word)))) {
			return;
		}
		const inLabel = words.every((alternatives) => alternatives.some((w) => label.includes(w)));
		const score =
			label === phrase
				? 0
				: label.startsWith(phrase)
					? 1
					: label.includes(phrase)
						? 2
						: inLabel
							? 3
							: 4;
		scored.push({ entry, score, index, label });
	});
	scored.sort((a, b) => a.score - b.score || a.index - b.index);
	const seen = new Set<string>();
	const results: CommandSearchEntry[] = [];
	for (const { entry, label } of scored) {
		if (seen.has(label)) {
			continue;
		}
		seen.add(label);
		results.push(entry);
		if (results.length >= limit) {
			break;
		}
	}
	return results;
}
