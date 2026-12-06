// How Word carries the edges of a named range through an edit, measured with its COM automation
// (Selection.TypeText, Delete, TypeParagraph, Cut and Paste at the edges of a bookmark and of a
// comment's scope). Both kinds are deleted with the last of their text, undo brings them back,
// and a paragraph split or join carries each edge with the text beside it. The editor follows this
// table: bookmarks move with `anchorMappingPlugin` (ui/anchor-mapping.ts); comments are marks
// whose `inclusive` comes from it, deleted and copied by `commentLifecyclePlugin`.

/** What an edit at or around a range does to it. */
export interface RangeRules {
	/** Text typed exactly at the range's start goes into it. */
	startTakesTyping: boolean;
	/** Text typed exactly at the range's end goes into it. */
	endTakesTyping: boolean;
	/**
	 * Pasted text that holds the whole range: `copy` makes a new range (a comment with a copy of
	 * its thread) unless the range is still in the document only there; `cut` brings back a range
	 * the text was cut with, and never copies one (a bookmark's name is unique).
	 */
	paste: 'copy' | 'cut';
}

export const RANGE_RULES = {
	bookmark: { startTakesTyping: true, endTakesTyping: false, paste: 'cut' },
	comment: { startTakesTyping: false, endTakesTyping: false, paste: 'copy' },
} as const satisfies Record<string, RangeRules>;

/**
 * The side of an insertion at an edge the edge keeps to: -1 stays before it, 1 goes after it (a
 * ProseMirror `StepMap.map` association).
 */
export function edgeAssoc(rules: RangeRules, edge: 'start' | 'end'): -1 | 1 {
	if (edge === 'start') return rules.startTakesTyping ? -1 : 1;
	return rules.endTakesTyping ? 1 : -1;
}
