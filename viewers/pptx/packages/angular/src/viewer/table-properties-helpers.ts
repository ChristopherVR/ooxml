import { PATTERN_OPTIONS } from 'ooxml-ui/pptx';
/**
 * table-properties-helpers.ts: pure helpers for the table properties inspector.
 *
 * The small immutable transforms behind the Angular port of the React
 * `TablePropertiesPanel` / `TableCellAdvancedFill`.
 * Table quick-style preset application (`applyTableStylePreset`) and
 * column-width redistribution / "distribute evenly" one-liners live in
 * `pptx-viewer-shared`'s `render/table-style-presets.ts` and
 * `render/table-resize.ts` (imported from `../internal/shared`) so every
 * binding shares one copy of that logic.
 *
 * No Angular imports, so they are unit-testable with plain vitest.
 */
/** Default row height (px) used when a row has no explicit height. */
export const DEFAULT_TABLE_ROW_HEIGHT = 32;

// ── Pattern fill presets ─────────────────────────────────────────────────────

/**
 * Preset a pattern fill falls back to when the cell carries none.
 *
 * Matches the reference binding, and the value the panel seeds when the fill
 * mode is switched to "pattern".
 */
export const DEFAULT_PATTERN_FILL_PRESET = 'ltDnDiag';

/**
 * The presets the pattern picker offers for a cell currently set to `current`.
 *
 * WHY this is not just `PATTERN_OPTIONS`: that list is the first 20 of the 56
 * OOXML presets, and the fallback preset (`ltDnDiag`, index 27) is not among
 * them. A cell carrying any preset outside the slice therefore rendered a
 * `<select>` whose value matched no `<option>`, so the browser displayed the
 * first entry instead and the very next interaction silently rewrote a fill the
 * user never touched. Appending the current preset when it is off-list keeps it
 * representable without changing the catalogue the picker offers.
 */
export function patternPresetOptions(current: string | undefined): readonly string[] {
	const preset = current ?? DEFAULT_PATTERN_FILL_PRESET;
	const offered = PATTERN_OPTIONS as readonly string[];
	return offered.includes(preset) ? offered : [...offered, preset];
}
