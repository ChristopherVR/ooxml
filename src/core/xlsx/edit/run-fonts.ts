import type { Font, RichTextRun } from '../model';

/** Applies only the requested font properties, clearing keys set to undefined. */
export function patchFont(font: Font, change: Partial<Font>): Font {
	const next = { ...font, ...change };
	for (const key of Object.keys(next) as (keyof Font)[])
		if (next[key] === undefined) delete next[key];
	return next;
}

/** A run with no properties already inherits the change from its cell. Other runs own their fonts. */
export function patchRunFonts(
	runs: readonly RichTextRun[],
	change: Partial<Font>,
	defaultSize: number | undefined,
): RichTextRun[] {
	return runs.map((run) => {
		if (!run.font) return run;
		const font = patchFont(run.font, change);
		// Excel treats an empty rPr (including one with only cleared flags) as inherited.
		// Keep the run's effective size so unrelated cell properties cannot leak in on reopen.
		if (!Object.values(font).some(Boolean)) font.size = defaultSize ?? 11;
		return { ...run, font };
	});
}
