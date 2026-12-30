import type { StHighlightColor } from '../docx/generated/wml-simple-types';
import type { TextRun } from '../docx/model';
import { loadDocx } from '../docx/parse';
import { docxBodyParagraphs } from './docx';

/** Headless Word character formatting of runs, shared by MCP and other adapters. */

/**
 * Direct character formatting to set on runs: a value sets it, `null` removes it so the run
 * takes it from its styles again, and a property left out stays as it is.
 */
export interface DocxRunFormat {
	bold?: boolean | null | undefined;
	italic?: boolean | null | undefined;
	/** Single underline, or none (`false`). */
	underline?: boolean | null | undefined;
	caps?: boolean | null | undefined;
	smallCaps?: boolean | null | undefined;
	/** A Word highlight color name such as `yellow`, or `none`. */
	highlight?: StHighlightColor | null | undefined;
	/** The shading fill behind the text, `RRGGBB` with or without `#`. */
	shading?: string | null | undefined;
	/** The text color, `RRGGBB` with or without `#`, or `auto`. */
	color?: string | null | undefined;
	/** The font of Latin text (`w:rFonts` ascii and hAnsi). */
	font?: string | null | undefined;
	/** The size in points, in half points from 1 to 1638. */
	size?: number | null | undefined;
}

export interface DocxRunFormatting {
	paragraphId: string;
	runIndex: number;
	/** The last run formatted (inclusive); by default only `runIndex`. */
	lastRunIndex?: number | undefined;
	set: DocxRunFormat;
}

const HEX = /^#?[0-9a-f]{6}$/iu;
const rgb = (value: string, name: string): `#${string}` => {
	if (!HEX.test(value)) throw new Error(`${name} must be a color as RRGGBB`);
	return `#${value.replace('#', '').toUpperCase()}`;
};

/** Sets `key` to `value`, or removes it for `null`; `undefined` leaves it. */
function put<K extends keyof TextRun>(run: TextRun, key: K, value: TextRun[K] | null | undefined) {
	if (value === null) delete run[key];
	else if (value !== undefined) run[key] = value;
}

/** Applies `set` to one run; the properties that would override it go with it. */
export function applyDocxRunFormat(run: TextRun, set: DocxRunFormat): void {
	put(run, 'bold', set.bold);
	put(run, 'italic', set.italic);
	put(run, 'caps', set.caps);
	put(run, 'smallCaps', set.smallCaps);
	put(run, 'highlight', set.highlight);
	if (set.underline !== undefined) {
		put(run, 'underline', set.underline);
		delete run.underlineStyle;
	}
	if (set.shading !== undefined) {
		put(run, 'shadingFill', set.shading === null ? null : rgb(set.shading, 'shading'));
		delete run.shadingThemeFill;
	}
	if (set.color !== undefined) {
		const color = set.color === null || set.color === 'auto' ? set.color : rgb(set.color, 'color');
		put(run, 'color', color);
		// A theme color wins over the RGB one.
		delete run.colorTheme;
	}
	if (set.font !== undefined) {
		put(run, 'fontFamily', set.font);
		delete run.fontFamilyHAnsi;
		delete run.fontHAnsiInherited;
		if (run.fontTheme) {
			// A theme font wins over the named one for the scripts it names.
			const { ascii: _ascii, hAnsi: _hAnsi, ...rest } = run.fontTheme;
			if (Object.keys(rest).length) run.fontTheme = rest;
			else delete run.fontTheme;
		}
	}
	if (set.size !== undefined) put(run, 'fontSize', set.size);
}

/**
 * Sets or removes direct character formatting on runs `runIndex` to `lastRunIndex` of a
 * paragraph of the body or of its tables: text runs, field result runs and the field's markers
 * alike, so a field's result can be formatted where it is.
 */
export async function setDocxRunFormat(bytes: Uint8Array, formatting: DocxRunFormatting) {
	const { paragraphId, runIndex, lastRunIndex = runIndex, set } = formatting;
	if (!Object.values(set).some((value) => value !== undefined))
		throw new Error('Give at least one property to set or remove');
	if (set.size != null && !(Number.isInteger(set.size * 2) && set.size >= 1 && set.size <= 1638))
		throw new Error('size must be in half points from 1 to 1638');
	if (set.font != null && !set.font.trim()) throw new Error('font must name a font');
	const loaded = await loadDocx(bytes);
	const { model } = loaded;
	if (model.trackChanges)
		throw new Error('Track Changes is on in this document: this edit would not be tracked');
	const paragraph = docxBodyParagraphs(model).find((item) => item.id === paragraphId);
	const runs = paragraph?.runs.slice(runIndex, lastRunIndex + 1) ?? [];
	if (!paragraph || lastRunIndex < runIndex || lastRunIndex >= paragraph.runs.length)
		throw new Error('Paragraph or runs do not exist');
	for (const run of runs) applyDocxRunFormat(run, set);
	return { bytes: await loaded.save(), warnings: model.warnings };
}
