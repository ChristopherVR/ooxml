/**
 * Which `TextStyle` keys belong to the text BODY and which to a RUN.
 *
 * `TextStyle` is one bag for three OOXML levels (`a:bodyPr`, `a:pPr`, `a:rPr`).
 * The block builder (`text-block-style.ts`, `text-body-layout.ts`) reads the
 * body-level keys from `element.textStyle` only; a run's style never carries
 * them anywhere the renderer looks. So when an inline selection is active and
 * a binding routes the WHOLE update through the selected runs, an Increase
 * Indent (`paragraphMarginLeft`) or a vertical-alignment change lands on run
 * styles nobody reads and nothing happens on screen.
 *
 * `splitTextStyleUpdate` partitions an update so a binding can merge the body
 * half into `element.textStyle` regardless of selection and scope only the
 * run half to the selected characters. `reconcileDecorationFlags` keeps the
 * body-level decoration honest after a run-scoped edit, so the block's CSS
 * `text-decoration` cannot keep painting underline over a run that was just
 * un-underlined.
 */

import type { PptxElement, TextSegment, TextStyle } from '../../core/types';
import { hasTextProperties } from '../../core/types';

import type { TextDecorationFlag } from './text-content-style';
import { isContentSegment } from './text-content-style';
import { isParagraphSeparatorSegment } from './text-segment-paragraph-break';

/**
 * Keys read from `element.textStyle` only: `a:bodyPr` attributes, the text
 * warp / 3D scene, autofit, and the paragraph geometry the block builder
 * folds in as the body-wide fallback (indent, margins, spacing).
 */
export const BODY_TEXT_STYLE_KEYS: ReadonlySet<keyof TextStyle> = new Set<keyof TextStyle>([
	// autofit (`a:normAutofit` / `a:spAutoFit`)
	'autoFit',
	'autoFitMode',
	'autoFitFontScale',
	'autoFitLineSpacingReduction',
	// `a:bodyPr` anchoring, direction, rotation
	'vAlign',
	'anchorCenter',
	'textDirection',
	'textBodyRotation',
	'upright',
	// `a:bodyPr` columns, overflow, wrap
	'columnCount',
	'columnSpacing',
	'rtlColumns',
	'hOverflow',
	'vertOverflow',
	'textWrap',
	// `a:bodyPr` insets
	'bodyInsetLeft',
	'bodyInsetTop',
	'bodyInsetRight',
	'bodyInsetBottom',
	// paragraph geometry the block applies body-wide
	'paragraphMarginLeft',
	'paragraphMarginRight',
	'paragraphIndent',
	'paragraphSpacingBefore',
	'paragraphSpacingAfter',
	'lineSpacing',
	'lineSpacingExactPt',
	'tabStops',
	'defaultTabSize',
	'eaLineBreak',
	'latinLineBreak',
	'fontAlignment',
	'hangingPunctuation',
	// `a:bodyPr` flags
	'spaceFirstLastParagraph',
	'fromWordArt',
	'forceAntiAlias',
	'compatibleLineSpacing',
	// warp and 3D scene on the body
	'textWarpPreset',
	'textWarpAdj',
	'textWarpAdj2',
	'text3d',
	'textBodyScene3d',
	'textBodyScene3dXml',
	'flatText',
	'bodyPropertiesExtLstXml',
]);

/** Whether `key` is read from the element body rather than a run. */
export function isBodyTextStyleKey(key: string): boolean {
	return BODY_TEXT_STYLE_KEYS.has(key as keyof TextStyle);
}

/** An update partitioned by the level the renderer reads each key from. */
export interface TextStyleUpdateSplit {
	/** Keys to merge into `element.textStyle` regardless of any selection. */
	body: Partial<TextStyle>;
	/** Keys to scope to the selected runs (or every run without a selection). */
	run: Partial<TextStyle>;
}

/** Partition `updates` into its body-level and run-level halves. Keys set to `undefined` (clears) are kept. */
export function splitTextStyleUpdate(updates: Partial<TextStyle>): TextStyleUpdateSplit {
	const body: Record<string, unknown> = {};
	const run: Record<string, unknown> = {};
	for (const [key, value] of Object.entries(updates)) {
		(isBodyTextStyleKey(key) ? body : run)[key] = value;
	}
	return { body: body as Partial<TextStyle>, run: run as Partial<TextStyle> };
}

/**
 * Recompute the body-level value of each `flag` from the runs after a
 * run-scoped edit: `true` only when every content run is effectively on;
 * otherwise the body flag is dropped, and any run that was only inheriting it
 * gets it written explicitly so its own look does not change.
 */
export function reconcileDecorationFlags(
	segments: readonly TextSegment[],
	textStyle: TextStyle | undefined,
	flags: readonly TextDecorationFlag[],
): { textStyle: TextStyle; textSegments: TextSegment[] } {
	const nextStyle: TextStyle = { ...(textStyle ?? {}) };
	let nextSegments: TextSegment[] = [...segments];
	for (const flag of flags) {
		const body = nextStyle[flag] ?? false;
		const content = nextSegments.filter(isContentSegment);
		if (content.length === 0) {
			continue;
		}
		if (content.every((segment) => segment.style?.[flag] ?? body)) {
			nextStyle[flag] = true;
			continue;
		}
		if (!body) {
			continue;
		}
		delete nextStyle[flag];
		nextSegments = nextSegments.map((segment) =>
			isContentSegment(segment) && segment.style?.[flag] === undefined
				? { ...segment, style: { ...segment.style, [flag]: true } }
				: segment,
		);
	}
	return { textStyle: nextStyle, textSegments: nextSegments };
}

/** `a:lnSpc` holds one of a percentage or an exact size, never both. */
const LINE_SPACING_TWIN: Partial<Record<keyof TextStyle, keyof TextStyle>> = {
	lineSpacing: 'lineSpacingExactPt',
	lineSpacingExactPt: 'lineSpacing',
};

/**
 * Clear the other line-spacing mode when an update sets one. Without this a
 * multiplier applied over an authored `a:spcPts` keeps the exact size, which
 * the renderer prefers, so the edit shows nothing.
 */
export function withExclusiveLineSpacing(updates: Partial<TextStyle>): Partial<TextStyle> {
	const next: Partial<TextStyle> = { ...updates };
	for (const key of Object.keys(updates) as (keyof TextStyle)[]) {
		const twin = LINE_SPACING_TWIN[key];
		if (twin && updates[key] !== undefined && !(twin in updates)) {
			next[twin] = undefined;
		}
	}
	return next;
}

/** The `a:pPr` members of `TextStyle`: what a paragraph can declare for itself. */
const PARAGRAPH_TEXT_STYLE_KEYS: ReadonlySet<keyof TextStyle> = new Set<keyof TextStyle>([
	'align',
	'rtl',
	'paragraphMarginLeft',
	'paragraphMarginRight',
	'paragraphIndent',
	'paragraphSpacingBefore',
	'paragraphSpacingAfter',
	'lineSpacing',
	'lineSpacingExactPt',
	'tabStops',
	'defaultTabSize',
	'eaLineBreak',
	'latinLineBreak',
	'fontAlignment',
	'hangingPunctuation',
]);

const isParagraphKey = (key: string): key is keyof TextStyle =>
	PARAGRAPH_TEXT_STYLE_KEYS.has(key as keyof TextStyle);

/** Partition `updates` into its paragraph properties and everything else. Clears are kept. */
export function splitParagraphUpdate(updates: Partial<TextStyle>): {
	paragraph: Partial<TextStyle>;
	rest: Partial<TextStyle>;
} {
	const pick = (wanted: boolean): Partial<TextStyle> =>
		Object.fromEntries(Object.entries(updates).filter(([key]) => isParagraphKey(key) === wanted));
	return { paragraph: pick(true), rest: pick(false) };
}

/** Whether `segments[index]` opens a paragraph, so it carries that paragraph's own properties. */
function opensParagraph(segments: readonly TextSegment[], index: number): boolean {
	const previous = segments[index - 1];
	return !previous || isParagraphSeparatorSegment(previous);
}

/** `own` with each of `keys` set to its value in `updates`; a key cleared there is dropped. */
function withParagraphKeys(
	own: TextStyle | undefined,
	updates: Partial<TextStyle>,
	keys: readonly (keyof TextStyle)[],
): TextStyle {
	const next: TextStyle = { ...own };
	for (const key of keys) {
		if (updates[key] === undefined) {
			delete next[key];
		} else {
			Object.assign(next, { [key]: updates[key] });
		}
	}
	return next;
}

/**
 * What a paragraph without properties of its own has to declare along with its first one, or with
 * its first outline level: a paragraph that declares anything is saved with exactly that, so the
 * body's values would be lost. Undefined for text from a file, which goes on inheriting there. A
 * nested paragraph (`level` above 0) keeps the indent of its level.
 */
export function paragraphPropertiesFromBody(
	bodyStyle: TextStyle | undefined,
	level = 0,
): TextStyle | undefined {
	if (!bodyStyle || bodyStyle.resolvedParagraphGeometry) {
		return undefined;
	}
	const keys = Object.keys(bodyStyle)
		.filter(isParagraphKey)
		.filter((key) => level === 0 || (key !== 'paragraphMarginLeft' && key !== 'paragraphIndent'));
	const shown = withParagraphKeys(undefined, bodyStyle, keys);
	return Object.keys(shown).length > 0 ? shown : undefined;
}

/**
 * Apply a body-wide paragraph update over each paragraph's own `a:pPr`.
 *
 * A paragraph's authored properties (`segment.paragraphProperties`) win over
 * `element.textStyle` both on screen and on save, so an element-wide alignment,
 * line spacing or indent change is lost on any paragraph that declares its
 * own. And a paragraph that declares any property (or sits at a nested level)
 * is saved with exactly what it declares, so a key it lacks has to be written
 * too, or the edit is dropped from the file. A plain top-level paragraph takes
 * the body's value and stays unchanged.
 * When parsed inheritance is available, an explicit line-spacing edit overrides
 * a conflicting inherited value on the paragraph's first segment. Equal body
 * values still represent an edit, so comparing against the body baseline cannot
 * determine authoring intent. The inheritance snapshot itself stays unchanged.
 * Pass `updates` through {@link withExclusiveLineSpacing} first.
 */
export function overrideParagraphProperties(
	segments: readonly TextSegment[],
	updates: Partial<TextStyle>,
	inheritedSpacing?: TextStyle['inheritedParagraphSpacing'],
): TextSegment[] {
	const keys = Object.keys(updates).filter(isParagraphKey);
	if (keys.length === 0) {
		return [...segments];
	}
	return segments.map((segment, index) => {
		const own = segment.paragraphProperties;
		const opens = opensParagraph(segments, index);
		const inherited = opens ? inheritedSpacing?.[segment.paragraphLevel ?? 0] : undefined;
		const pinned = keys.filter(
			(key) =>
				(key === 'lineSpacing' || key === 'lineSpacingExactPt') &&
				updates[key] !== undefined &&
				inherited &&
				(inherited.lineSpacing !== undefined || inherited.lineSpacingExactPt !== undefined) &&
				(inherited[key] !== updates[key] ||
					(LINE_SPACING_TWIN[key] !== undefined &&
						inherited[LINE_SPACING_TWIN[key]!] !== undefined)),
		);
		const savesOnlyDeclared = own !== undefined || (opens && (segment.paragraphLevel ?? 0) > 0);
		const declared = keys.filter((key) => {
			const twin = LINE_SPACING_TWIN[key];
			return (
				(savesOnlyDeclared && (updates[key] !== undefined || (own && key in own))) ||
				pinned.includes(key) ||
				(twin !== undefined && pinned.includes(twin))
			);
		});
		return declared.length === 0
			? segment
			: { ...segment, paragraphProperties: withParagraphKeys(own, updates, declared) };
	});
}

/**
 * Apply the paragraph members of `updates` to the paragraphs that
 * `firstIndex`..`lastIndex` touch, leaving the others alone: what PowerPoint
 * does with a paragraph format while some text is selected. A loaded paragraph
 * gains only the keys in `updates`: what the body shows is resolved, partly
 * from other paragraphs, and the rest goes on inheriting from the file. Text
 * that never came from a file has only the body style to say how it looks, and
 * a paragraph that declares something is saved with exactly that, so there the
 * first declaration takes the body's values along.
 */
export function applyToSelectedParagraphs(
	segments: readonly TextSegment[],
	firstIndex: number,
	lastIndex: number,
	updates: Partial<TextStyle>,
	bodyStyle: TextStyle | undefined,
): TextSegment[] {
	const keys = Object.keys(updates).filter(isParagraphKey);
	// The renderer reads alignment and direction from the runs too, the rest from the paragraph.
	const runKeys = keys.filter((key) => key === 'align' || key === 'rtl');
	let first = firstIndex;
	while (first > 0 && !opensParagraph(segments, first)) {
		first -= 1;
	}
	let last = lastIndex;
	while (last + 1 < segments.length && !opensParagraph(segments, last + 1)) {
		last += 1;
	}
	const shown = paragraphPropertiesFromBody(bodyStyle);
	return segments.map((segment, index) => {
		if (index < first || index > last) {
			return segment;
		}
		const styled = { ...segment, style: withParagraphKeys(segment.style, updates, runKeys) };
		const opens = opensParagraph(segments, index);
		if (!opens && !segment.paragraphProperties) {
			return styled;
		}
		const own = segment.paragraphProperties ?? (segment.paragraphLevel ? undefined : shown);
		return { ...styled, paragraphProperties: withParagraphKeys(own, updates, keys) };
	});
}

/** The parts of a text element below its body style that a paragraph update rewrites. */
export interface ParagraphLevelPatch {
	textSegments?: TextSegment[] | undefined;
	paragraphIndents?: { marginLeft?: number | undefined; indent?: number | undefined }[] | undefined;
}

/**
 * The per-paragraph indents with an element-wide indent applied. The renderer
 * reads these instead of `textStyle` once a body has any
 * (`text-block-style.ts`), so without this an indent change only shows after
 * a save and reload. Empty when there is nothing to rewrite.
 */
export function overrideParagraphIndents(
	element: PptxElement,
	updates: Partial<TextStyle>,
): Pick<ParagraphLevelPatch, 'paragraphIndents'> {
	const { paragraphMarginLeft, paragraphIndent } = updates;
	if (
		!hasTextProperties(element) ||
		!element.paragraphIndents ||
		(paragraphMarginLeft === undefined && paragraphIndent === undefined)
	) {
		return {};
	}
	return {
		paragraphIndents: element.paragraphIndents.map((entry) => ({
			...entry,
			...(paragraphMarginLeft === undefined ? {} : { marginLeft: paragraphMarginLeft }),
			...(paragraphIndent === undefined ? {} : { indent: paragraphIndent }),
		})),
	};
}

/** Segment indexes of the first and last paragraph a caret or selection touches. */
export interface ParagraphRange {
	first: number;
	last: number;
}

/** Whether no paragraph of `segments` lies outside `range`. */
export function coversEveryParagraph(
	segments: readonly TextSegment[],
	range: ParagraphRange,
): boolean {
	// The index past the end opens the empty paragraph that a final break leaves.
	for (let index = 1; index <= segments.length; index++) {
		const outside = index <= range.first || index > range.last;
		if (outside && opensParagraph(segments, index)) {
			return false;
		}
	}
	return true;
}

/**
 * The per-paragraph indents with an indent applied to the paragraphs that `firstIndex`..`lastIndex`
 * of `segments` touch. None are needed where neither the element nor its body has an indent yet:
 * the paragraph's own properties say it. The renderer stops reading the body's indent once the array
 * is there, so it then gets an entry for every paragraph, the untouched ones as they show now.
 */
export function overrideSelectedParagraphIndents(
	element: PptxElement,
	segments: readonly TextSegment[],
	firstIndex: number,
	lastIndex: number,
	updates: Partial<TextStyle>,
): Pick<ParagraphLevelPatch, 'paragraphIndents'> {
	const changesMargin = 'paragraphMarginLeft' in updates;
	const changesIndent = 'paragraphIndent' in updates;
	if (!hasTextProperties(element) || (!changesMargin && !changesIndent)) {
		return {};
	}
	const { paragraphIndents: current, textStyle } = element;
	if (!current?.length && !textStyle?.paragraphMarginLeft && !textStyle?.paragraphIndent) {
		return {};
	}
	const starts = segments.flatMap((_segment, index) =>
		opensParagraph(segments, index) ? [index] : [],
	);
	const paragraphIndents = starts.map((start, paragraph) => {
		const own = segments[start]?.paragraphProperties;
		const entry = current?.length
			? { ...current[paragraph] }
			: {
					marginLeft: own?.paragraphMarginLeft ?? textStyle?.paragraphMarginLeft,
					indent: own?.paragraphIndent ?? textStyle?.paragraphIndent,
				};
		const end = (starts[paragraph + 1] ?? segments.length) - 1;
		if (end < firstIndex || start > lastIndex) {
			return entry;
		}
		return {
			...entry,
			...(changesMargin ? { marginLeft: updates.paragraphMarginLeft } : {}),
			...(changesIndent ? { indent: updates.paragraphIndent } : {}),
		};
	});
	return { paragraphIndents: [...paragraphIndents, ...(current ?? []).slice(starts.length)] };
}

/**
 * The paragraph-level half of an element-wide text-style patch: the segments
 * whose own `a:pPr` had to change and the rewritten indents. Empty when
 * nothing below the body changes, so a plain body edit does not resend every
 * segment. Pass `updates` through {@link withExclusiveLineSpacing} first.
 */
export function paragraphOverridePatch(
	element: PptxElement,
	updates: Partial<TextStyle>,
): ParagraphLevelPatch {
	const current = hasTextProperties(element) ? element.textSegments : undefined;
	const overridden =
		current &&
		overrideParagraphProperties(
			current,
			updates,
			hasTextProperties(element) ? element.textStyle?.inheritedParagraphSpacing : undefined,
		);
	const changed = overridden?.some((segment, index) => segment !== current?.[index]);
	return {
		...(changed ? { textSegments: overridden } : {}),
		...overrideParagraphIndents(element, updates),
	};
}
