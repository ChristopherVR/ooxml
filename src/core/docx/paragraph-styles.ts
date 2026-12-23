import { readStyleMetadata } from './style-metadata';
import { parsePercentageShading } from './percentage-shading';
import type {
	Paragraph,
	ParagraphFormatting,
	ParagraphFrame,
	ParagraphStyleCatalog,
	ParagraphStyleDefinition,
} from './model';
import {
	isStHAnchor,
	isStHeightRule,
	isStVAnchor,
	isStWrap,
	isStXAlign,
	isStYAlign,
} from './generated/wml-simple-types';
import { children, first, getW, parseXml, type XmlElement } from './xml';
import {
	cachedResolver,
	chainResolver,
	appliedStyleId,
	defaultStyleId,
	inheritanceCycleEntries,
	mergeDefined,
} from './style-inheritance';
import { mergeTabStops, parseTabStops } from './tab-stops';
import {
	parseParagraphBorders,
	parseParagraphShadingFill,
	parseShadingThemeFill,
} from './table-borders';
import { alignFromJustification, parseJustification } from './paragraph-alignment';
import { definedProps } from './defined-props';
import { twips } from './units';
import {
	onOffElement,
	parseInteger,
	parseOnOff,
	parseSignedTwips,
	parseTwips,
} from './simple-types';

const signedTwipValue = parseSignedTwips;
const twipValue = parseTwips;
const enabled = onOffElement;

/** Pagination toggles whose element names match their model keys. */
export const PAGINATION_KEYS = [
	'keepNext',
	'keepLines',
	'widowControl',
	'contextualSpacing',
	'suppressLineNumbers',
] as const;

/** East Asian typography toggles (`w:kinsoku`...); read-only, kept in the source XML on save. */
export const EAST_ASIAN_TYPOGRAPHY_KEYS = [
	'kinsoku',
	'wordWrap',
	'autoSpaceDE',
	'autoSpaceDN',
	'overflowPunct',
	'snapToGrid',
] as const;

/** `w:outlineLvl` as a 1-9 level (0 for body text, `w:val="9"`); undefined when absent or invalid. */
export function parseOutlineLevel(element: XmlElement | undefined): number | undefined {
	const raw = getW(element, 'val');
	if (raw === undefined) return undefined;
	const value = Number(raw);
	if (!Number.isInteger(value) || value < 0 || value > 9) return undefined;
	return value === 9 ? 0 : value + 1;
}

/** Non-drop-cap `w:framePr` text frame properties; returns undefined for drop caps or empty elements. */
export function parseFrameProperties(element: XmlElement | undefined): ParagraphFrame | undefined {
	if (!element) return undefined;
	const dropCap = getW(element, 'dropCap');
	if (dropCap === 'drop' || dropCap === 'margin') return undefined;
	const frame: ParagraphFrame = {};
	const widthTwips = twipValue(getW(element, 'w'));
	const heightTwips = twipValue(getW(element, 'h'));
	const heightRule = getW(element, 'hRule');
	const xTwips = signedTwipValue(getW(element, 'x'));
	const yTwips = signedTwipValue(getW(element, 'y'));
	const xAlign = getW(element, 'xAlign');
	const yAlign = getW(element, 'yAlign');
	const hAnchor = getW(element, 'hAnchor');
	const vAnchor = getW(element, 'vAnchor');
	const hSpaceTwips = twipValue(getW(element, 'hSpace'));
	const vSpaceTwips = twipValue(getW(element, 'vSpace'));
	const wrap = getW(element, 'wrap');
	if (widthTwips !== undefined) frame.widthTwips = widthTwips;
	if (heightTwips !== undefined) frame.heightTwips = heightTwips;
	if (isStHeightRule(heightRule)) frame.heightRule = heightRule;
	if (xTwips !== undefined) frame.xTwips = xTwips;
	if (yTwips !== undefined) frame.yTwips = yTwips;
	if (isStXAlign(xAlign)) frame.xAlign = xAlign;
	if (isStYAlign(yAlign)) frame.yAlign = yAlign;
	if (isStHAnchor(hAnchor)) frame.hAnchor = hAnchor;
	if (isStVAnchor(vAnchor)) frame.vAnchor = vAnchor;
	if (hSpaceTwips !== undefined) frame.hSpaceTwips = hSpaceTwips;
	if (vSpaceTwips !== undefined) frame.vSpaceTwips = vSpaceTwips;
	if (isStWrap(wrap)) frame.wrap = wrap;
	return Object.keys(frame).length > 0 ? frame : undefined;
}

/** Parses `w:pPr` formatting (shared by styles, docDefaults and direct paragraph properties). */
export function parseFormatting(pPr: XmlElement | undefined): ParagraphFormatting {
	const result: ParagraphFormatting = {};
	const { align, justification } = parseJustification(pPr);
	if (justification) result.justification = justification;
	if (align) result.align = align;
	const bidi = enabled(first(pPr, 'bidi'));
	if (bidi !== undefined) result.direction = bidi ? 'rtl' : 'ltr';
	const pageBreakBefore = enabled(first(pPr, 'pageBreakBefore'));
	if (pageBreakBefore !== undefined) result.pageBreakBefore = pageBreakBefore;
	for (const key of [...PAGINATION_KEYS, ...EAST_ASIAN_TYPOGRAPHY_KEYS]) {
		const value = enabled(first(pPr, key));
		if (value !== undefined) result[key] = value;
	}
	const suppressAutoHyphens = enabled(first(pPr, 'suppressAutoHyphens'));
	if (suppressAutoHyphens !== undefined) result.suppressAutoHyphens = suppressAutoHyphens;
	const outline = parseOutlineLevel(first(pPr, 'outlineLvl'));
	if (outline !== undefined) result.outlineLevel = outline;
	const frame = parseFrameProperties(first(pPr, 'framePr'));
	if (frame) result.frame = frame;
	const borders = parseParagraphBorders(first(pPr, 'pBdr'));
	if (borders) result.borders = borders;
	const shadingElement = first(pPr, 'shd');
	const shading = parseParagraphShadingFill(shadingElement);
	const pattern = parsePercentageShading(shadingElement);
	if (pattern) result.percentageShading = pattern;
	if (shading) result.shadingFill = shading;
	const themeFill = parseShadingThemeFill(shadingElement);
	if (themeFill) result.shadingThemeFill = themeFill;
	const tabStops = parseTabStops(first(pPr, 'tabs'));
	if (tabStops.length) result.tabStops = tabStops;
	const spacing = first(pPr, 'spacing');
	const before = twipValue(getW(spacing, 'before'));
	const after = twipValue(getW(spacing, 'after'));
	const line = signedTwipValue(getW(spacing, 'line'));
	if (before !== undefined) result.spacingBeforeTwips = before;
	if (after !== undefined) result.spacingAfterTwips = after;
	const beforeAuto = parseOnOff(getW(spacing, 'beforeAutospacing'));
	const afterAuto = parseOnOff(getW(spacing, 'afterAutospacing'));
	if (beforeAuto !== undefined) result.spacingBeforeAuto = beforeAuto;
	if (afterAuto !== undefined) result.spacingAfterAuto = afterAuto;
	if (line !== undefined) result.lineSpacingTwips = line;
	const rule = getW(spacing, 'lineRule');
	if (rule === 'auto' || rule === 'exact' || rule === 'atLeast') result.lineSpacingRule = rule;
	else if (line !== undefined) result.lineSpacingRule = 'auto';
	const ind = first(pPr, 'ind');
	for (const [xml, key] of [
		['left', 'indentLeftTwips'],
		['right', 'indentRightTwips'],
		['start', 'indentStartTwips'],
		['end', 'indentEndTwips'],
	] as const) {
		const value = signedTwipValue(getW(ind, xml));
		if (value !== undefined) result[key] = value;
	}
	for (const [xml, key] of [
		['firstLine', 'firstLineTwips'],
		['hanging', 'hangingTwips'],
	] as const) {
		const value = twipValue(getW(ind, xml));
		if (value !== undefined) result[key] = value;
	}
	return result;
}

function parseStyleNumbering(
	pPr: XmlElement | undefined,
): { numId: number; level: number } | undefined {
	const numPr = first(pPr, 'numPr');
	if (!numPr) return undefined;
	const numId = parseInteger(getW(first(numPr, 'numId'), 'val'));
	if (numId === undefined) return undefined;
	return { numId, level: listLevel(numPr) };
}

export function parseParagraphStyleCatalog(xml: string | XmlElement): ParagraphStyleCatalog {
	const root = typeof xml === 'string' ? parseXml(xml).documentElement : xml;
	const documentDefaults = first(root, 'docDefaults');
	const paragraphDefaults = first(documentDefaults, 'pPrDefault');
	// Word uses these settings when the defaults omit pPrDefault entirely. An empty element
	// sets single spacing with no paragraph gap, just as explicit zero spacing does.
	const docDefaults: ParagraphFormatting =
		documentDefaults && !paragraphDefaults
			? { spacingAfterTwips: twips(160), lineSpacingTwips: twips(278), lineSpacingRule: 'auto' }
			: parseFormatting(first(paragraphDefaults, 'pPr'));
	const styles = Object.create(null) as Record<string, ParagraphStyleDefinition>;
	for (const element of children(root, 'style')) {
		if (getW(element, 'type') !== 'paragraph') continue;
		const id = getW(element, 'styleId');
		if (!id) continue;
		const next = getW(first(element, 'next'), 'val');
		const linkedStyle = getW(first(element, 'link'), 'val');
		const numbering = parseStyleNumbering(first(element, 'pPr'));
		styles[id] = {
			...readStyleMetadata(element, id),
			...(next !== undefined && { next }),
			...(linkedStyle !== undefined && { linkedStyle }),
			...(numbering ? { numbering } : {}),
			formatting: parseFormatting(first(element, 'pPr')),
		};
	}
	const warnings = inheritanceCycleEntries(styles).map(
		(id) => `Paragraph style inheritance cycle detected at “${id}”; cyclic inheritance is ignored.`,
	);
	return { docDefaults, styles, warnings };
}

type Resolver<R> = (id: string | undefined) => R | undefined;
const formattingResolvers = new WeakMap<object, Resolver<ParagraphFormatting>>();
const numberingResolvers = new WeakMap<
	object,
	Resolver<Pick<ParagraphStyleDefinition, 'numbering'>>
>();

/** Merges nearer paragraph formatting onto inherited formatting (indents, borders, frames, tabs). */
function mergeParagraphFormatting(
	base: ParagraphFormatting,
	override: ParagraphFormatting,
): ParagraphFormatting {
	const merged = Object.assign({}, base, override);
	// An explicit renderer alignment can supersede a justification read from a less specific style.
	if (override.align !== undefined && override.justification === undefined)
		delete merged.justification;
	// w:firstLine and w:hanging are one property; the nearer level cancels the other (#581).
	if (override.firstLineTwips !== undefined && override.hangingTwips === undefined)
		delete merged.hangingTwips;
	if (override.hangingTwips !== undefined && override.firstLineTwips === undefined)
		delete merged.firstLineTwips;
	// Direct or derived w:pBdr merges side by side with inherited borders (#582).
	if (base.borders && override.borders) merged.borders = { ...base.borders, ...override.borders };
	if (base.frame && override.frame) merged.frame = { ...base.frame, ...override.frame };
	if (override.shadingFill !== undefined && override.percentageShading === undefined)
		delete merged.percentageShading;
	if (override.percentageShading !== undefined && override.shadingFill === undefined)
		delete merged.shadingFill;
	// One `w:shd` replaces the inherited one whole: a direct fill drops an inherited theme fill.
	if (
		(override.shadingFill !== undefined || override.percentageShading !== undefined) &&
		override.shadingThemeFill === undefined
	)
		delete merged.shadingThemeFill;
	const tabStops = mergeTabStops(base.tabStops, override.tabStops);
	if (tabStops) merged.tabStops = tabStops;
	else delete merged.tabStops;
	return merged;
}

/** The formatting a style's chain gives, each style's `formatting` assigned root first. */
function styleFormatting(
	styleId: string | undefined,
	catalog: ParagraphStyleCatalog,
	ignoreDefaultLeft: boolean,
): ParagraphFormatting | undefined {
	const cache = ignoreDefaultLeft ? tableJustificationResolvers : formattingResolvers;
	return cachedResolver(cache, catalog.styles, () =>
		chainResolver(
			catalog.styles,
			(style, id) => {
				if (!ignoreDefaultLeft || id !== defaultStyleId(catalog.styles)) return style.formatting;
				const { align, justification, ...other } = style.formatting;
				return (justification ?? align) === 'left' ? other : style.formatting;
			},
			(resolved, formatting) => mergeParagraphFormatting(resolved, formatting),
			{},
		),
	)(styleId);
}

const tableJustificationResolvers = new WeakMap<
	object,
	(id: string | undefined) => ParagraphFormatting | undefined
>();

/** Resolves defaults and style ancestry without modifying paragraph direct properties. */
export function resolveParagraphFormatting(
	paragraph: Paragraph,
	catalog: ParagraphStyleCatalog | undefined,
	tableParagraph?: ParagraphFormatting,
	overrideTableStyleFontSizeAndJustification = false,
): ParagraphFormatting {
	const defaults = catalog?.docDefaults ?? {};
	let result = tableParagraph ? mergeDefined(defaults, tableParagraph) : { ...defaults };
	if (catalog) {
		// MS-DOCX 2.3.1: default-style left justification yields to the table style unless
		// overrideTableStyleFontSizeAndJustification is true. Other pPr properties use ISO order.
		// https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/2690d8ad-f5b8-4cd1-863e-6f67117898c3
		const ignoreDefaultLeft =
			!overrideTableStyleFontSizeAndJustification &&
			(tableParagraph?.justification !== undefined || tableParagraph?.align !== undefined);
		const style = styleFormatting(
			appliedStyleId(paragraph.style, catalog.styles),
			catalog,
			ignoreDefaultLeft,
		);
		if (style) {
			const inheritedFrame = result.frame;
			result = mergeParagraphFormatting(result, style);
			if (!tableParagraph && inheritedFrame && style.frame) result.frame = style.frame;
		}
	}
	const direct: ParagraphFormatting = {};
	const keys: (keyof ParagraphFormatting)[] = [
		'align',
		'justification',
		'direction',
		'spacingBeforeTwips',
		'spacingAfterTwips',
		'spacingBeforeAuto',
		'spacingAfterAuto',
		'lineSpacingTwips',
		'lineSpacingRule',
		'indentLeftTwips',
		'indentRightTwips',
		'indentStartTwips',
		'indentEndTwips',
		'firstLineTwips',
		'hangingTwips',
		'pageBreakBefore',
		...PAGINATION_KEYS,
		'suppressAutoHyphens',
		...EAST_ASIAN_TYPOGRAPHY_KEYS,
		'outlineLevel',
		'frame',
		'borders',
		'shadingFill',
		'shadingThemeFill',
		'percentageShading',
	];
	for (const key of keys) {
		const value = paragraph[key];
		if (value !== undefined) Object.assign(direct, { [key]: value });
	}
	if (paragraph.tabStops !== undefined) direct.tabStops = paragraph.tabStops;
	result = mergeParagraphFormatting(result, direct);
	// A direct alignment without its own `w:jc` value supersedes any inherited exact value.
	if (paragraph.align !== undefined && paragraph.justification === undefined)
		delete result.justification;
	// Word's side alignments follow the resolved direction, which may come from a style.
	if (
		(result.justification === 'start' ||
			result.justification === 'end' ||
			result.justification === 'left' ||
			result.justification === 'right') &&
		(paragraph.align === undefined ||
			(paragraph.justification !== undefined &&
				paragraph.align ===
					alignFromJustification(paragraph.justification, paragraph.direction === 'rtl')))
	) {
		const align = alignFromJustification(result.justification, result.direction === 'rtl');
		if (align !== undefined) result.align = align;
	}
	return result;
}

/** Resolves numbering inherited through `pStyle` when a paragraph has no direct `w:numPr`. */
export function resolveStyleNumbering(
	styleId: string | undefined,
	catalog: ParagraphStyleCatalog,
): { numId: number; level: number } | undefined {
	return cachedResolver(numberingResolvers, catalog.styles, () =>
		chainResolver<ParagraphStyleDefinition, Pick<ParagraphStyleDefinition, 'numbering'>>(
			catalog.styles,
			(style) => (style.numbering ? { numbering: style.numbering } : undefined),
			(_resolved, nearer) => nearer,
			{},
		),
	)(styleId || undefined)?.numbering;
}

type ListIndents = Pick<
	ParagraphFormatting,
	'indentLeftTwips' | 'indentStartTwips' | 'firstLineTwips' | 'hangingTwips'
>;
const listIndentResolvers = new WeakMap<object, Resolver<ListIndents>>();

/** Only indents set along the style chain since the last explicit numbering definition. */
export function resolveStyleListIndents(
	paragraph: Paragraph,
	catalog: ParagraphStyleCatalog,
): ListIndents {
	const resolved = cachedResolver(listIndentResolvers, catalog.styles, () =>
		chainResolver<
			ParagraphStyleDefinition,
			ListIndents & Pick<ParagraphStyleDefinition, 'numbering'>
		>(
			catalog.styles,
			({ numbering, formatting }) => ({
				...(numbering ? { numbering } : {}),
				...listIndents(formatting),
			}),
			(base, { numbering, ...indents }) => mergeListIndents(numbering ? {} : base, indents),
			{},
		),
	)(paragraph.style || undefined);
	return mergeListIndents(resolved ?? {}, listIndents(paragraph));
}

function listIndents(formatting: ListIndents): ListIndents {
	const { indentLeftTwips, indentStartTwips, firstLineTwips, hangingTwips } = formatting;
	return definedProps({ indentLeftTwips, indentStartTwips, firstLineTwips, hangingTwips });
}

function mergeListIndents(base: ListIndents, overrides: ListIndents): ListIndents {
	const result = { ...base, ...overrides };
	if (overrides.firstLineTwips !== undefined && overrides.hangingTwips === undefined)
		delete result.hangingTwips;
	if (overrides.hangingTwips !== undefined && overrides.firstLineTwips === undefined)
		delete result.firstLineTwips;
	return result;
}

/**
 * A paragraph's list level, `w:ilvl` (0 when absent). A negative one (`w:ilvl w:val="-1"` beside
 * `w:numId w:val="0"`, 3011) reads as 0, as an absent one: in the model it made every save of an
 * edit fail validation. The source keeps its value: an unchanged numbering is not rewritten.
 */
export function listLevel(numPr: XmlElement | undefined): number {
	return Math.max(0, parseInteger(getW(first(numPr, 'ilvl'), 'val')) ?? 0);
}
