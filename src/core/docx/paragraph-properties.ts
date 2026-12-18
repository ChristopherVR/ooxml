import { parsePercentageShading } from './percentage-shading';
import type { Paragraph } from './model';
import { elements, first, firstWordChildren, getW, type XmlElement } from './xml';
import { parseTabStops } from './tab-stops';
import { parseJustification } from './paragraph-alignment';
import {
	onOffElement,
	parseInteger,
	parseOnOff,
	parseSignedTwips,
	parseTwips,
} from './simple-types';
import {
	EAST_ASIAN_TYPOGRAPHY_KEYS,
	listLevel,
	PAGINATION_KEYS,
	parseFrameProperties,
	parseOutlineLevel,
} from './paragraph-styles';
import {
	parseParagraphBorders,
	parseParagraphShadingFill,
	parseShadingThemeFill,
} from './table-borders';

const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';

/** The `w15:collapsed` marks of a `w:pPr` (a heading saved collapsed). */
export const collapsedElements = (props: XmlElement): XmlElement[] =>
	elements(props).filter((e) => e.namespaceURI === W15_NS && e.localName === 'collapsed');

export type DirectParagraphProperties = Omit<
	Paragraph,
	| 'type'
	| 'id'
	| 'runs'
	| 'markRevision'
	| 'markInsertion'
	| 'formatRevision'
	| 'numberingRevision'
	| 'bookmarks'
	| 'bookmarkAnchors'
	| 'restoredParagraphPropertiesXml'
	| 'sourceParagraphPropertiesXml'
>;
const signedTwipValue = parseSignedTwips;
const twipValue = parseTwips;
const PARAGRAPH_TOGGLES = [...PAGINATION_KEYS, ...EAST_ASIAN_TYPOGRAPHY_KEYS] as const;

/** Canonical direct properties shared by all stories and formatting restoration. */
export function parseDirectParagraphProperties(
	props: XmlElement | undefined,
): DirectParagraphProperties {
	const paragraph: DirectParagraphProperties = {};
	if (!props) return paragraph;
	const properties = firstWordChildren(props);
	const bidi = onOffElement(properties.get('bidi'));
	if (bidi !== undefined) paragraph.direction = bidi ? 'rtl' : 'ltr';
	const { align, justification } = parseJustification(props);
	if (align) paragraph.align = align;
	if (justification) paragraph.justification = justification;
	const style = getW(properties.get('pStyle'), 'val');
	if (style) paragraph.style = style;
	if (collapsedElements(props).some((mark) => onOffElement(mark) === true))
		paragraph.collapsed = true;
	const pageBreakBefore = onOffElement(properties.get('pageBreakBefore'));
	if (pageBreakBefore !== undefined) paragraph.pageBreakBefore = pageBreakBefore;
	for (const key of PARAGRAPH_TOGGLES) {
		const value = onOffElement(properties.get(key));
		if (value !== undefined) paragraph[key] = value;
	}
	const suppressAutoHyphens = onOffElement(properties.get('suppressAutoHyphens'));
	if (suppressAutoHyphens !== undefined) paragraph.suppressAutoHyphens = suppressAutoHyphens;
	const outline = parseOutlineLevel(properties.get('outlineLvl'));
	if (outline !== undefined) paragraph.outlineLevel = outline;
	const frame = properties.get('framePr');
	const dropCap = getW(frame, 'dropCap');
	if (dropCap === 'drop' || dropCap === 'margin') {
		const lines = Number(getW(frame, 'lines') ?? 3);
		paragraph.dropCap = {
			style: dropCap,
			lines: Number.isInteger(lines) && lines >= 1 && lines <= 10 ? lines : 3,
			...(twipValue(getW(frame, 'hSpace')) !== undefined
				? { distanceTwips: twipValue(getW(frame, 'hSpace'))! }
				: {}),
		};
	} else {
		const parsedFrame = parseFrameProperties(frame);
		if (parsedFrame) paragraph.frame = parsedFrame;
	}
	const borders = parseParagraphBorders(properties.get('pBdr'));
	if (borders) paragraph.borders = borders;
	const shadingElement = properties.get('shd');
	const shading = parseParagraphShadingFill(shadingElement);
	const pattern = parsePercentageShading(shadingElement);
	if (pattern) paragraph.percentageShading = pattern;
	if (shading) paragraph.shadingFill = shading;
	const themeFill = parseShadingThemeFill(shadingElement);
	if (themeFill) paragraph.shadingThemeFill = themeFill;
	const tabStops = parseTabStops(properties.get('tabs'));
	if (tabStops.length) paragraph.tabStops = tabStops;
	const spacing = properties.get('spacing');
	const before = twipValue(getW(spacing, 'before'));
	const after = twipValue(getW(spacing, 'after'));
	const line = signedTwipValue(getW(spacing, 'line'));
	if (before !== undefined) paragraph.spacingBeforeTwips = before;
	if (after !== undefined) paragraph.spacingAfterTwips = after;
	const beforeAuto = parseOnOff(getW(spacing, 'beforeAutospacing'));
	const afterAuto = parseOnOff(getW(spacing, 'afterAutospacing'));
	if (beforeAuto !== undefined) paragraph.spacingBeforeAuto = beforeAuto;
	if (afterAuto !== undefined) paragraph.spacingAfterAuto = afterAuto;
	if (line !== undefined) {
		paragraph.lineSpacingTwips = line;
	}
	const rule = getW(spacing, 'lineRule');
	if (rule === 'auto' || rule === 'exact' || rule === 'atLeast') paragraph.lineSpacingRule = rule;
	else if (line !== undefined) paragraph.lineSpacingRule = 'auto';
	const indent = properties.get('ind');
	const indentLeft = signedTwipValue(getW(indent, 'left'));
	const indentRight = signedTwipValue(getW(indent, 'right'));
	const indentStart = signedTwipValue(getW(indent, 'start'));
	const indentEnd = signedTwipValue(getW(indent, 'end'));
	const firstLine = twipValue(getW(indent, 'firstLine'));
	const hanging = twipValue(getW(indent, 'hanging'));
	if (indentLeft !== undefined) paragraph.indentLeftTwips = indentLeft;
	if (indentRight !== undefined) paragraph.indentRightTwips = indentRight;
	if (indentStart !== undefined) paragraph.indentStartTwips = indentStart;
	if (indentEnd !== undefined) paragraph.indentEndTwips = indentEnd;
	if (firstLine !== undefined) paragraph.firstLineTwips = firstLine;
	if (hanging !== undefined) paragraph.hangingTwips = hanging;
	const numPr = properties.get('numPr');
	const numId = parseInteger(getW(first(numPr, 'numId'), 'val'));
	if (numPr && numId !== undefined && numId >= 0)
		paragraph.numbering = {
			numId,
			level: listLevel(numPr),
		};
	return paragraph;
}
