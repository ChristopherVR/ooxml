// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { buildXml } from '../xml/index';
import type { Block, Revision, SectionColumns, SectionProperties } from './model';
import { children, elements, first, getW, named, type XmlElement } from './xml';
import { getRelationshipId } from '../opc/relationships';
import { flatBlocks } from './parse-content-control';
import { dateOf } from './parse-revisions';
import { parsePageBorders } from './page-borders';
import {
	isStDocGrid,
	isStNumberFormat,
	isStSectionMark,
	isStVerticalJc,
} from './generated/wml-simple-types';
import { enumValue } from './parse-diagnostics';
import { twips } from './units';
import {
	onOffElement,
	parseInteger,
	parseOnOff,
	parseSignedTwips,
	parseTwips,
	parseUnsignedInteger,
} from './simple-types';

const twipInt = parseTwips;
const signedTwipInt = parseSignedTwips;

export interface RawHeaderFooterRef {
	slot: 'default' | 'even' | 'first';
	rId: string;
}
/** A parsed `w:sectPr` before its header/footer relationship ids are resolved into content. */
export interface RawSection extends Omit<SectionProperties, 'headers' | 'footers'> {
	headerRefs: RawHeaderFooterRef[];
	footerRefs: RawHeaderFooterRef[];
}

function parseColumns(section: XmlElement): SectionColumns {
	const cols = first(section, 'cols');
	if (!cols) return { count: 1, equalWidth: true };
	const count = parseUnsignedInteger(getW(cols, 'num')) ?? 1;
	const spacingTwips = twipInt(getW(cols, 'space'));
	const equalWidthValue = getW(cols, 'equalWidth');
	const equalWidth = equalWidthValue === undefined || parseOnOff(equalWidthValue) !== false;
	const separator = parseOnOff(getW(cols, 'sep')) === true;
	const colChildren = children(cols, 'col');
	const widths = colChildren.length
		? colChildren.map((column) => {
				const space = twipInt(getW(column, 'space'));
				return {
					widthTwips: twipInt(getW(column, 'w')) ?? twips(0),
					...(space !== undefined && { spacingTwips: space }),
				};
			})
		: undefined;
	return {
		count,
		...(spacingTwips !== undefined ? { spacingTwips } : {}),
		equalWidth,
		...(separator ? { separator } : {}),
		...(widths ? { widths } : {}),
	};
}

function parseHeaderFooterRefs(section: XmlElement, localName: string): RawHeaderFooterRef[] {
	const refs: RawHeaderFooterRef[] = [];
	for (const element of children(section, localName)) {
		const slotValue = getW(element, 'type');
		const slot: RawHeaderFooterRef['slot'] =
			slotValue === 'even' || slotValue === 'first' ? slotValue : 'default';
		const rId = getRelationshipId(element);
		if (rId) refs.push({ slot, rId });
	}
	return refs;
}

/**
 * `lineNumbering` and its values from `w:lnNumType`. Word numbers lines only when `w:countBy` is
 * at least 1: an element without it (`<w:lnNumType w:distance="0"/>`) leaves line numbering off.
 */
function lineNumbering(
	element: XmlElement | undefined,
): Pick<RawSection, 'lineNumbering' | 'lineNumberSettings'> {
	const countBy = parseUnsignedInteger(getW(element, 'countBy'));
	if (!element || !countBy) return {};
	const restart = getW(element, 'restart');
	const distance = twipInt(getW(element, 'distance'));
	return {
		lineNumbering: true,
		lineNumberSettings: {
			countBy,
			start: (parseUnsignedInteger(getW(element, 'start')) ?? 0) + 1,
			restart: restart === 'continuous' || restart === 'newSection' ? restart : 'newPage',
			...(distance !== undefined ? { distanceTwips: distance } : {}),
		},
	};
}

function sectionFormatRevision(section: XmlElement): Revision | undefined {
	const change = first(section, 'sectPrChange');
	if (!change) return undefined;
	const author = getW(change, 'author') ?? '';
	const date = dateOf(change);
	const dateUtc = change.getAttributeNS(
		'http://schemas.microsoft.com/office/word/2023/wordml/word16du',
		'dateUtc',
	);
	const prior = first(change, 'sectPr');
	return {
		id: getW(change, 'id') ?? '',
		kind: 'sectionChange',
		author,
		...(date ? { date } : {}),
		...(dateUtc ? { dateUtc } : {}),
		...(prior ? { previousPropertiesXml: buildXml(prior) } : {}),
	};
}

function pageBordersOf(element: XmlElement | undefined) {
	const borders = parsePageBorders(element);
	return borders ? { pageBorders: borders } : {};
}

type SectionPaper = Pick<
	RawSection,
	| 'pageWidthTwips'
	| 'pageHeightTwips'
	| 'orientation'
	| 'marginTopTwips'
	| 'marginRightTwips'
	| 'marginBottomTwips'
	| 'marginLeftTwips'
	| 'headerDistanceTwips'
	| 'footerDistanceTwips'
	| 'gutterTwips'
>;

/** Word drops the fraction from unitless twip values in imported page settings. */
export function parseSectionPaper(section: XmlElement | undefined): SectionPaper {
	const size = first(section, 'pgSz');
	const margins = first(section, 'pgMar');
	const paperValue = (element: XmlElement | undefined, name: string) => {
		const text = getW(element, name);
		return /^(-?\d+)\.\d+$/.exec(text?.trim() ?? '')?.[1] ?? text;
	};
	const headerDistance = twipInt(paperValue(margins, 'header'));
	const footerDistance = twipInt(paperValue(margins, 'footer'));
	const gutter = twipInt(paperValue(margins, 'gutter'));
	return {
		pageWidthTwips: twipInt(paperValue(size, 'w')) ?? twips(12240),
		pageHeightTwips: twipInt(paperValue(size, 'h')) ?? twips(15840),
		orientation: getW(size, 'orient') === 'landscape' ? 'landscape' : 'portrait',
		marginTopTwips: signedTwipInt(paperValue(margins, 'top')) ?? twips(1440),
		marginRightTwips: twipInt(paperValue(margins, 'right')) ?? twips(1440),
		marginBottomTwips: signedTwipInt(paperValue(margins, 'bottom')) ?? twips(1440),
		marginLeftTwips: twipInt(paperValue(margins, 'left')) ?? twips(1440),
		...(headerDistance !== undefined ? { headerDistanceTwips: headerDistance } : {}),
		...(footerDistance !== undefined ? { footerDistanceTwips: footerDistance } : {}),
		...(gutter !== undefined ? { gutterTwips: gutter } : {}),
	};
}

function parseLineGrid(section: XmlElement): SectionProperties['documentLineGrid'] {
	const grid = first(section, 'docGrid');
	const type = getW(grid, 'type');
	const pitchTwips = twipInt(getW(grid, 'linePitch'));
	if (!isStDocGrid(type) || type === 'default' || !pitchTwips) return undefined;
	const characterPitchDelta = parseInteger(getW(grid, 'charSpace'));
	return {
		type,
		pitchTwips,
		...(characterPitchDelta === undefined ? {} : { characterPitchDelta }),
	};
}

function parseOneSection(section: XmlElement, endsAtBlockId: string): RawSection {
	const footnoteColumns = parseUnsignedInteger(
		getW(
			elements(section).find(
				(element) =>
					element.localName === 'footnoteColumns' &&
					element.namespaceURI === 'http://schemas.microsoft.com/office/word/2012/wordml',
			),
			'val',
		),
	);
	const typeValue = enumValue(isStSectionMark, getW(first(section, 'type'), 'val'), 'w:type');
	const pgNum = first(section, 'pgNumType');
	const vAlignValue = enumValue(isStVerticalJc, getW(first(section, 'vAlign'), 'val'), 'w:vAlign');
	const paperSource = first(section, 'paperSrc');
	const firstTray = parseUnsignedInteger(getW(paperSource, 'first'));
	const otherTray = parseUnsignedInteger(getW(paperSource, 'other'));
	const pageNumberingStart = parseUnsignedInteger(getW(pgNum, 'start'));
	const pageNumberingFormat = enumValue(isStNumberFormat, getW(pgNum, 'fmt'), 'w:pgNumType/@w:fmt');
	const formatRevision = sectionFormatRevision(section);
	const documentLineGrid = parseLineGrid(section);
	const documentGrid = documentGridOf(first(section, 'docGrid'));
	const endnoteNumFmt = enumValue(
		isStNumberFormat,
		getW(first(first(section, 'endnotePr'), 'numFmt'), 'val'),
		'w:endnotePr/w:numFmt',
	);
	return {
		endsAtBlockId,
		type: typeValue ?? 'nextPage',
		...parseSectionPaper(section),
		...(onOffElement(first(section, 'rtlGutter')) === true ? { rtlGutter: true } : {}),
		...(onOffElement(first(section, 'bidi')) === true ? { rightToLeft: true as const } : {}),
		...(firstTray !== undefined || otherTray !== undefined
			? {
					paperSource: {
						...(firstTray !== undefined && { first: firstTray }),
						...(otherTray !== undefined && { other: otherTray }),
					},
				}
			: {}),
		columns: parseColumns(section),
		...(documentLineGrid ? { documentLineGrid } : {}),
		...(footnoteColumns !== undefined ? { footnoteColumns } : {}),
		...(endnoteNumFmt ? { endnoteNumFmt } : {}),
		...(onOffElement(first(section, 'noEndnote')) === true ? { noEndnote: true as const } : {}),
		...(onOffElement(first(section, 'titlePg')) === true ? { titlePage: true } : {}),
		...(onOffElement(first(section, 'formProt')) === false
			? { formProtection: false as const }
			: {}),
		...(vAlignValue ? { verticalAlign: vAlignValue } : {}),
		...(pgNum
			? {
					pageNumbering: {
						...(pageNumberingStart !== undefined ? { start: pageNumberingStart } : {}),
						...(pageNumberingFormat ? { format: pageNumberingFormat } : {}),
					},
				}
			: {}),
		...lineNumbering(first(section, 'lnNumType')),
		...pageBordersOf(first(section, 'pgBorders')),
		...(documentGrid && { documentGrid }),
		...(formatRevision ? { formatRevision } : {}),
		headerRefs: parseHeaderFooterRefs(section, 'headerReference'),
		footerRefs: parseHeaderFooterRefs(section, 'footerReference'),
	};
}

/**
 * Parses every section in document order: one per paragraph whose `pPr` carries a `sectPr`
 * (that paragraph ends the section), followed by the final body-level `sectPr`. Paragraphs and
 * tables are counted as the block parser reads them, through block-level content controls.
 * Header/footer relationship ids are returned unresolved; see `document-parts.ts` for content
 * resolution.
 */
export function parseRawSections(body: XmlElement, blocks: Block[]): RawSection[] {
	const sections: RawSection[] = [];
	for (const [position, { element: node }] of flatBlocks(body).entries()) {
		const sectPr = named(node, 'p') ? first(first(node, 'pPr'), 'sectPr') : undefined;
		const blockId = sectPr && blocks[position]?.id;
		if (sectPr && blockId) sections.push(parseOneSection(sectPr, blockId));
	}
	const finalSectPr = children(body, 'sectPr').at(-1);
	if (finalSectPr) {
		const lastBlockId = blocks.at(-1)?.id;
		if (lastBlockId) sections.push(parseOneSection(finalSectPr, lastBlockId));
	}
	return sections;
}

function documentGridOf(element: XmlElement | undefined): SectionProperties['documentGrid'] {
	if (!element) return undefined;
	const type = enumValue(isStDocGrid, getW(element, 'type'), 'w:docGrid/@w:type');
	const linePitchTwips = twipInt(getW(element, 'linePitch'));
	const charSpace = parseInteger(getW(element, 'charSpace'));
	return {
		...(type !== undefined && { type }),
		...(linePitchTwips !== undefined && { linePitchTwips }),
		...(charSpace !== undefined && { charSpace }),
	};
}
