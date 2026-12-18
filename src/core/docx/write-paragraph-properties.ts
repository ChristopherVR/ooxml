import type { Paragraph } from './model';
import { collapsedElements } from './paragraph-properties';
import { replaceProperty, replaceToggle } from './replace-property';
import { writeParagraphDecoration } from './write-paragraph-decoration';
import { children, first, makeW, type XmlDocument, type XmlElement, WORD_NS } from './xml';

function setAttribute(element: XmlElement, local: string, value: string): void {
	element.setAttributeNS(WORD_NS, `w:${local}`, value);
}

function setWordValue(
	element: XmlElement,
	local: string,
	value: number | string | undefined,
): void {
	if (value === undefined) element.removeAttributeNS(WORD_NS, local);
	else setAttribute(element, local, String(value));
}

function updateDirection(
	doc: XmlDocument,
	props: XmlElement,
	paragraph: Paragraph,
	base?: Paragraph,
): void {
	if (base && paragraph.direction === base.direction) return;
	let bidi = first(props, 'bidi');
	if (paragraph.direction === undefined) {
		for (const element of children(props, 'bidi')) props.removeChild(element);
	} else {
		if (!bidi) {
			bidi = makeW(doc, 'bidi');
			props.appendChild(bidi);
		}
		setAttribute(bidi, 'val', paragraph.direction === 'rtl' ? '1' : '0');
	}
}

const SPACING_ATTRIBUTES = [
	['spacingBeforeTwips', 'before'],
	['spacingAfterTwips', 'after'],
	['lineSpacingTwips', 'line'],
	['lineSpacingRule', 'lineRule'],
] as const;
const INDENT_ATTRIBUTES = [
	['indentLeftTwips', 'left'],
	['indentRightTwips', 'right'],
	['indentStartTwips', 'start'],
	['indentEndTwips', 'end'],
	['firstLineTwips', 'firstLine'],
	['hangingTwips', 'hanging'],
] as const;

/** Writes the attributes that changed on the one `local` element, which goes when it is empty. */
function updateAttributes(
	doc: XmlDocument,
	props: XmlElement,
	local: 'spacing' | 'ind',
	paragraph: Paragraph,
	base?: Paragraph,
): void {
	const changed = (local === 'ind' ? INDENT_ATTRIBUTES : SPACING_ATTRIBUTES).filter(
		([key]) => !base || paragraph[key] !== base[key],
	);
	if (!changed.length) return;
	const element = first(props, local) ?? props.appendChild(makeW(doc, local));
	for (const [key, attribute] of changed) setWordValue(element, attribute, paragraph[key]);
	// A line distance and its rule are one setting: a distance without a rule is `auto`.
	if (changed.some(([key]) => /^line/.test(key)))
		setWordValue(
			element,
			'lineRule',
			paragraph.lineSpacingRule ?? (paragraph.lineSpacingTwips === undefined ? undefined : 'auto'),
		);
	if (!element.attributes.length && !element.childNodes.length) props.removeChild(element);
}

/** Pagination toggles: on, explicitly off (cancelling a style), or absent. */
function updateKeepOptions(
	doc: XmlDocument,
	props: XmlElement,
	paragraph: Paragraph,
	base?: Paragraph,
): void {
	for (const key of [
		'pageBreakBefore',
		'keepNext',
		'keepLines',
		'widowControl',
		'contextualSpacing',
		'suppressLineNumbers',
		'snapToGrid',
	] as const)
		if (!base || paragraph[key] !== base[key]) replaceToggle(doc, props, key, paragraph[key]);
}

const FRAME_ATTRIBUTES = [
	['widthTwips', 'w'],
	['heightTwips', 'h'],
	['heightRule', 'hRule'],
	['xTwips', 'x'],
	['yTwips', 'y'],
	['xAlign', 'xAlign'],
	['yAlign', 'yAlign'],
	['hAnchor', 'hAnchor'],
	['vAnchor', 'vAnchor'],
	['hSpaceTwips', 'hSpace'],
	['vSpaceTwips', 'vSpace'],
	['wrap', 'wrap'],
] as const;

/** Drop caps and floating paragraphs share w:framePr. Only replace the known
 * properties that changed, leaving extensions and untouched source values alone. */
function updateFrame(
	doc: XmlDocument,
	props: XmlElement,
	paragraph: Paragraph,
	base?: Paragraph,
): void {
	if (
		base &&
		JSON.stringify(paragraph.dropCap) === JSON.stringify(base.dropCap) &&
		FRAME_ATTRIBUTES.every(([key]) => paragraph.frame?.[key] === base.frame?.[key])
	)
		return;
	let frame = first(props, 'framePr');
	const cap = paragraph.dropCap;
	if (!cap) {
		if (!paragraph.frame && !base?.frame && !base?.dropCap) return;
		if (!frame) {
			if (!paragraph.frame) return;
			frame = makeW(doc, 'framePr');
			props.appendChild(frame);
		}
		if (base?.dropCap) {
			setWordValue(frame, 'dropCap', undefined);
			setWordValue(frame, 'lines', undefined);
		}
		for (const [key, attr] of FRAME_ATTRIBUTES) {
			const value = paragraph.frame?.[key];
			if (base?.dropCap || value !== base?.frame?.[key]) setWordValue(frame, attr, value);
		}
		if (!frame.attributes.length && !frame.childNodes.length) props.removeChild(frame);
		return;
	}
	if (!frame || base?.frame) {
		if (!frame) {
			frame = makeW(doc, 'framePr');
			props.appendChild(frame);
		} else {
			for (const [, attr] of FRAME_ATTRIBUTES) setWordValue(frame, attr, undefined);
		}
		setAttribute(frame, 'wrap', 'around');
		setAttribute(frame, 'vAnchor', 'text');
		setAttribute(frame, 'hAnchor', 'text');
	}
	setAttribute(frame, 'dropCap', cap.style);
	setAttribute(frame, 'lines', String(cap.lines));
	setWordValue(frame, 'hSpace', cap.distanceTwips);
}

export function writeParagraphProperties(
	doc: XmlDocument,
	props: XmlElement,
	paragraph: Paragraph,
	base?: Paragraph,
): void {
	const level = paragraph.outlineLevel;
	if (!base || level !== base.outlineLevel)
		replaceProperty(
			doc,
			props,
			'outlineLvl',
			level !== undefined && { val: level ? level - 1 : 9 },
		);
	if (base?.collapsed && paragraph.collapsed === false)
		for (const element of collapsedElements(props)) props.removeChild(element);
	updateKeepOptions(doc, props, paragraph, base);
	updateFrame(doc, props, paragraph, base);
	updateDirection(doc, props, paragraph, base);
	writeParagraphDecoration(doc, props, paragraph, base);
	updateAttributes(doc, props, 'spacing', paragraph, base);
	updateAttributes(doc, props, 'ind', paragraph, base);
}
