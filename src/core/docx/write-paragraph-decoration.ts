// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Writes paragraph shading (`w:shd`) and borders (`w:pBdr`) when a paragraph's values changed.
// Unchanged paragraphs keep their source elements untouched.
import { fractionToThemeByte } from './theme-color';
import type { Paragraph } from './model';
import type { ParagraphBorders, TableBorderSide } from './table-model';
import { children, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

/** `CT_PBdr` child order (ECMA-376 §17.3.1.24). */
const SIDES = ['top', 'left', 'bottom', 'right', 'between'] as const;

/** A `w:color` value: six hex digits without `#`, or `auto`. */
function wordColor(color: string | undefined): string {
	const hex = /^#?([0-9a-f]{6})$/i.exec(color ?? '')?.[1];
	return hex ? hex.toUpperCase() : 'auto';
}

function borderElement(doc: XmlDocument, name: string, side: TableBorderSide): XmlElement {
	const element = makeW(doc, name);
	const set = (local: string, value: string) =>
		element.setAttributeNS(WORD_NS, `w:${local}`, value);
	set('val', side.style ?? 'single');
	if (side.style !== 'none' && side.style !== 'nil') {
		set('sz', String(side.sizeEighthPoints ?? 4));
		set('space', String(side.spacePoints ?? 1));
		set('color', wordColor(side.color));
		if (side.themeColor) {
			set('themeColor', side.themeColor);
			if (side.themeTint !== undefined) set('themeTint', fractionToThemeByte(side.themeTint));
			if (side.themeShade !== undefined) set('themeShade', fractionToThemeByte(side.themeShade));
		}
		if (side.shadow !== undefined) set('shadow', side.shadow ? '1' : '0');
	}
	return element;
}

const sameJson = (a: unknown, b: unknown) =>
	JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

function updateShading(
	doc: XmlDocument,
	props: XmlElement,
	paragraph: Paragraph,
	base?: Paragraph,
): void {
	const samePattern = base && sameJson(paragraph.percentageShading, base.percentageShading);
	if (
		samePattern &&
		paragraph.shadingFill === base?.shadingFill &&
		sameJson(paragraph.shadingThemeFill, base?.shadingThemeFill)
	)
		return;
	for (const element of children(props, 'shd')) props.removeChild(element);
	const pattern = samePattern ? undefined : paragraph.percentageShading;
	const theme = paragraph.shadingThemeFill;
	if (!paragraph.shadingFill && !pattern && !theme) return;
	const shd = makeW(doc, 'shd');
	shd.setAttributeNS(WORD_NS, 'w:val', pattern?.pattern ?? 'clear');
	shd.setAttributeNS(WORD_NS, 'w:color', wordColor(pattern?.color));
	shd.setAttributeNS(WORD_NS, 'w:fill', wordColor(paragraph.shadingFill));
	if (theme) {
		shd.setAttributeNS(WORD_NS, 'w:themeFill', theme.token);
		if (theme.tint !== undefined)
			shd.setAttributeNS(WORD_NS, 'w:themeFillTint', fractionToThemeByte(theme.tint));
		if (theme.shade !== undefined)
			shd.setAttributeNS(WORD_NS, 'w:themeFillShade', fractionToThemeByte(theme.shade));
	}
	props.appendChild(shd);
}

function updateBorders(
	doc: XmlDocument,
	props: XmlElement,
	paragraph: Paragraph,
	base?: Paragraph,
): void {
	if (base && sameJson(paragraph.borders, base.borders)) return;
	for (const element of children(props, 'pBdr')) props.removeChild(element);
	const borders: ParagraphBorders | undefined = paragraph.borders;
	if (!borders) return;
	const pBdr = makeW(doc, 'pBdr');
	for (const side of SIDES) {
		const value = borders[side];
		if (value) pBdr.appendChild(borderElement(doc, side, value));
	}
	if (pBdr.childNodes.length) props.appendChild(pBdr);
}

/** Applies changed shading and borders to `w:pPr`; the caller re-sorts the properties. */
export function writeParagraphDecoration(
	doc: XmlDocument,
	props: XmlElement,
	paragraph: Paragraph,
	base?: Paragraph,
): void {
	updateShading(doc, props, paragraph, base);
	updateBorders(doc, props, paragraph, base);
}
