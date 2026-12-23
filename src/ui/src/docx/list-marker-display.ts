import {
	displayListLabel,
	listNumberDecoration,
	pictureBulletSizePt,
	wordHighlightColors,
	resolveRunFormatting,
	resolveThemeColorReference,
	type DocumentModel,
	type Paragraph,
	type ParagraphListLabel,
} from 'ooxml-core/docx';
import { cssFontStack, legacyTextStartPx, type TextMeasurer } from 'ooxml-core/docx/layout';
import { paragraphMarkRun } from 'ooxml-core/docx/ui';
import { cssPictureUrl } from 'ooxml-core/opc';
import type { Node } from 'prosemirror-model';
import { themeFontOf } from './run-styles';
import { resolvedTabStops } from './resolved-tab-stops';

/** Position the generated marker separately from editable text; no synthetic characters enter the document. */
export function listMarkerDisplay(
	node: Node,
	paragraph: Paragraph,
	label: ParagraphListLabel | undefined,
	model: DocumentModel,
	measurer: TextMeasurer,
	pictureUrl?: (partName: string, contentType: string) => string | undefined,
): { css: string; attributes: Record<string, string> } {
	if (!label || paragraph.direction === 'rtl')
		return { css: '', attributes: { 'data-list-marker': '' } };
	// Word formats the number with the paragraph mark, never with the first run of the text.
	const mark = paragraphMarkRun(paragraph);
	const format = resolveRunFormatting(mark, {
		runCatalog: model.characterStyles,
		paragraphCatalog: model.paragraphStyles,
		paragraphStyleId: paragraph.style,
	});
	const own = label.markerFormat;
	const decoration = listNumberDecoration(format, own);
	const bold = own?.bold ?? format.bold;
	const italic = own?.italic ?? format.italic;
	const font = {
		family: own?.fontFamily ?? format.fontFamily ?? themeFontOf(format, model.theme) ?? 'Calibri',
		sizePx:
			((own?.fontSizeHalfPoints ? own.fontSizeHalfPoints / 2 : (format.fontSize ?? 11)) * 4) / 3,
		...(bold ? { bold: true } : {}),
		...(italic ? { italic: true } : {}),
	};
	const text = displayListLabel(label.text, font.family);
	const color =
		own?.color ??
		(format.colorTheme && model.theme
			? resolveThemeColorReference(format.colorTheme, model.theme)
			: undefined) ??
		format.color;
	const safeColor = color && /^#[0-9a-f]{6}$/i.test(color) ? color : 'inherit';
	const picture = label.picture;
	const image = picture && cssPictureUrl(pictureUrl?.(picture.partName, picture.contentType));
	const size = picture && image ? pictureBulletSizePt(picture, (font.sizePx * 3) / 4) : undefined;
	const width = size ? (size.widthPt * 4) / 3 : measurer.widthOf(text, font);
	const indent =
		(paragraph.indentStartTwips ?? paragraph.indentLeftTwips ?? label.indentLeftTwips ?? 0) / 15;
	const ownFirst = paragraph.hangingTwips !== undefined || paragraph.firstLineTwips !== undefined;
	const hanging = ownFirst ? paragraph.hangingTwips : label.hangingTwips;
	const first = ownFirst ? paragraph.firstLineTwips : label.firstLineTwips;
	const anchor = indent + (hanging !== undefined ? -hanging / 15 : (first ?? 0) / 15);
	const factor = label.alignment === 'right' ? 1 : label.alignment === 'center' ? 0.5 : 0;
	const end = anchor + width * (1 - factor);
	let body = end;
	// Word ends a right-aligned number's space suffix, not the number, at the number position.
	const space = label.suffix === 'space' ? measurer.widthOf(' ', font) : 0;
	const lead = factor === 1 ? space : 0;
	if (label.suffix === 'space' && !lead) body += space;
	if (label.suffix === 'tab' && label.legacy) {
		body = legacyTextStartPx(anchor, end, {
			indentPx: (label.legacy.indentTwips ?? 0) / 15,
			spacePx: (label.legacy.spaceTwips ?? 0) / 15,
		});
	} else if (label.suffix === 'tab') {
		const custom = [
			...resolvedTabStops(paragraph, model),
			...(label.tabStopTwips !== undefined
				? [{ posTwips: label.tabStopTwips, align: 'left' as const }]
				: []),
		]
			.filter(
				(stop) => stop.align !== 'clear' && stop.align !== 'bar' && stop.posTwips / 15 > end + 0.5,
			)
			.sort((a, b) => a.posTwips - b.posTwips)[0];
		body = custom
			? custom.posTwips / 15
			: indent > end + 0.5
				? indent
				: (Math.floor(end / 48) + 1) * 48;
	}
	return {
		attributes: {
			'data-list-marker': text,
			...(size ? { 'data-list-marker-picture': '' } : {}),
		},
		css: `${markerDecorationCss(decoration, body - (anchor - width * factor - lead + width))}${!node.childCount && mark.fontSize !== undefined ? 'font-size:var(--dve-marker-size);' : ''}${size && image ? `--dve-marker-image:${image};--dve-marker-pic-w:${(size.widthPt * 4) / 3}px;--dve-marker-pic-h:${(size.heightPt * 4) / 3}px;` : ''}position:relative;text-indent:${body - indent}px;--dve-marker-left:${anchor - width * factor - lead - indent}px;--dve-marker-family:${cssFontStack(font.family)};--dve-marker-size:${font.sizePx}px;--dve-marker-weight:${font.bold ? 'bold' : 'normal'};--dve-marker-style:${font.italic ? 'italic' : 'normal'};--dve-marker-color:${safeColor}`,
	};
}

/** Word's number decorations (`listNumberDecoration`); the highlight reaches the text. */
function markerDecorationCss(
	decoration: ReturnType<typeof listNumberDecoration>,
	gapPx: number,
): string {
	const lines = [
		decoration.underline && 'underline',
		(decoration.strike || decoration.doubleStrike) && 'line-through',
	].filter(Boolean);
	const highlight = decoration.highlight ? wordHighlightColors[decoration.highlight] : undefined;
	const double = decoration.doubleStrike && !decoration.strike && !decoration.underline;
	return `${lines.length ? `--dve-marker-lines:${lines.join(' ')};` : ''}${double ? '--dve-marker-line-style:double;' : ''}${decoration.caps ? '--dve-marker-case:uppercase;' : ''}${highlight ? `--dve-marker-highlight:${highlight};--dve-marker-pad:${Math.max(0, gapPx)}px;` : ''}`;
}
