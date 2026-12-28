/**
 * The formatting a converted paragraph keeps in its diagram node: bold, italic, underline,
 * strikethrough, superscript and subscript, colour, and links (written with their relationships by
 * the save, smartart-part-links). Only what the run sets itself counts; what
 * it inherits from the text box or the slide's styles belongs to them, and a diagram has its own.
 * Fonts and sizes stay behind, since a diagram fits its text to its shapes.
 *
 * @module utils/smartart-builtin-layouts/text-runs
 */
import { createRunStyleGate } from '../../core/runtime/authored-run-style';
import type { PptxSmartArtNode, TextStyle } from '../../types';
import { serializeColorChoiceWithRef } from '../color-xml-preservation';

/** A piece of a paragraph with one look. */
export interface TextSmartArtRun {
	text: string;
	style?: TextStyle | undefined;
}

const HEX = /^#?[0-9a-f]{6}$/iu;

/** What a link says and where it leads; its relationship and sounds belong to the slide. */
const LINK_KEYS = [
	'hyperlink',
	'hyperlinkAction',
	'hyperlinkTargetSlideIndex',
	'hyperlinkTooltip',
	'hyperlinkMouseOver',
	'hyperlinkInvalidUrl',
	'hyperlinkTargetFrame',
	'hyperlinkHistory',
	'hyperlinkHighlightClick',
] as const;

function linkOf(style: TextStyle): TextStyle {
	return Object.fromEntries(
		LINK_KEYS.flatMap((key) => (style[key] === undefined ? [] : [[key, style[key]]])),
	);
}

function keptStyle(style: TextStyle | undefined): TextStyle {
	if (!style) return {};
	const owns = createRunStyleGate(style);
	const kept: TextStyle = {};
	if (style.bold && owns('bold')) kept.bold = true;
	if (style.italic && owns('italic')) kept.italic = true;
	Object.assign(kept, linkOf(style));
	// A link is underlined because it is one, so only an underline of its own words is kept.
	if (style.underline && !style.hyperlink && owns('underline', 'underlineStyle')) {
		kept.underline = true;
		if (style.underlineStyle) kept.underlineStyle = style.underlineStyle;
	}
	if (style.strikethrough && owns('strikethrough', 'strikeType')) {
		kept.strikethrough = true;
		if (style.strikeType) kept.strikeType = style.strikeType;
	}
	if (style.baseline && owns('baseline')) kept.baseline = style.baseline;
	if (style.color && HEX.test(style.color) && owns('color')) {
		kept.color = style.color;
		if (style.colorRef) kept.colorRef = style.colorRef;
	}
	return kept;
}

/** `a:rPr` of a kept look, attributes before the fill. */
function runProperties(style: TextStyle, language: string | undefined): Record<string, unknown> {
	return {
		'@_lang': language || 'en-US',
		...(style.bold && { '@_b': '1' }),
		...(style.italic && { '@_i': '1' }),
		...(style.underline && { '@_u': style.underlineStyle ?? 'sng' }),
		...(style.strikethrough && { '@_strike': style.strikeType ?? 'sngStrike' }),
		...(style.baseline && { '@_baseline': String(Math.round(style.baseline)) }),
		...(style.color && {
			'a:solidFill': serializeColorChoiceWithRef(style.colorRef, undefined, undefined, style.color),
		}),
	};
}

/** `runs` with every stretch of white space as one space and none at either end. */
function collapsed(runs: readonly TextSmartArtRun[]): TextSmartArtRun[] {
	let afterSpace = true;
	const kept = runs
		.map((run) => {
			let text = '';
			for (const char of run.text) {
				const isSpace = /\s/u.test(char);
				if (!isSpace || !afterSpace) text += isSpace ? ' ' : char;
				afterSpace = isSpace;
			}
			return { ...run, text };
		})
		.filter(({ text }) => text !== '');
	const last = kept[kept.length - 1];
	if (last?.text.endsWith(' ')) {
		last.text = last.text.slice(0, -1);
		if (!last.text) kept.pop();
	}
	return kept;
}

/** The text of a node, and its runs when at least one has a look of its own. */
export function textSmartArtNodeText(
	text: string,
	runs: readonly TextSmartArtRun[] | undefined,
): Pick<PptxSmartArtNode, 'text' | 'paragraphs'> {
	const plain = text.replace(/\s+/gu, ' ').trim();
	const items = collapsed(runs ?? []).map((run) => ({
		...run,
		style: keptStyle(run.style),
		from: run.style,
	}));
	const formatted = items.some(({ style }) => Object.keys(style).length > 0);
	if (!formatted || items.map((item) => item.text).join('') !== plain) return { text: plain };
	return {
		text: plain,
		paragraphs: [
			{
				items: items.map(({ text: part, style, from }) => ({
					kind: 'run',
					run: { text: part, rPr: runProperties(style, from?.language), style },
				})),
			},
		],
	};
}
