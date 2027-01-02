import { htmlToDrawingParagraphs } from '../drawingml/html-text-paste';
import type {
	DrawingParagraph,
	DrawingParagraphProperties,
	DrawingRunProperties,
} from '../drawingml/text-model';
import { formatAutoNumberMarker } from '../pptx/core/utils/auto-number-format';
import { EMU_PER_POINT } from '../units';
import { escapeText } from '../xml/lite-node';
import type { VisioShape } from './model';
import { visioFormatValues } from './ui/text-format-changes';
import type { VisioFormattedSpan, VisioParagraphPatch } from './ui/text-range-format';

// Text of a shape on the clipboard: formatted HTML both ways. HTML from elsewhere is untrusted. It is
// read without a DOM and within the bounds of `htmlToDrawingParagraphs`; what comes out is plain
// characters and the few properties below, each of them in the range that a format command takes.

type CharacterPatch = VisioFormattedSpan['patch'];
/** One paragraph with its characters. */
interface Line {
	text: string;
	/** Offsets into `text`. */
	runs: VisioFormattedSpan[];
	/** How the paragraph looks; not known where only a part of it was copied. */
	format?: VisioParagraphPatch;
}

/** Text to put in, with the offsets of its formats from its own start. */
export interface VisioPastedText {
	text: string;
	spans: VisioFormattedSpan[];
}
/** What is next to the place the text goes to. */
export interface VisioPastePlace {
	/** The place is at the start of a paragraph. */
	first: boolean;
	/** The place is at the end of a paragraph. */
	last: boolean;
}

const MIN_SIZE = 1;
const MAX_SIZE = 1000;

/** Characters that no drawing can store: controls, and halves of a pair without the other. */
const UNSTORABLE = /[\u0000-\u0008\u000c\u000e-\u001f\u007f\ufffe\uffff\ud800-\udfff]/gu;
const storable = (text: string): string =>
	text.replace(/\r\n?|[\u000b\u2028\u2029]/g, '\n').replace(UNSTORABLE, '');

function characterPatch(properties: DrawingRunProperties | undefined): CharacterPatch {
	const { underline, strike, sizePt, latin, fill, baseline = 0, caps } = properties ?? {};
	// Text without emphasis has none; a font, size or colour it does not name is that of its new place.
	const patch: CharacterPatch = {
		bold: properties?.bold ?? false,
		italic: properties?.italic ?? false,
		underline: !!underline && underline !== 'none',
		strikethrough: !!strike && strike !== 'noStrike',
		textPosition: baseline > 0 ? 'superscript' : baseline < 0 ? 'subscript' : 'normal',
	};
	if (sizePt !== undefined && sizePt >= MIN_SIZE && sizePt <= MAX_SIZE) patch.fontSize = sizePt;
	const family = latin?.typeface && storable(latin.typeface).trim();
	if (family && family === latin.typeface.trim()) patch.fontFamily = family;
	if (fill?.kind === 'solid' && fill.color.kind === 'srgb')
		patch.fontColor = `#${fill.color.value.toLowerCase()}`;
	if (caps === 'all') patch.textCase = 'all-caps';
	else if (caps === 'small') patch.textCase = 'small-caps';
	return patch;
}

const ALIGN: Readonly<Record<string, NonNullable<VisioParagraphPatch['horizontalAlign']>>> = {
	l: 'left',
	ctr: 'center',
	r: 'right',
	just: 'justify',
};
function paragraphPatch(properties: DrawingParagraphProperties | undefined): VisioParagraphPatch {
	const { align, bullet, marginLeftEmu, indentEmu } = properties ?? {};
	const horizontalAlign = align === undefined ? undefined : ALIGN[align];
	return {
		...(horizontalAlign && { horizontalAlign }),
		// A paragraph that is in no list loses the bullet of the one it goes to.
		...(bullet?.kind === 'char'
			? { bulletStyle: 1, bulletText: bullet.char === '\u2022' ? '' : bullet.char }
			: { bulletStyle: 0 }),
		...(bullet &&
			marginLeftEmu !== undefined && {
				indentLeft: marginLeftEmu / EMU_PER_POINT,
				indentFirst: (indentEmu ?? 0) / EMU_PER_POINT,
			}),
	};
}

/** Visio has no numbered paragraphs: their numbers become text, counted for each level. */
function numbering(): (properties: DrawingParagraphProperties | undefined) => string {
	const levels: ({ scheme: string; startAt: number | undefined; value: number } | undefined)[] = [];
	return (properties) => {
		const level = properties?.level ?? 0;
		const bullet = properties?.bullet;
		levels.length = Math.min(levels.length, level + 1);
		if (bullet?.kind !== 'autoNumber') {
			levels.length = Math.min(levels.length, level);
			return '';
		}
		const { scheme, startAt } = bullet;
		const last = levels[level];
		const goesOn = last?.scheme === scheme && last.startAt === startAt;
		const value = goesOn ? last.value + 1 : (startAt ?? 1);
		levels[level] = { scheme, startAt, value };
		return `${formatAutoNumberMarker(scheme, value)}\t`;
	};
}

function linesOf(paragraphs: readonly DrawingParagraph[]): Line[] {
	const lines: Line[] = [];
	const numberOf = numbering();
	for (const { items, properties } of paragraphs) {
		const format = paragraphPatch(properties);
		let line: Line = { text: '', runs: [], format };
		const add = (text: string, patch: CharacterPatch) => {
			if (!text) return;
			const start = line.text.length;
			line.text += text;
			line.runs.push({ start, end: line.text.length, patch });
		};
		const next = () => {
			lines.push(line);
			// The lines after a break have no bullet of their own.
			line = { text: '', runs: [], format: { ...format, bulletStyle: 0 } };
			delete line.format!.bulletText;
		};
		const first = items.find((item) => item.kind === 'run');
		add(numberOf(properties), characterPatch(first?.properties));
		// The last break of a paragraph is where its line ends anyway, or stands for an empty one.
		const shown = items.at(-1)?.kind === 'break' ? items.slice(0, -1) : items;
		for (const item of shown) {
			if (item.kind === 'break') next();
			else if (item.kind === 'run') {
				const patch = characterPatch(item.properties);
				for (const [index, part] of storable(item.text).split('\n').entries()) {
					if (index) next();
					add(part, patch);
				}
			}
		}
		lines.push(line);
	}
	return lines;
}

/**
 * The lines as one text for a place. A paragraph keeps its look where it becomes one of its own: the
 * first does not when it joins text in front of it, or is only a part of a line.
 */
function joined(lines: readonly Line[], { first, last }: VisioPastePlace): VisioPastedText {
	const spans: VisioFormattedSpan[] = [];
	const paragraphs: VisioFormattedSpan[] = [];
	let text = '';
	for (const [index, { text: own, runs, format }] of lines.entries()) {
		if (index) {
			// The break looks like the text in front of it, so that equal lines share a format.
			const before = spans.at(-1);
			if (before?.end === text.length) before.end++;
			text += '\n';
		}
		const at = text.length;
		for (const { start, end, patch } of runs)
			spans.push({ start: at + start, end: at + end, patch });
		text += own;
		const whole = index ? own || index < lines.length - 1 : first && (lines.length > 1 || last);
		if (whole && format && Object.keys(format).length)
			paragraphs.push({ start: at, end: text.length, patch: {}, paragraph: format });
	}
	return { text, spans: [...spans, ...paragraphs] };
}

/** The last copy made here, kept as it is: HTML has no place for all that a drawing can store. */
let copied: { mark: string; lines: readonly Line[] } | undefined;
const COPY_MARK = 'data-office-copy';

/**
 * Clipboard HTML as text for a place in a shape. `undefined` when it has no text, or more than is read
 * of it: the plain text of the clipboard is taken then.
 */
export function readVisioTextHtml(
	html: string,
	place: VisioPastePlace,
): VisioPastedText | undefined {
	if (copied && html.includes(`${COPY_MARK}="${copied.mark}"`)) return joined(copied.lines, place);
	const { paragraphs, truncated } = htmlToDrawingParagraphs(html);
	if (truncated) return undefined;
	const pasted = joined(linesOf(paragraphs), place);
	return pasted.text ? pasted : undefined;
}

const pick = <T extends object>(values: Readonly<Record<string, unknown>>, names: (keyof T)[]): T =>
	Object.fromEntries(
		names
			.filter((name) => values[name as string] !== undefined)
			.map((name) => [name, values[name as string]]),
	) as T;

function copiedLines(shape: VisioShape, start: number, end: number): Line[] {
	const { plainText, runs, paragraphs = [] } = shape.text;
	let at = 0;
	const parts = runs.map((run) => {
		const values = visioFormatValues(shape, run);
		const patch = pick<CharacterPatch>(values, [
			'fontFamily',
			'fontSize',
			'fontColor',
			'fontTransparency',
			'bold',
			'italic',
			'underline',
			'strikethrough',
			'textCase',
			'textPosition',
			'letterSpacing',
			...(values.language ? (['language'] as const) : []),
		]);
		if (!((patch.fontSize ?? 0) >= MIN_SIZE && patch.fontSize! <= MAX_SIZE)) delete patch.fontSize;
		return { start: at, end: (at += run.text.length), patch };
	});
	return paragraphs
		.filter((item) => item.start <= end && item.end >= start)
		.map((item) => {
			const from = Math.max(start, item.start);
			const to = Math.min(end, item.end);
			const whole = from === item.start && to === item.end;
			return {
				text: plainText.slice(from, to),
				runs: parts
					.filter((part) => part.start < to && part.end > from)
					.map((part) => ({
						start: Math.max(part.start, from) - from,
						end: Math.min(part.end, to) - from,
						patch: part.patch,
					})),
				...((whole || from < to) &&
					(whole || start < item.start || end > item.end) && {
						format: pick<VisioParagraphPatch>(visioFormatValues(shape, undefined, item), [
							'horizontalAlign',
							'indentLeft',
							'indentRight',
							'indentFirst',
							'spaceBefore',
							'spaceAfter',
							'bulletStyle',
							'bulletText',
						]),
					}),
			};
		});
}

const FAMILY = /^[\p{L}\p{N} ._-]{1,80}$/u;
function css(patch: CharacterPatch): string {
	const { fontFamily, fontSize, fontColor, textCase, textPosition } = patch;
	const lines = [patch.underline && 'underline', patch.strikethrough && 'line-through'];
	return [
		fontFamily && FAMILY.test(fontFamily) && `font-family:'${fontFamily}'`,
		fontSize && `font-size:${fontSize}pt`,
		fontColor && `color:${fontColor}`,
		`font-weight:${patch.bold ? 'bold' : 'normal'}`,
		`font-style:${patch.italic ? 'italic' : 'normal'}`,
		`text-decoration:${lines.filter(Boolean).join(' ') || 'none'}`,
		textCase === 'all-caps' && 'text-transform:uppercase',
		textCase === 'small-caps' && 'font-variant:small-caps',
		textPosition === 'superscript' && 'vertical-align:super',
		textPosition === 'subscript' && 'vertical-align:sub',
	]
		.filter(Boolean)
		.join(';');
}
/** Spaces that HTML would otherwise draw as one, or leave out. */
const spaced = (text: string) =>
	escapeText(text)
		.replace(/^ | $| (?= )/g, '\u00a0')
		.replace(/\t/g, '<span style="white-space:pre">\t</span>');

function lineHtml({ text, runs, format }: Line): string {
	const content = runs
		.map(
			({ start, end, patch }) =>
				`<span style="${css(patch)}">${spaced(text.slice(start, end))}</span>`,
		)
		.join('');
	if (!format) return content;
	const style = format.horizontalAlign ? ` style="text-align:${format.horizontalAlign}"` : '';
	const block = `<p${style}>${content || '<br>'}</p>`;
	return format.bulletStyle ? `<ul><li${style}>${content || '<br>'}</li></ul>` : block;
}

/** The text of `shape` between two offsets as HTML for the clipboard, in its formats. */
export function visioTextHtml(shape: VisioShape, start: number, end: number): string {
	const lines = copiedLines(shape, start, end);
	const mark = crypto.getRandomValues(new Uint32Array(3)).join('-');
	copied = { mark, lines };
	return `<div ${COPY_MARK}="${mark}">${lines.map(lineHtml).join('')}</div>`;
}
