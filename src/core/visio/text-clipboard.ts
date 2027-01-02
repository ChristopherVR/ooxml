import { htmlToDrawingParagraphs } from '../drawingml/html-text-paste';
import type {
	DrawingParagraph,
	DrawingParagraphProperties,
	DrawingRunProperties,
} from '../drawingml/text-model';
import { formatAutoNumberMarker } from '../pptx/core/utils/auto-number-format';
import { EMU_PER_POINT } from '../units';
import type { VisioShape } from './model';
import { visioCopiedLines, visioLineHtml, type VisioTextLine as Line } from './text-clipboard-copy';
import type { VisioFormattedSpan, VisioParagraphPatch } from './ui/text-range-format';

// Text of a shape on the clipboard: formatted HTML both ways. HTML from elsewhere is untrusted. It is
// read without a DOM and within the bounds of `htmlToDrawingParagraphs`; what comes out is plain
// characters and the few properties below, each of them in the range that a format command takes.

type CharacterPatch = VisioFormattedSpan['patch'];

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
	/** The paragraph of the place has a bullet. */
	bullet?: boolean;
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
function paragraphPatch(
	properties: DrawingParagraphProperties | undefined,
	place: VisioPastePlace,
): VisioParagraphPatch {
	const { align, bullet, marginLeftEmu, indentEmu } = properties ?? {};
	const horizontalAlign = align === undefined ? undefined : ALIGN[align];
	return {
		...(horizontalAlign && { horizontalAlign }),
		// A paragraph that is in no list loses the bullet of the one it goes to, and the room for it.
		...(bullet?.kind === 'char'
			? { bulletStyle: 1, bulletText: bullet.char === '\u2022' ? '' : bullet.char }
			: { bulletStyle: 0, ...(place.bullet && { indentLeft: 0, indentFirst: 0 }) }),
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

/** `inline`: the text is of no paragraph, so its lines look like the one they go to. */
function linesOf(
	paragraphs: readonly DrawingParagraph[],
	inline: boolean,
	place: VisioPastePlace,
): Line[] {
	const lines: Line[] = [];
	const numberOf = numbering();
	for (const { items, properties } of paragraphs) {
		const format = inline ? undefined : paragraphPatch(properties, place);
		let line: Line = { text: '', runs: [], ...(format && { format }) };
		const add = (text: string, patch: CharacterPatch) => {
			if (!text) return;
			const start = line.text.length;
			line.text += text;
			line.runs.push({ start, end: line.text.length, patch });
		};
		const next = () => {
			lines.push(line);
			// The lines after a break have no bullet of their own.
			line = { text: '', runs: [] };
			if (!format) return;
			line.format = { ...format, bulletStyle: 0 };
			delete line.format.bulletText;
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
	let key: string | undefined;
	for (const [index, { text: own, runs, format }] of lines.entries()) {
		if (index) {
			// The break looks like the text in front of it, so that equal lines share a format.
			const before = spans.at(-1);
			if (before?.end === text.length) before.end++;
			text += '\n';
		}
		const at = text.length;
		for (const { start, end, patch } of runs) {
			const next = JSON.stringify(patch);
			const before = spans.at(-1);
			if (before?.end === at + start && next === key) before.end = at + end;
			else spans.push({ start: at + start, end: at + end, patch });
			key = next;
		}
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
	let lines: readonly Line[];
	if (copied && html.includes(`${COPY_MARK}="${copied.mark}"`)) ({ lines } = copied);
	else {
		const { paragraphs, truncated, inline } = htmlToDrawingParagraphs(html);
		if (truncated) return undefined;
		lines = linesOf(paragraphs, inline, place);
	}
	const pasted = joined(lines, place);
	return pasted.text ? pasted : undefined;
}

/** The text of `shape` between two offsets as HTML for the clipboard, in its formats. */
export function visioTextHtml(shape: VisioShape, start: number, end: number): string {
	const lines = visioCopiedLines(shape, start, end);
	const mark = crypto.getRandomValues(new Uint32Array(3)).join('-');
	copied = { mark, lines };
	// A part of a line is in no block, which would make it a paragraph of its own.
	const tag = lines.length === 1 && !lines[0]!.format ? 'span' : 'div';
	return `<${tag} ${COPY_MARK}="${mark}">${lines.map(visioLineHtml).join('')}</${tag}>`;
}
