import { escapeText } from '../xml/lite-node';
import { snapshotFormatting } from './edit-formatting-commands';
import type { VisioShape } from './model';
import { visioFormatValues } from './ui/text-format-changes';
import type { VisioFormattedSpan, VisioParagraphPatch } from './ui/text-range-format';

// Text of a shape as the lines that `text-clipboard.ts` keeps of a copy, and as HTML for other apps.

type CharacterPatch = VisioFormattedSpan['patch'];
/** One paragraph with its characters. */
export interface VisioTextLine {
	text: string;
	/** Offsets into `text`. */
	runs: VisioFormattedSpan[];
	/** How the paragraph looks; not known where only a part of it was copied. */
	format?: VisioParagraphPatch;
}

const CHARACTER = [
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
	'language',
	'letterSpacing',
] as const;
const PARAGRAPH = [
	'horizontalAlign',
	'indentLeft',
	'indentRight',
	'indentFirst',
	'spaceBefore',
	'spaceAfter',
	'bulletStyle',
	'bulletText',
] as const;

/**
 * Takes the properties that a format command accepts. A drawing can store others (a bullet of two
 * characters, an indent below zero), and one of them would have the whole edit refused.
 */
function accepted(): <T>(values: Readonly<Record<string, unknown>>, names: readonly string[]) => T {
	const known = new Map<string, Map<unknown, boolean>>(
		[...CHARACTER, ...PARAGRAPH].map((name) => [name, new Map<unknown, boolean>()]),
	);
	const takes = (name: string, value: unknown): boolean => {
		const answers = known.get(name)!;
		let answer = answers.get(value);
		if (answer === undefined) {
			try {
				snapshotFormatting({ type: 'format-text', pageId: '', shapeId: '', [name]: value });
				answer = true;
			} catch {
				answer = false;
			}
			answers.set(value, answer);
		}
		return answer;
	};
	return <T>(values: Readonly<Record<string, unknown>>, names: readonly string[]) =>
		Object.fromEntries(
			names
				.filter((name) => values[name] !== undefined && takes(name, values[name]))
				.map((name) => [name, values[name]]),
		) as T;
}

/** The lines of the text between two offsets. Both lists are in order: one pass over each is enough. */
export function visioCopiedLines(shape: VisioShape, start: number, end: number): VisioTextLine[] {
	const { plainText, runs, paragraphs = [] } = shape.text;
	const pick = accepted();
	const parts: VisioFormattedSpan[] = [];
	let at = 0;
	for (const run of runs) {
		const from = at;
		at += run.text.length;
		if (at <= start || from >= end) continue;
		const values = { ...visioFormatValues(shape, run) };
		// Text without a language has 0, which is none to set.
		if (!values.language) delete values.language;
		parts.push({ start: from, end: at, patch: pick<CharacterPatch>(values, CHARACTER) });
	}
	const lines: VisioTextLine[] = [];
	let first = 0;
	for (const item of paragraphs) {
		if (item.start > end || item.end < start) continue;
		const from = Math.max(start, item.start);
		const to = Math.min(end, item.end);
		const line: VisioTextLine = { text: plainText.slice(from, to), runs: [] };
		while (first < parts.length && parts[first]!.end <= from) first++;
		for (let index = first; index < parts.length && parts[index]!.start < to; index++) {
			const part = parts[index]!;
			line.runs.push({
				start: Math.max(part.start, from) - from,
				end: Math.min(part.end, to) - from,
				patch: part.patch,
			});
		}
		const whole = from === item.start && to === item.end;
		if (whole || (from < to && (start < item.start || end > item.end))) {
			const values = { ...visioFormatValues(shape, undefined, item) };
			line.format = pick<VisioParagraphPatch>(values, PARAGRAPH);
			// A custom bullet that cannot be set is the round one of its style.
			if (line.format.bulletText === undefined) line.format.bulletText = '';
		}
		lines.push(line);
	}
	return lines;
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

/** A line as HTML: a paragraph or a list item, or its characters alone where it is a part of one. */
export function visioLineHtml({ text, runs, format }: VisioTextLine): string {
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
