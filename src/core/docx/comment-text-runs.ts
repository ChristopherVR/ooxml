import { diffText } from '../text/text-diff';
import type { CommentDisplayRun } from './model';
import { paragraphText } from './paragraph-text';
import { parseRunProperties } from './run-properties';
import { children, first, type XmlElement } from './xml';

function displayUnderline(style: string | undefined): CommentDisplayRun['underlineStyle'] {
	switch (style) {
		case 'double':
		case 'dotted':
			return style;
		case 'dash':
			return 'dashed';
		case 'wave':
			return 'wavy';
		default:
			return undefined;
	}
}

export function commentDisplayRuns(
	element: XmlElement,
	text: string,
): CommentDisplayRun[] | undefined {
	const runs: CommentDisplayRun[] = [];
	let formatted = false;
	for (const [index, paragraph] of children(element, 'p').entries()) {
		if (index) runs.push({ text: '\n' });
		for (const run of children(paragraph, 'r')) {
			const value = paragraphText(run);
			if (!value) continue;
			const fmt = parseRunProperties(first(run, 'rPr'));
			const part: CommentDisplayRun = { text: value };
			if (fmt.bold) part.bold = true;
			if (fmt.italic) part.italic = true;
			if (fmt.underline) {
				part.underline = true;
				const underlineStyle = displayUnderline(fmt.underlineStyle);
				if (underlineStyle) part.underlineStyle = underlineStyle;
			}
			if (fmt.strike || fmt.doubleStrike) part.strike = true;
			if (fmt.verticalAlign && fmt.verticalAlign !== 'baseline')
				part.verticalAlign = fmt.verticalAlign;
			if (Object.keys(part).length > 1) formatted = true;
			runs.push(part);
		}
	}
	return formatted && runs.map((run) => run.text).join('') === text ? runs : undefined;
}

/** Apply changes from right to left so offsets refer to the original runs.
 * A replacement at a style boundary inherits the first replaced character.
 * A pure insertion takes the preceding run, as when typing at its end. */
export function editedCommentRuns(before: readonly string[], text: string): string[] {
	const values = [...before];
	const old = before.join('');
	for (const change of diffText(old, text).reverse()) {
		let offset = 0;
		let inserted = false;
		for (let index = 0; index < before.length; index++) {
			const value = values[index]!;
			const length = before[index]!.length;
			const end = offset + length;
			if (offset > change.fromEnd) break;
			if (
				end > change.fromStart ||
				(end === change.fromStart && change.fromStart === change.fromEnd)
			) {
				const from = Math.max(0, change.fromStart - offset);
				const to = Math.min(length, change.fromEnd - offset);
				const replacement = inserted ? '' : text.slice(change.toStart, change.toEnd);
				values[index] = value.slice(0, from) + replacement + value.slice(Math.max(from, to));
				inserted = true;
			}
			offset = end;
		}
	}
	return values;
}
