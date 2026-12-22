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

/** The formatting a comment shows of a run. */
export function commentRunFormat(run: XmlElement): Omit<CommentDisplayRun, 'text'> {
	const fmt = parseRunProperties(first(run, 'rPr'));
	const part: Omit<CommentDisplayRun, 'text'> = {};
	if (fmt.bold) part.bold = true;
	if (fmt.italic) part.italic = true;
	if (fmt.underline) {
		part.underline = true;
		const underlineStyle = displayUnderline(fmt.underlineStyle);
		if (underlineStyle) part.underlineStyle = underlineStyle;
	}
	if (fmt.strike || fmt.doubleStrike) part.strike = true;
	if (fmt.verticalAlign && fmt.verticalAlign !== 'baseline') part.verticalAlign = fmt.verticalAlign;
	return part;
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
			const part: CommentDisplayRun = { text: value, ...commentRunFormat(run) };
			if (Object.keys(part).length > 1) formatted = true;
			runs.push(part);
		}
	}
	return formatted && runs.map((run) => run.text).join('') === text ? runs : undefined;
}
