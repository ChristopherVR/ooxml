import type { CommentDisplayRun } from './model';
import { commentRunsText } from './comment-runs';
import type { Relationship } from './package-parts';
import { isWordNavigableHref, resolveHyperlink } from './hyperlink';
import { paragraphTextNodes } from './paragraph-text';
import { parseRunProperties } from './run-properties';
import { runContentText } from './special-characters';
import { first, named, WORD_NS, type XmlElement } from './xml';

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

/** Where the link `element` goes, when it may be followed. */
export function commentLink(
	element: XmlElement,
	relationships: ReadonlyMap<string, Relationship> | undefined,
): string | undefined {
	const href = relationships && resolveHyperlink(element, relationships).href;
	return isWordNavigableHref(href) ? href : undefined;
}

/** The text of a comment by its runs, or undefined when none is formatted or in a link. */
export function commentDisplayRuns(
	element: XmlElement,
	text: string,
	relationships?: ReadonlyMap<string, Relationship>,
): CommentDisplayRun[] | undefined {
	const runs: CommentDisplayRun[] = [];
	let formatted = false;
	const paragraphs = element.getElementsByTagNameNS(WORD_NS, 'p') as Iterable<XmlElement>;
	for (const [index, paragraph] of Array.from(paragraphs).entries()) {
		if (index) runs.push({ text: '\n' });
		let last: XmlElement | undefined;
		for (const node of paragraphTextNodes(paragraph)) {
			const value = runContentText(node)!;
			const run = node.parentNode as XmlElement;
			if (!value) continue;
			if (run === last) {
				runs.at(-1)!.text += value;
				continue;
			}
			last = run;
			const holder = run.parentNode as XmlElement;
			const link = named(holder, 'hyperlink') ? commentLink(holder, relationships) : undefined;
			const part: CommentDisplayRun = {
				text: value,
				...commentRunFormat(run),
				...(link && { link }),
			};
			if (Object.keys(part).length > 1) formatted = true;
			runs.push(part);
		}
	}
	return formatted && commentRunsText(runs) === text ? runs : undefined;
}
