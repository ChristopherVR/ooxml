/**
 * An equation among the runs of a paragraph, for the readers that rewrite text (speaker notes).
 * The slide reader (`PptxHandlerRuntimeShapeParagraphContentParsing`) does the same with its
 * cascade of styles.
 */
import type { TextSegment, XmlObject } from '../../types';
import { selectAlternateContentBranch } from '../../utils/alternate-content';
import { matchEquations } from './match-equations';

/** What an equation spells in plain text. */
export const EQUATION_TEXT = '[Equation]';

export const EQUATION_TAGS = ['a14:m', 'm:oMathPara', 'm:oMath', 'mc:AlternateContent'] as const;

/**
 * `text` with its equations, for notes a host set as plain text only: each `[Equation]` is still
 * the equation it was read as. When there are fewer now, the text beside them tells which are left;
 * one more than there were is text. `undefined` when it has none.
 */
export function equationTextSegments(
	text: string,
	segments: readonly TextSegment[],
): TextSegment[] | undefined {
	const equations = segments.filter(({ equationXml }) => equationXml);
	const written = text.split(EQUATION_TEXT);
	if (equations.length === 0 || written.length === 1) return undefined;
	const old = [''];
	for (const segment of segments) {
		if (segment.equationXml) old.push('');
		else old[old.length - 1] += segment.isParagraphBreak ? '\n' : segment.text;
	}
	const pieces = [written[0]!];
	const found: TextSegment[] = [];
	for (const [index, match] of matchEquations(written, old).entries()) {
		const next = written[index + 1]!;
		if (match === undefined) pieces[pieces.length - 1] += EQUATION_TEXT + next;
		else {
			found.push(equations[match]!);
			pieces.push(next);
		}
	}
	return pieces.flatMap((piece, index) => {
		const lines = piece
			.split('\n')
			.flatMap((line, at): TextSegment[] => [
				...(at > 0 ? [{ text: '\n', style: {}, isParagraphBreak: true }] : []),
				...(line ? [{ text: line, style: {} }] : []),
			]);
		const equation = found[index];
		if (!equation) return lines;
		const { equationXml, equationSourceXml } = equation;
		return [
			...lines,
			{
				text: EQUATION_TEXT,
				style: {},
				equationXml,
				...(equationSourceXml && { equationSourceXml }),
			} as TextSegment,
		];
	});
}

const MATH_NAMESPACES = {
	'@_xmlns:mc': 'http://schemas.openxmlformats.org/markup-compatibility/2006',
	'@_xmlns:a14': 'http://schemas.microsoft.com/office/drawing/2010/main',
	'@_xmlns:m': 'http://schemas.openxmlformats.org/officeDocument/2006/math',
};

/** An equation read from another part can rely on the prefixes that part's root declared. */
export function declareMathNamespaces(
	root: XmlObject | undefined,
	segments: readonly TextSegment[] | undefined,
): void {
	if (!root || !segments?.some(({ equationXml }) => equationXml)) return;
	for (const [name, uri] of Object.entries(MATH_NAMESPACES)) root[name] ??= uri;
}

/** The math of a paragraph child, or `undefined` for one without any. */
function mathOf(tag: string, item: unknown): XmlObject | undefined {
	const holder =
		tag === 'mc:AlternateContent'
			? selectAlternateContentBranch(item as XmlObject)
			: ({ [tag]: item } as XmlObject);
	const math = holder?.['a14:m'] ?? holder?.['m:oMathPara'] ?? holder?.['m:oMath'];
	return math && typeof math === 'object' ? (math as XmlObject) : undefined;
}

/** The segment of an equation, with its markup as authored; `undefined` for other content. */
export function equationSegment(tag: string, item: unknown): TextSegment | undefined {
	const equationXml = mathOf(tag, item);
	return equationXml
		? { text: EQUATION_TEXT, style: {}, equationXml, equationSourceXml: { [tag]: item } }
		: undefined;
}
