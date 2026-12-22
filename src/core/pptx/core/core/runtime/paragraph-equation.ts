/**
 * An equation among the runs of a paragraph, for the readers that rewrite text (speaker notes).
 * The slide reader (`PptxHandlerRuntimeShapeParagraphContentParsing`) does the same with its
 * cascade of styles.
 */
import type { TextSegment, XmlObject } from '../../types';
import { selectAlternateContentBranch } from '../../utils/alternate-content';

/** What an equation spells in plain text. */
export const EQUATION_TEXT = '[Equation]';

export const EQUATION_TAGS = ['a14:m', 'm:oMathPara', 'm:oMath', 'mc:AlternateContent'] as const;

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
