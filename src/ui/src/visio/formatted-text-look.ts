import type { VisioParagraph, VisioText, VisioTextRun } from 'ooxml-core/visio';

/** What a run looks like, apart from its characters and what is only measured of its font. */
const lookOf = ({
	text: _text,
	language: _language,
	ascent: _ascent,
	hanAscent: _han,
	kanaAscent: _kana,
	hangulAscent: _hangul,
	...look
}: VisioTextRun): string => JSON.stringify(look);
const layoutOf = ({ start: _start, end: _end, tabs: _tabs, ...layout }: VisioParagraph): string =>
	JSON.stringify(layout);

/** A text with more is not laid out on the page either (`layoutParagraphs`), and slow to edit so. */
const MAX_RUNS = 10_000;
const MAX_PARAGRAPHS = 5000;

/** Whether the text looks otherwise than a plain text field, which has one style, can show it. */
export function hasOwnFormats({ runs, paragraphs = [] }: VisioText): boolean {
	if (runs.length > MAX_RUNS || paragraphs.length > MAX_PARAGRAPHS) return false;
	const [run, ...others] = runs.filter((item) => item.text);
	const [first, ...later] = paragraphs;
	return (
		(!!run && others.some((item) => lookOf(item) !== lookOf(run))) ||
		(!!first &&
			(!!first.bullet ||
				[
					first.indentFirst,
					first.indentLeft,
					first.indentRight,
					first.spaceBefore,
					first.spaceAfter,
				].some(Boolean) ||
				later.some((item) => layoutOf(item) !== layoutOf(first))))
	);
}
