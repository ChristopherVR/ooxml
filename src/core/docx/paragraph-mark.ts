import type { Paragraph, TextRun } from './model';
import { parseDirectRunProperties } from './run-properties';
import { first, parseXml } from './xml';

type MarkProperties = ReturnType<typeof parseDirectRunProperties>;

// Layout asks for every paragraph's mark on every pass, and most documents repeat a few `w:pPr`s.
const parsed = new Map<string, MarkProperties>();
const PARSED_LIMIT = 2048;

function markProperties(source: string): MarkProperties {
	let properties = parsed.get(source);
	if (properties) return properties;
	properties = parseDirectRunProperties(first(parseXml(source).documentElement, 'rPr'));
	if (parsed.size >= PARSED_LIMIT) parsed.delete(parsed.keys().next().value!);
	parsed.set(source, properties);
	return properties;
}

/** A formatting-only run representing the saved paragraph mark. */
export function paragraphMarkRun(paragraph: Paragraph): TextRun {
	const source = paragraph.sourceParagraphPropertiesXml;
	// Without an `rPr` (most paragraphs) the mark has no direct formatting: skip the parse.
	if (!source?.includes('rPr')) return { text: '' };
	return { text: '', ...markProperties(source) };
}
