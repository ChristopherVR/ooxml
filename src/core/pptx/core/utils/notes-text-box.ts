/**
 * The text of a text box on a notes page, which Notes Page view can change where the box holds
 * plain text: what can be typed again, and the box's own markup with another text in it.
 */
import type { PptxElement, XmlObject } from '../types';

const PARAGRAPH_KEYS = new Set(['a:pPr', 'a:r', 'a:endParaRPr']);
const RUN_KEYS = new Set(['a:rPr', 'a:t']);

const asObject = (value: unknown): XmlObject | undefined =>
	value && typeof value === 'object' && !Array.isArray(value) ? (value as XmlObject) : undefined;
const listOf = (value: unknown): unknown[] => (value === undefined ? [] : [value].flat());
const hasOnly = (node: XmlObject, keys: ReadonlySet<string>): boolean =>
	Object.keys(node).every((key) => keys.has(key));

function isPlainRun(value: unknown): boolean {
	const run = asObject(value);
	const properties = asObject(run?.['a:rPr']);
	return (
		run !== undefined &&
		hasOnly(run, RUN_KEYS) &&
		typeof (run['a:t'] ?? '') === 'string' &&
		!properties?.['a:hlinkClick'] &&
		!properties?.['a:hlinkMouseOver']
	);
}

/** An empty paragraph is read as an empty string. */
function isPlainParagraph(value: unknown): boolean {
	const paragraph = asObject(value);
	return paragraph
		? hasOnly(paragraph, PARAGRAPH_KEYS) && listOf(paragraph['a:r']).every(isPlainRun)
		: value === '';
}

const runsOf = (paragraph: unknown): XmlObject[] =>
	listOf(asObject(paragraph)?.['a:r']) as XmlObject[];
const lineOf = (paragraph: unknown): string =>
	runsOf(paragraph)
		.map((run) => String(run['a:t'] ?? ''))
		.join('');

const bodyOf = ({ rawXml }: Pick<PptxElement, 'rawXml'>): XmlObject | undefined =>
	asObject(asObject(rawXml)?.['p:txBody']);

/** Whether `element` came with the file as a text box, whatever is in it. */
export function isNotesTextBox(element: PptxElement): boolean {
	return Boolean(element.locks?.txBox && !element.placeholderType && bodyOf(element));
}

/**
 * The text of a box that came with the file, when it can be typed again: plain runs alone. A
 * field, a link, an equation, a line break inside a paragraph or a bullet would be lost.
 */
export function notesTextBoxText(element: PptxElement): string | undefined {
	const body = isNotesTextBox(element) ? bodyOf(element) : undefined;
	if (
		!body ||
		!('text' in element || 'textSegments' in element) ||
		!listOf(body['a:p']).every(isPlainParagraph) ||
		element.textSegments?.some(({ bulletInfo }) => bulletInfo && !bulletInfo.none)
	) {
		return undefined;
	}
	return element.text ?? '';
}

/** How much two texts, or two lists of lines, share at their start and then at their end. */
function commonEnds(a: ArrayLike<string>, b: ArrayLike<string>): { head: number; tail: number } {
	const most = Math.min(a.length, b.length);
	let head = 0;
	while (head < most && a[head] === b[head]) head++;
	let tail = 0;
	while (head + tail < most && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++;
	return { head, tail };
}

/** The runs of `paragraph` with `text`: each keeps its characters; what is new joins the run before it. */
function runsWithText(paragraph: XmlObject | undefined, text: string): XmlObject[] {
	const runs = runsOf(paragraph);
	const before = lineOf(paragraph);
	const { head, tail } = commonEnds(before, text);
	const added = text.slice(head, text.length - tail);
	const tailStart = before.length - tail;
	let start = 0;
	let isPlaced = added === '';
	const out: XmlObject[] = [];
	for (const [index, run] of runs.entries()) {
		const own = String(run['a:t'] ?? '');
		const end = start + own.length;
		const kept = own.slice(0, Math.max(0, head - start));
		const rest = own.slice(Math.max(0, Math.min(own.length, tailStart - start)));
		const takes = !isPlaced && (head <= end || index === runs.length - 1);
		isPlaced ||= takes;
		const next = kept + (takes ? added : '') + rest;
		if (next) out.push({ ...run, 'a:t': next });
		start = end;
	}
	if (!isPlaced) {
		const properties = asObject(paragraph?.['a:endParaRPr']);
		out.push({ ...(properties ? { 'a:rPr': properties } : {}), 'a:t': added });
	}
	return out;
}

/** `paragraph` with another text, its own format kept; an empty one keeps that of its first run. */
function paragraphWithText(paragraph: unknown, text: string): XmlObject | string {
	const own = asObject(paragraph);
	const properties = own?.['a:pPr'];
	const runs = text ? runsWithText(own, text) : [];
	const mark = own?.['a:endParaRPr'] ?? (runs.length ? undefined : runsOf(own)[0]?.['a:rPr']);
	const next: XmlObject = {
		...(properties === undefined ? {} : { 'a:pPr': properties }),
		...(runs.length > 0 ? { 'a:r': runs } : {}),
		...(mark === undefined ? {} : { 'a:endParaRPr': mark }),
	};
	return Object.keys(next).length > 0 ? next : '';
}

/**
 * The `p:txBody` the box came with, holding the text it has now. Paragraphs whose text is the same
 * are the same markup; a new one takes the format of the one it stands at.
 */
export function notesTextBoxBody(element: PptxElement): XmlObject | undefined {
	const text = notesTextBoxText(element);
	const body = bodyOf(element);
	if (text === undefined || !body) return undefined;
	const own = listOf(body['a:p']);
	const old = own.map(lineOf);
	const lines = text.split('\n');
	const { head, tail } = commonEnds(old, lines);
	const paragraphs = lines.map((line, index) => {
		if (index < head) return own[index];
		if (index >= lines.length - tail) return own[index - lines.length + own.length];
		const last = own.length - tail - 1;
		if (index <= last) return paragraphWithText(own[index], line);
		// A new one goes on as the one before it ended; the first of all as the next one starts.
		const beside = own[Math.max(0, last)];
		const run = last < 0 ? runsOf(beside)[0] : runsOf(beside).at(-1);
		const paragraph = asObject(beside);
		return paragraphWithText(run ? { ...paragraph, 'a:r': { ...run, 'a:t': '' } } : beside, line);
	});
	return structuredClone({ ...body, 'a:p': paragraphs }) as XmlObject;
}
