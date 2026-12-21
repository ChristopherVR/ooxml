// Making, restyling and taking apart a phonetic guide (`w:ruby`). `ruby.ts` reads and writes one
// and edits its text; this adds what Home > Phonetic Guide needs. Every function returns a new
// guide parsed back from the changed source XML, so the model never holds a value the file cannot.
import { orderChildren, RPR_ORDER } from './element-order';
import { isStRubyAlign, type StRubyAlign } from './generated/wml-simple-types';
import type { TextRun } from './model';
import { parseRuby, RUBY_MAX_POINTS, type RubyGuide } from './ruby';
import { DIRECT_RUN_PROPERTY_KEYS } from './run-formatting';
import { parseDirectRunProperties } from './run-properties';
import { runPropertiesHaveUnknownContent } from './write-run-validation';
import { writeRunPropertiesOf } from './write-run';
import {
	buildXml,
	children,
	elements,
	first,
	makeW,
	parseXml,
	textContent,
	WORD_NS,
	type XmlDocument,
	type XmlElement,
} from './xml';

/** What Word's Phonetic Guide dialog sets on a guide; an omitted field keeps what the guide has. */
export interface RubyOptions {
	alignment?: StRubyAlign;
	/** Size of the reading, in points (1 to 1638). */
	sizePt?: number;
	/** Distance of the reading above the base, in points (0 to 1638). */
	raisePt?: number;
	/** Size of the base text, in points. */
	baseSizePt?: number;
	/** The font of the reading; the empty string removes it. */
	fontFamily?: string;
	language?: string;
}

/** The longest base or reading, in characters. */
export const RUBY_MAX_TEXT = 100;
const LANGUAGE = /^[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){0,3}$/;
const PR_ORDER = ['rubyAlign', 'hps', 'hpsRaise', 'hpsBaseText', 'lid', 'dirty'];
const HALF_POINT_FIELDS = [
	['hps', 'sizePt', 1],
	['hpsRaise', 'raisePt', 0],
	['hpsBaseText', 'baseSizePt', 1],
] as const;

function lineOf(value: string, what: string): string {
	if (!value || [...value].length > RUBY_MAX_TEXT || /[\p{Cc}\u2028\u2029]/u.test(value))
		throw new Error(`A phonetic guide ${what} is one line of 1 to ${RUBY_MAX_TEXT} characters.`);
	return value;
}

function halfPointsOf(points: number, min: number, name: string): string {
	if (!Number.isFinite(points) || points < min || points > RUBY_MAX_POINTS)
		throw new Error(`A phonetic guide ${name} is ${min} to ${RUBY_MAX_POINTS} points.`);
	return String(Math.round(points * 2));
}

function setVal(doc: XmlDocument, props: XmlElement, name: string, value: string): void {
	let element = first(props, name);
	if (!element) props.appendChild((element = makeW(doc, name)));
	element.setAttributeNS(WORD_NS, 'w:val', value);
}

/** Puts the guide properties in the order the schema requires, unknown ones last. */
function orderPr(props: XmlElement): void {
	const rank = (element: XmlElement) => {
		const at = PR_ORDER.indexOf(element.localName);
		return at < 0 ? PR_ORDER.length : at;
	};
	for (const child of [...elements(props)].sort((a, b) => rank(a) - rank(b)))
		props.appendChild(child);
}

function applyOptions(doc: XmlDocument, node: XmlElement, options: RubyOptions): void {
	let props = first(node, 'rubyPr');
	if (!props) node.insertBefore((props = makeW(doc, 'rubyPr')), node.firstChild);
	if (options.alignment !== undefined) {
		if (!isStRubyAlign(options.alignment)) throw new Error('Unknown phonetic guide alignment.');
		setVal(doc, props, 'rubyAlign', options.alignment);
	}
	for (const [element, key, min] of HALF_POINT_FIELDS) {
		const value = options[key];
		if (value !== undefined) setVal(doc, props, element, halfPointsOf(value, min, key));
	}
	if (options.language !== undefined) {
		if (!LANGUAGE.test(options.language)) throw new Error('Unknown phonetic guide language.');
		setVal(doc, props, 'lid', options.language);
	}
	orderPr(props);
	if (options.sizePt !== undefined) setReadingSize(doc, node, options.sizePt);
	if (options.fontFamily !== undefined && first(node, 'rt'))
		setReadingFont(doc, node, options.fontFamily);
}

/** Word draws the reading at the `w:sz` of its runs, whatever `w:hps` says; it writes both alike. */
function setReadingSize(doc: XmlDocument, node: XmlElement, sizePt: number): void {
	const rt = first(node, 'rt');
	for (const run of rt ? children(rt, 'r') : []) {
		let props = first(run, 'rPr');
		if (!props) run.insertBefore((props = makeW(doc, 'rPr')), run.firstChild);
		const size = halfPointsOf(sizePt, 1, 'sizePt');
		setVal(doc, props, 'sz', size);
		if (first(props, 'szCs')) setVal(doc, props, 'szCs', size);
		orderChildren(props, RPR_ORDER);
	}
}

function setReadingFont(doc: XmlDocument, node: XmlElement, family: string): void {
	if (family.length > 64 || /[\p{Cc}"<>&]/u.test(family))
		throw new Error('A phonetic guide font is a name of up to 64 characters.');
	for (const run of children(first(node, 'rt')!, 'r')) {
		let props = first(run, 'rPr');
		if (!props && !family) continue;
		if (!props) run.insertBefore((props = makeW(doc, 'rPr')), run.firstChild);
		let fonts = first(props, 'rFonts');
		if (!fonts && family) {
			fonts = makeW(doc, 'rFonts');
			const style = first(props, 'rStyle');
			props.insertBefore(fonts, style ? style.nextSibling : props.firstChild);
		}
		if (!fonts) continue;
		for (const name of ['ascii', 'hAnsi', 'eastAsia'])
			if (family) {
				fonts.setAttributeNS(WORD_NS, `w:${name}`, family);
				// A theme font wins over the name beside it (ECMA-376 17.3.2.26).
				fonts.removeAttributeNS(WORD_NS, `${name}Theme`);
			} else fonts.removeAttributeNS(WORD_NS, name);
		if (!family && !fonts.attributes.length) props.removeChild(fonts);
	}
}

function tierRun(doc: XmlDocument, text: string, format: Partial<TextRun> | undefined): XmlElement {
	const run = makeW(doc, 'r');
	const direct: Record<string, unknown> = {};
	// The source XML carries what the model does not hold: a gradient fill, 3-D.
	for (const key of [
		...DIRECT_RUN_PROPERTY_KEYS,
		'sourceRunPropertiesXml',
		'restoredRunPropertiesXml',
	] as const)
		if (format?.[key] !== undefined) direct[key] = format[key];
	writeRunPropertiesOf(doc, run, { text, ...direct });
	const t = makeW(doc, 't');
	if (/^\s|\s$/.test(text))
		t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
	t.textContent = text;
	run.appendChild(t);
	return run;
}

/**
 * The size and offset Word 16 gives a guide over text of `baseSizePt`, measured from 8 to 72 pt:
 * half the size in whole points, raised by one point less than it.
 */
export function rubyDefaults(baseSizePt: number): { sizePt: number; raisePt: number } {
	const whole = Math.floor(baseSizePt);
	return { sizePt: Math.max(1, whole / 2), raisePt: Math.max(0, whole - 1) };
}

/**
 * A new guide over `base`, whose base run has the formatting of the text it replaces. Word writes
 * every guide property; the ones not given are the usual: centred, at
 * `rubyDefaults`.
 */
export function createRubyGuide(
	base: string,
	annotation: string,
	options: RubyOptions & { baseSizePt: number },
	format?: Partial<TextRun>,
): RubyGuide {
	lineOf(base, 'base');
	lineOf(annotation, 'reading');
	const doc = parseXml(`<w:ruby xmlns:w="${WORD_NS}"/>`);
	const node = doc.documentElement;
	const props = makeW(doc, 'rubyPr');
	node.appendChild(props);
	// The text can have a language that is no such tag (`x-none`, `es-ES_tradnl`).
	const language =
		[format?.eastAsiaLanguage, format?.language].find((tag) => tag && LANGUAGE.test(tag)) ??
		'en-US';
	const rt = makeW(doc, 'rt');
	rt.appendChild(tierRun(doc, annotation, undefined));
	const rubyBase = makeW(doc, 'rubyBase');
	rubyBase.appendChild(tierRun(doc, base, format));
	node.appendChild(rt);
	node.appendChild(rubyBase);
	applyOptions(doc, node, {
		alignment: 'center',
		...rubyDefaults(options.baseSizePt),
		language,
		...options,
	});
	const guide = parseRuby(parseXml(buildXml(node)).documentElement);
	if (!guide) throw new Error('Cannot make a phonetic guide of this text.');
	return guide;
}

/** `ruby` with the properties of `options` changed; its text and the formatting of its runs stay. */
export function restyleRubyGuide(ruby: RubyGuide, options: RubyOptions): RubyGuide {
	const doc = parseXml(ruby.sourceXml);
	applyOptions(doc, doc.documentElement, options);
	const guide = parseRuby(parseXml(buildXml(doc.documentElement)).documentElement);
	if (!guide) throw new Error('Cannot restyle this phonetic guide.');
	return guide;
}

/** The base text of a guide as ordinary runs, each keeping the properties it had in the guide. */
export function rubyBaseRuns(ruby: RubyGuide): TextRun[] {
	const node = parseXml(ruby.sourceXml).documentElement;
	return children(first(node, 'rubyBase')!, 'r').map((run) => {
		const props = first(run, 'rPr');
		return {
			text: children(run, 't').map(textContent).join(''),
			...parseDirectRunProperties(props),
			...(props && runPropertiesHaveUnknownContent(props)
				? { sourceRunPropertiesXml: buildXml(props) }
				: {}),
		};
	});
}
