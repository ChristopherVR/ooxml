import { editedTextRuns } from './edit-text-runs';
import { isStRubyAlign, type StRubyAlign } from './generated/wml-simple-types';
import type { TextRun } from './model';
import { parseDirectRunProperties } from './run-properties';
import { parseHalfPoints } from './simple-types';
import {
	buildXml,
	children,
	elements,
	first,
	getW,
	importElement,
	named,
	parseXml,
	textContent,
	type XmlDocument,
	type XmlElement,
} from './xml';

/** One indivisible phonetic guide. Both tiers keep their original, independently styled runs. */
export interface RubyGuide {
	readonly sourceXml: string;
	readonly base: string;
	readonly annotation: string;
	readonly alignment?: StRubyAlign;
	readonly language?: string;
	readonly sizePt?: number;
	readonly baseSizePt?: number;
	readonly raisePt?: number;
	/** The font of the reading (`w:rFonts` of its first run), when it names one. */
	readonly fontFamily?: string;
}

/** Word's limit on a size or offset, in points (`ST_HpsMeasure` allows more; nothing draws it). */
export const RUBY_MAX_POINTS = 1638;
const boundedPoints = (halfPoints: number | undefined): number | undefined =>
	halfPoints !== undefined && halfPoints <= RUBY_MAX_POINTS * 2 ? halfPoints / 2 : undefined;

/** Only text runs can travel as a self-contained guide. Fields, drawings and ranges need slots. */
function tier(node: XmlElement | undefined): XmlElement[] | undefined {
	if (!node) return undefined;
	const texts: XmlElement[] = [];
	for (const run of elements(node)) {
		if (!named(run, 'r')) return undefined;
		for (const child of elements(run)) {
			if (named(child, 'rPr')) continue;
			if (!named(child, 't') || elements(child).length) return undefined;
			texts.push(child);
		}
	}
	return texts.length ? texts : undefined;
}

export function parseRuby(node: XmlElement): RubyGuide | undefined {
	if (!named(node, 'ruby')) return undefined;
	const props = first(node, 'rubyPr');
	const base = tier(first(node, 'rubyBase'));
	const rt = tier(first(node, 'rt'));
	if (!base || !rt || elements(node).length !== (props ? 3 : 2)) return undefined;
	const value = (name: string) => getW(first(props, name), 'val');
	const alignment = value('rubyAlign');
	const language = value('lid');
	const size = boundedPoints(parseHalfPoints(value('hps')));
	const baseSize = boundedPoints(parseHalfPoints(value('hpsBaseText')));
	const raise = boundedPoints(parseHalfPoints(value('hpsRaise')));
	const font = getW(first(first(first(first(node, 'rt'), 'r'), 'rPr'), 'rFonts'), 'ascii');
	return {
		sourceXml: buildXml(node),
		base: base.map(textContent).join(''),
		annotation: rt.map(textContent).join(''),
		...(isStRubyAlign(alignment) ? { alignment } : {}),
		...(language ? { language } : {}),
		...(size ? { sizePt: size } : {}),
		...(baseSize ? { baseSizePt: baseSize } : {}),
		...(raise !== undefined ? { raisePt: raise } : {}),
		...(font && font.length <= 64 ? { fontFamily: font } : {}),
	};
}

function readGuide(xml: string) {
	const node = parseXml(xml).documentElement;
	const guide = node && parseRuby(node);
	if (!node || !guide) throw new Error('Cannot save an unsupported Word phonetic guide.');
	return { node, guide };
}

export function writeRuby(doc: XmlDocument, ruby: RubyGuide): XmlElement {
	const { node, guide } = readGuide(ruby.sourceXml);
	for (const key of [
		'base',
		'annotation',
		'alignment',
		'language',
		'sizePt',
		'baseSizePt',
		'raisePt',
		'fontFamily',
	] as const) {
		// A collaborator on an earlier version shares guides without the font of the reading.
		if (key === 'fontFamily' && ruby[key] === undefined) continue;
		if (guide[key] !== ruby[key])
			throw new Error('The phonetic guide no longer matches its source. Use editRubyText.');
	}
	return importElement(doc, node);
}

/** Reuse the normal Word run resolver for the fonts and formatting inside each tier. */
export function rubyRuns(ruby: RubyGuide, defaultSizePt: number) {
	const { node } = readGuide(ruby.sourceXml);
	const baseSize = ruby.baseSizePt ?? defaultSizePt;
	function runs(name: string, size: number): TextRun[] {
		return children(first(node, name)!, 'r').map((run) => ({
			text: children(run, 't').map(textContent).join(''),
			fontSize: size,
			...(ruby.language ? { eastAsiaLanguage: ruby.language } : {}),
			...parseDirectRunProperties(first(run, 'rPr')),
		}));
	}
	return {
		align:
			ruby.alignment === 'left'
				? ('l' as const)
				: ruby.alignment === 'right'
					? ('r' as const)
					: ('c' as const),
		...(ruby.alignment === 'distributeLetter' || ruby.alignment === 'distributeSpace'
			? { distribution: ruby.alignment }
			: {}),
		operands: [
			{ offsetPt: 0, runs: runs('rubyBase', baseSize) },
			{ offsetPt: ruby.raisePt ?? baseSize, runs: runs('rt', ruby.sizePt ?? baseSize / 2) },
		] as const,
	};
}

/** Replace one or both tiers while retaining the run properties of unchanged text. */
export function editRubyText(
	ruby: RubyGuide,
	edit: { base?: string; annotation?: string },
): RubyGuide {
	const { node, guide } = readGuide(ruby.sourceXml);
	for (const [name, key] of [
		['rubyBase', 'base'],
		['rt', 'annotation'],
	] as const) {
		const value = edit[key];
		if (value === undefined || value === guide[key]) continue;
		if (!value || /[\r\n\t]/.test(value))
			throw new Error('Editing a phonetic guide requires a single, nonempty line of text.');
		const texts = tier(first(node, name))!;
		const before = texts.map(textContent);
		const after = texts.length === 1 ? [value] : editedTextRuns(before, value);
		for (const [index, text] of texts.entries()) {
			const next = after[index]!;
			if (next === before[index]) continue;
			text.textContent = next;
			if (/^\s|\s$/.test(next))
				text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
		}
	}
	return parseRuby(node)!;
}
