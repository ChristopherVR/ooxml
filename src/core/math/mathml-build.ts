/**
 * The structures of Office Math that the MathML reader writes, and which characters over or under a
 * base are an accent, a line or a brace.
 *
 * @module math/mathml-build
 */
import { value } from './mathml-row';
import type { OmmlNode } from './omml-node';

export const run = (text: string, properties?: OmmlNode): OmmlNode => ({
	'm:r': { ...(properties && { 'm:rPr': properties }), 'm:t': text },
});
export const upright = (text: string): OmmlNode => run(text, { 'm:sty': value('p') });
export const words = (text: string): OmmlNode => run(text, { 'm:nor': value('1') });

/** The named spaces of MathML, in eighteenths of an em. */
const NAMED_SPACES = [
	'veryverythin',
	'verythin',
	'thin',
	'medium',
	'thick',
	'verythick',
	'veryverythick',
];

/** A length in ems, for a space; `undefined` for one that cannot be told. */
export function ems(length = ''): number | undefined {
	const name = /^(?<name>[a-z]{4,13})mathspace$/u.exec(length.trim())?.groups?.['name'];
	if (name) return (NAMED_SPACES.indexOf(name) + 1) / 18 || undefined;
	const { size, unit } =
		/^(?<size>-?\d{0,6}(?:\.\d{1,6})?)(?<unit>em|ex|px|pt)$/u.exec(length.trim())?.groups ?? {};
	if (!size) return undefined;
	return Number(size) / ({ em: 1, ex: 2, px: 16, pt: 12 }[unit!] ?? 1);
}

export const root = (content: OmmlNode, degree?: OmmlNode): OmmlNode => ({
	'm:rad': {
		...(!degree && { 'm:radPr': { 'm:degHide': value('1') } }),
		'm:deg': degree ?? {},
		'm:e': content,
	},
});

export function withScripts(
	base: OmmlNode,
	sub: OmmlNode | undefined,
	sup: OmmlNode | undefined,
	isStacked: boolean,
): OmmlNode {
	if (isStacked) {
		const lower = sub ? { 'm:limLow': { 'm:e': base, 'm:lim': sub } } : base;
		return sup ? { 'm:limUpp': { 'm:e': lower, 'm:lim': sup } } : lower;
	}
	if (sub && sup) return { 'm:sSubSup': { 'm:e': base, 'm:sub': sub, 'm:sup': sup } };
	if (sub) return { 'm:sSub': { 'm:e': base, 'm:sub': sub } };
	return sup ? { 'm:sSup': { 'm:e': base, 'm:sup': sup } } : base;
}

/** What `<menclose>` draws around its content, as far as Office Math has it. */
export function enclosed(notation: string | undefined, content: OmmlNode): OmmlNode {
	const drawn = new Set((notation ?? 'longdiv').toLowerCase().trim().split(/\s+/u));
	if (drawn.has('radical')) return root(content);
	if (drawn.size === 1 && (drawn.has('top') || drawn.has('bottom'))) {
		const position = value(drawn.has('top') ? 'top' : 'bot');
		return { 'm:bar': { 'm:barPr': { 'm:pos': position }, 'm:e': content } };
	}
	const isBox = ['box', 'roundedbox', 'circle'].some((name) => drawn.has(name));
	const properties: OmmlNode = {};
	let count = isBox ? 1 : 0;
	for (const [name, hide] of [
		['top', 'm:hideTop'],
		['bottom', 'm:hideBot'],
		['left', 'm:hideLeft'],
		['right', 'm:hideRight'],
	] as const) {
		if (drawn.has(name)) count++;
		else if (!isBox) properties[hide] = value('1');
	}
	for (const [name, strike] of [
		['horizontalstrike', 'm:strikeH'],
		['verticalstrike', 'm:strikeV'],
		['updiagonalstrike', 'm:strikeBLTR'],
		['downdiagonalstrike', 'm:strikeTLBR'],
	] as const) {
		if (!drawn.has(name)) continue;
		properties[strike] = value('1');
		count++;
	}
	if (count === 0) return content;
	const hasProperties = Object.keys(properties).length > 0;
	return {
		'm:borderBox': { ...(hasProperties && { 'm:borderBoxPr': properties }), 'm:e': content },
	};
}

const OVER_ACCENTS: Readonly<Record<string, string>> = {
	'^': '\u0302',
	ˆ: '\u0302',
	'~': '\u0303',
	'˜': '\u0303',
	'∼': '\u0303',
	ˉ: '\u0305',
	'.': '\u0307',
	'˙': '\u0307',
	'..': '\u0308',
	'¨': '\u0308',
	'⃛': '\u20db',
	ˇ: '\u030c',
	'´': '\u0301',
	'`': '\u0300',
	'˘': '\u0306',
	'→': '\u20d7',
	'⃗': '\u20d7',
	'←': '\u20d6',
	'⃖': '\u20d6',
};
const COMBINING = /^[\u0300-\u0308\u030a-\u030c\u20d0-\u20dc]$/u;
const LINES = new Set(['¯', '‾', '―', '─', '_', 'ˍ', '\u0304', '\u0305', '\u0332']);
const GROUPING = { over: new Set(['⏞', '⏜', '⎴']), under: new Set(['⏟', '⏝', '⎵']) };

/**
 * `base` with the accent, the line or the brace `mark` `over` or `under` it; `undefined` when the
 * character is none of them. A macron that does not stretch is an accent, one that does a line.
 */
export function markedNode(
	base: OmmlNode,
	mark: string,
	place: 'over' | 'under',
	isStretched: boolean,
): OmmlNode | undefined {
	const isMacron = place === 'over' && mark === '¯' && !isStretched;
	if (LINES.has(mark) && !isMacron) {
		const position = value(place === 'over' ? 'top' : 'bot');
		return { 'm:bar': { 'm:barPr': { 'm:pos': position }, 'm:e': base } };
	}
	if (GROUPING[place].has(mark)) {
		const properties: OmmlNode = { 'm:chr': value(mark) };
		if (place === 'over') properties['m:pos'] = value('top');
		return { 'm:groupChr': { 'm:groupChrPr': properties, 'm:e': base } };
	}
	const accent = isMacron
		? '\u0305'
		: ((Object.hasOwn(OVER_ACCENTS, mark) ? OVER_ACCENTS[mark] : undefined) ??
			(COMBINING.test(mark) ? mark : undefined));
	return place === 'over' && accent
		? { 'm:acc': { 'm:accPr': { 'm:chr': value(accent) }, 'm:e': base } }
		: undefined;
}
