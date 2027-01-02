/**
 * Equations whose runs are formatted differently (one bold term, a coloured symbol). Linear text
 * has no spelling for that, so the editor keeps each character's format beside the text: once the
 * edited text is built up again, the characters that are still there take their formats back, and
 * new ones take the format of the character before them.
 */
import { orderedEntries, plainRun, rebuild } from './equation-canonical';
import { readRunText } from './index';
import type { OmmlNode } from './index';
import { mathAttribute } from './omml-node';

/** A run's math alphabet (`m:scr`, such as `double-struck`) and style (`m:sty`, such as `b`). */
interface MathStyle {
	script?: string;
	style?: string;
}

/** A run's `w:rPr` and, when they are kept here too, its math styles. */
interface CharacterFormat {
	word?: OmmlNode;
	math?: MathStyle;
}

/** The format of every character of an equation, in document order. */
export interface CharacterFormats {
	text: readonly string[];
	formats: readonly CharacterFormat[];
}

/** Longer equations than this stay read-only: matching characters costs their lengths' product. */
const MAX_CHARACTERS = 1000;

const isNode = (value: unknown): value is OmmlNode =>
	Boolean(value) && typeof value === 'object' && !Array.isArray(value);

/** The math styles of a run's `m:rPr` that linear text cannot spell. */
function mathStyle(props: unknown): MathStyle | undefined {
	// Normal text takes no math style: such a run is left for the notation to refuse.
	if (!isNode(props) || props['m:nor'] !== undefined) return undefined;
	const of = (key: string) => {
		const value = isNode(props[key]) ? mathAttribute(props[key], 'val') : undefined;
		return typeof value === 'string' ? value : undefined;
	};
	const [script, style] = [of('m:scr'), of('m:sty')];
	return script || style ? { ...(script && { script }), ...(style && { style }) } : undefined;
}

/** `math` with its runs' math styles left out; undefined when it has none. */
export function withoutMathStyles(math: OmmlNode): OmmlNode | undefined {
	let found = false;
	const visit = (node: OmmlNode): OmmlNode =>
		rebuild(
			orderedEntries(node).map(([tag, value]): [string, unknown] => {
				if (!isNode(value)) return [tag, value];
				if (tag !== 'm:r') return [tag, visit(value)];
				const { 'm:rPr': props, ...rest } = value;
				if (!isNode(props) || !mathStyle(props)) return [tag, value];
				found = true;
				const { 'm:sty': _style, 'm:scr': _script, ...other } = props;
				return [tag, Object.keys(other).length ? { 'm:rPr': other, ...rest } : rest];
			}),
		);
	const plain = visit(math);
	return found ? plain : undefined;
}

/**
 * `source` without the styles the notation gives the same characters itself (the upright name of a
 * function in `built`), so text typed after them does not take those.
 */
export function withoutBuiltStyles(source: CharacterFormats, built: OmmlNode): CharacterFormats {
	const own = characterFormats(built, true);
	if (!own) return source;
	const plain = new Map<CharacterFormat, CharacterFormat>();
	const formats = source.formats.map((format, index) => {
		if (!format.math || !own.formats[index]?.math?.style) return format;
		const known = plain.get(format);
		if (known) return known;
		const { math: _math, ...rest } = format;
		plain.set(format, rest);
		return rest;
	});
	return plain.size ? { ...source, formats } : source;
}

/**
 * Each character's format, with its math styles when `styles` is set; undefined when a run
 * holds more than text or there are too many.
 */
export function characterFormats(math: OmmlNode, styles = false): CharacterFormats | undefined {
	const text: string[] = [];
	const formats: CharacterFormat[] = [];
	const visit = (node: OmmlNode): boolean =>
		orderedEntries(node).every(([tag, value]) => {
			if (!isNode(value)) return true;
			if (tag !== 'm:r') return /Pr$/.test(tag) || visit(value);
			if (!plainRun(value)) return false;
			const word = value['w:rPr'];
			const style = styles ? mathStyle(value['m:rPr']) : undefined;
			const format = { ...(isNode(word) && { word }), ...(style && { math: style }) };
			for (const char of readRunText(value)) {
				text.push(char);
				formats.push(format);
			}
			return text.length <= MAX_CHARACTERS;
		});
	return visit(math) ? { text, formats } : undefined;
}

/** For each character of `after`, the index of the character of `before` it still is, or -1. */
export function matched(before: readonly string[], after: readonly string[]): number[] {
	const result = after.map(() => -1);
	let start = 0;
	while (start < before.length && start < after.length && before[start] === after[start])
		result[start] = start++;
	let oldEnd = before.length;
	let newEnd = after.length;
	while (oldEnd > start && newEnd > start && before[oldEnd - 1] === after[newEnd - 1])
		result[--newEnd] = --oldEnd;
	const [rows, columns] = [oldEnd - start, newEnd - start];
	if (!rows || !columns) return result;
	// The longest common subsequence of what is left.
	const width = columns + 1;
	const lengths = new Uint16Array((rows + 1) * width);
	for (let row = rows - 1; row >= 0; row--)
		for (let column = columns - 1; column >= 0; column--)
			lengths[row * width + column] =
				before[start + row] === after[start + column]
					? lengths[(row + 1) * width + column + 1]! + 1
					: Math.max(lengths[(row + 1) * width + column]!, lengths[row * width + column + 1]!);
	for (let row = 0, column = 0; row < rows && column < columns;) {
		if (before[start + row] === after[start + column]) result[start + column++] = start + row++;
		else if (lengths[(row + 1) * width + column]! >= lengths[row * width + column + 1]!) row++;
		else column++;
	}
	return result;
}

/**
 * `math` with the formats of `source` on its characters, its runs split where they differ.
 * Undefined when the edited equation is too long to match.
 */
export function withCharacterFormats(
	math: OmmlNode,
	source: CharacterFormats,
): OmmlNode | undefined {
	const now = characterFormats(math);
	if (!now) return undefined;
	const none: CharacterFormat = {};
	let last = source.formats[0] ?? none;
	const formats = matched(source.text, now.text).map((index) =>
		index < 0 ? last : (last = source.formats[index] ?? none),
	);
	let at = 0;
	const visit = (node: OmmlNode): OmmlNode =>
		rebuild(
			orderedEntries(node).flatMap(([tag, value]): [string, unknown][] => {
				if (!isNode(value) || /Pr$/.test(tag)) return [[tag, value]];
				if (tag !== 'm:r') return [[tag, visit(value)]];
				const pieces: { format: CharacterFormat; text: string }[] = [];
				for (const char of readRunText(value)) {
					const format = formats[at++] ?? none;
					const piece = pieces.at(-1);
					if (piece && piece.format === format) piece.text += char;
					else pieces.push({ format, text: char });
				}
				const mathPr = value['m:rPr'];
				const own = isNode(mathPr) ? mathPr : {};
				return pieces.map(({ format: { word, math: look }, text }) => {
					// Normal text and a style the notation spells keep what they were built with.
					const styled =
						look &&
						own['m:sty'] === undefined &&
						own['m:scr'] === undefined &&
						own['m:nor'] === undefined;
					const { 'm:brk': brk, 'm:aln': aln, ...lead } = own;
					// `m:scr` and `m:sty` come before a break and an alignment point in the schema.
					const props = styled
						? {
								...lead,
								...(look.script && { 'm:scr': { '@_val': look.script } }),
								...(look.style && { 'm:sty': { '@_val': look.style } }),
								...(brk !== undefined && { 'm:brk': brk }),
								...(aln !== undefined && { 'm:aln': aln }),
							}
						: own;
					return [
						'm:r',
						{
							...(Object.keys(props).length > 0 && { 'm:rPr': props }),
							...(word && { 'w:rPr': word }),
							'm:t': text,
						},
					];
				});
			}),
		);
	return visit(math);
}
