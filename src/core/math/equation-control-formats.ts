/**
 * Equations whose control characters (`m:ctrlPr`: a fraction's bar, a radical's sign, brackets) are
 * formatted differently from each other or with more than the math font. Linear text cannot spell
 * that, so the editor keeps each structure's format beside the text. An edited structure is taken
 * for the source structure of the same kind it shares most characters with; one that is new takes
 * the format of the structure before it, as a new character does.
 */
import { orderedEntries, rebuild } from './equation-canonical';
import { characterFormats, matched } from './equation-run-formats';
import { readRunText } from './index';
import type { OmmlNode } from './index';
import { STRUCTURES } from './omml-node';

/** A structure, its control format, and the characters it spans (`from` up to `to`). */
interface Structure {
	tag: string;
	from: number;
	to: number;
	control?: OmmlNode;
}

/** The control format of every structure of an equation, in document order, and its characters. */
export interface ControlFormats {
	text: readonly string[];
	structures: readonly Structure[];
}

/** An equation with more structures stays read-only: matching costs the product of their counts. */
export const MAX_CONTROL_STRUCTURES = 200;

const isNode = (value: unknown): value is OmmlNode =>
	Boolean(value) && typeof value === 'object' && !Array.isArray(value);

/** The `w:rPr` of a structure's `m:ctrlPr`; null when it holds something else. */
function controlOf(structure: OmmlNode, tag: string): OmmlNode | null | undefined {
	const props = structure[`${tag}Pr`];
	const control = isNode(props) ? props['m:ctrlPr'] : undefined;
	if (control === undefined || control === '') return undefined;
	if (!isNode(control)) return null;
	const entries = orderedEntries(control);
	if (!entries.length) return undefined;
	const [key, format] = entries[0]!;
	if (entries.length !== 1 || key !== 'w:rPr') return null;
	return isNode(format) ? format : undefined;
}

/**
 * The control formats of `math`; undefined when a control character's format is not a structure's
 * own (an argument can carry one too), or the equation is too long to match.
 */
export function controlFormats(math: OmmlNode): ControlFormats | undefined {
	const text = characterFormats(math)?.text;
	if (!text) return undefined;
	const structures: Structure[] = [];
	let at = 0;
	const visit = (node: OmmlNode): boolean =>
		orderedEntries(node).every(([tag, value]) => {
			if (tag === 'm:ctrlPr') return false;
			if (tag === 'm:r') {
				if (isNode(value)) at += [...readRunText(value)].length;
				return true;
			}
			if (!isNode(value) || /Pr$/.test(tag)) return true;
			if (!STRUCTURES.has(tag)) return visit(value);
			const control = controlOf(value, tag);
			if (control === null || structures.length === MAX_CONTROL_STRUCTURES) return false;
			const structure: Structure = { tag, from: at, to: at, ...(control && { control }) };
			structures.push(structure);
			const plain = visit(value);
			structure.to = at;
			return plain;
		});
	return visit(math) ? { text, structures } : undefined;
}

/** For each structure of `after`, the index of the one of `before` it still is, or -1. */
function matchedStructures(before: ControlFormats, after: ControlFormats): number[] {
	const characters = matched(before.text, after.text);
	// How many kept characters stand before each place of either text; both run in the same order.
	const keptAfter = [0];
	const isKept = before.text.map(() => 0);
	for (const index of characters) {
		keptAfter.push(keptAfter.at(-1)! + (index < 0 ? 0 : 1));
		if (index >= 0) isKept[index] = 1;
	}
	const keptBefore = [0];
	for (const kept of isKept) keptBefore.push(keptBefore.at(-1)! + kept);

	const pairs: { next: number; old: number; score: number }[] = [];
	after.structures.forEach((now, next) => {
		before.structures.forEach((was, old) => {
			if (was.tag !== now.tag) return;
			const shared =
				Math.min(keptAfter[now.to]!, keptBefore[was.to]!) -
				Math.max(keptAfter[now.from]!, keptBefore[was.from]!);
			if (shared <= 0) return;
			const all = now.to - now.from + (was.to - was.from) - shared;
			pairs.push({ next, old, score: shared / all });
		});
	});
	pairs.sort((a, b) => b.score - a.score || a.next - b.next || a.old - b.old);
	const result = after.structures.map(() => -1);
	const used = new Set<number>();
	for (const { next, old } of pairs) {
		if (result[next]! >= 0 || used.has(old)) continue;
		result[next] = old;
		used.add(old);
	}
	// Structures without a character in common (empty ones) are told apart by their place.
	const sameKinds =
		before.structures.length === after.structures.length &&
		before.structures.every(({ tag }, index) => after.structures[index]!.tag === tag);
	if (sameKinds)
		result.forEach((old, index) => {
			if (old < 0 && !used.has(index)) result[index] = index;
		});
	return result;
}

/**
 * `math`, built from edited linear text, with the control formats of `source` on its structures.
 * Undefined when it is too long to match.
 */
export function withControlFormats(math: OmmlNode, source: ControlFormats): OmmlNode | undefined {
	const now = controlFormats(math);
	if (!now) return undefined;
	let last = source.structures[0]?.control;
	const controls = matchedStructures(source, now).map((index) =>
		index < 0 ? last : (last = source.structures[index]!.control),
	);
	let at = 0;
	const visit = (node: OmmlNode): OmmlNode =>
		rebuild(
			orderedEntries(node).map(([tag, value]): [string, unknown] => {
				if (!isNode(value) || tag === 'm:r' || /Pr$/.test(tag)) return [tag, value];
				if (!STRUCTURES.has(tag)) return [tag, visit(value)];
				const control = controls[at++];
				const inner = visit(value);
				if (!control) return [tag, inner];
				const { [`${tag}Pr`]: props, ...rest } = inner;
				// The control format is the last of a structure's properties, and they come first.
				const own = { ...(isNode(props) && props), 'm:ctrlPr': { 'w:rPr': control } };
				return [tag, { [`${tag}Pr`]: own, ...rest }];
			}),
		);
	return visit(math);
}
