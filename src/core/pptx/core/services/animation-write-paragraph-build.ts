/**
 * Write a by-paragraph text build the way PowerPoint does: one effect per
 * paragraph group, each targeting its paragraphs through
 * `p:spTgt/p:txEl/p:pRg` (ECMA-376 S19.5.86 CT_TLTextTargetElement), all
 * sharing the `@grpId` of the shape's `p:bldP build="p"` entry.
 *
 * Writing one whole-shape effect with `p:bldP build="p"` instead made
 * PowerPoint animate the whole text box at once, because PowerPoint plays the
 * effect nodes it finds, not the build entry.
 *
 * @module services/animation-write-paragraph-build
 */
import type { PptxElementAnimation, XmlObject } from '../types';
import { ensureArray, isXmlObject } from './native-animation-helpers';

/** An inclusive paragraph range, as `p:pRg/@st` and `@end` record it. */
export interface ParagraphRange {
	start: number;
	end: number;
}

/** Paragraph ranges of each shape that has text, keyed by the animation's `elementId`. */
export type ParagraphRangesByShape = ReadonlyMap<string, readonly ParagraphRange[]>;

/**
 * Group a text body's paragraphs into the steps of a by-paragraph build.
 *
 * Paragraphs are split on `"\n"` segments that are not soft line breaks
 * (`a:br`, `isLineBreak`). A step starts at each non-empty
 * paragraph whose outline level is below `buildLevel` (PowerPoint's "By 1st
 * level paragraphs" is level 1, so only top-level paragraphs start a step)
 * and runs to the last non-empty paragraph before the next step. Empty
 * paragraphs start no step, as in PowerPoint.
 */
export function paragraphBuildRanges(
	segments: ReadonlyArray<{
		text: string;
		paragraphLevel?: number | undefined;
		isLineBreak?: true | undefined;
	}>,
	buildLevel = 1,
): ParagraphRange[] {
	const paragraphs: { text: string; level: number }[] = [{ text: '', level: 0 }];
	let atStart = true;
	for (const segment of segments) {
		const current = paragraphs[paragraphs.length - 1]!;
		if (atStart) {
			current.level = segment.paragraphLevel ?? 0;
			atStart = false;
		}
		if (segment.text === '\n' && !segment.isLineBreak) {
			paragraphs.push({ text: '', level: 0 });
			atStart = true;
		} else {
			current.text += segment.text;
		}
	}

	const ranges: ParagraphRange[] = [];
	paragraphs.forEach((paragraph, index) => {
		if (paragraph.text.trim().length === 0) {
			return;
		}
		const last = ranges[ranges.length - 1];
		if (paragraph.level < buildLevel || !last) {
			ranges.push({ start: index, end: index });
		} else {
			last.end = index;
		}
	});
	return ranges;
}

/**
 * The paragraph steps an animation should be written as, or `undefined` when
 * it is written as one whole-shape effect (no by-paragraph build, or a text
 * body with fewer than two steps).
 */
export function paragraphRangesFor(
	anim: PptxElementAnimation,
	rangesByShape: ParagraphRangesByShape | undefined,
): readonly ParagraphRange[] | undefined {
	if (anim.sequence !== 'byParagraph') {
		return undefined;
	}
	const ranges = rangesByShape?.get(anim.elementId);
	return ranges && ranges.length > 1 ? ranges : undefined;
}

/** Every `p:spTgt` object under `value`. */
function shapeTargets(value: unknown, out: XmlObject[] = []): XmlObject[] {
	if (Array.isArray(value)) {
		for (const entry of value) {
			shapeTargets(entry, out);
		}
		return out;
	}
	if (!isXmlObject(value)) {
		return out;
	}
	for (const [key, child] of Object.entries(value)) {
		if (key === 'p:spTgt') {
			out.push(...ensureArray(child as XmlObject | XmlObject[]).filter(isXmlObject));
		}
		shapeTargets(child, out);
	}
	return out;
}

/** Point every behaviour aimed at `shapeId` under `node` at one paragraph range. */
export function targetParagraphRange(
	node: XmlObject,
	shapeId: string,
	range: ParagraphRange,
): void {
	for (const target of shapeTargets(node)) {
		if (String(target['@_spid'] ?? '') !== shapeId) {
			continue;
		}
		target['p:txEl'] = {
			'p:pRg': { '@_st': String(range.start), '@_end': String(range.end) },
		};
	}
}

/** The paragraph range the first behaviour under an effect `p:cTn` targets, if any. */
export function paragraphRangeOf(cTn: XmlObject): ParagraphRange | undefined {
	for (const target of shapeTargets(cTn)) {
		const txEl = target['p:txEl'];
		const pRg = isXmlObject(txEl) ? txEl['p:pRg'] : undefined;
		if (!isXmlObject(pRg)) {
			continue;
		}
		const start = Number.parseInt(String(pRg['@_st'] ?? '0'), 10);
		const end = Number.parseInt(String(pRg['@_end'] ?? pRg['@_st'] ?? '0'), 10);
		if (Number.isFinite(start) && Number.isFinite(end)) {
			return { start, end };
		}
	}
	return undefined;
}

/** Copy of `node` with every time node given a fresh `@id`. */
function renumbered(node: XmlObject, allocateId: () => number): XmlObject {
	const copy = structuredClone(node);
	const visit = (value: unknown): void => {
		if (Array.isArray(value)) {
			value.forEach(visit);
			return;
		}
		if (!isXmlObject(value)) {
			return;
		}
		for (const [key, child] of Object.entries(value)) {
			if (key === 'p:cTn' && isXmlObject(child) && child['@_id'] !== undefined) {
				child['@_id'] = String(allocateId());
			}
			visit(child);
		}
	};
	visit(copy);
	return copy;
}

/** The effect `p:cTn` (the one carrying `@presetClass`) inside a built effect node. */
export function effectCTnOf(node: XmlObject): XmlObject | undefined {
	let found: XmlObject | undefined;
	const visit = (value: unknown): void => {
		if (found) {
			return;
		}
		if (Array.isArray(value)) {
			value.forEach(visit);
			return;
		}
		if (!isXmlObject(value)) {
			return;
		}
		if (value['@_presetClass'] !== undefined) {
			found = value;
			return;
		}
		Object.values(value).forEach(visit);
	};
	visit(node);
	return found;
}

/**
 * Expand one built effect node into one node per paragraph step. The first
 * step reuses `effectNode` itself; every later step is a renumbered copy. Each
 * step keeps the effect's own `@nodeType`, so an "On Click" build waits for a
 * click before every paragraph and a "With/After Previous" build runs on.
 */
export function expandParagraphBuildNode(
	effectNode: XmlObject,
	shapeId: string,
	ranges: readonly ParagraphRange[],
	allocateId: () => number,
): XmlObject[] {
	return ranges.map((range, index) => {
		const node = index === 0 ? effectNode : renumbered(effectNode, allocateId);
		targetParagraphRange(node, shapeId, range);
		return node;
	});
}

/** True when the effect node waits for its own click (`@nodeType="clickEffect"`). */
export function startsOwnClick(effectNode: XmlObject): boolean {
	return effectCTnOf(effectNode)?.['@_nodeType'] === 'clickEffect';
}
