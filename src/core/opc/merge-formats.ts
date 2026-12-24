// What a format says about the merge of its packages (`merge-graph.ts`).
import type { MergeOverlapStep, OverlapContent } from '../text/merge-overlap';
import { decodeXmlPartText } from '../xml/decode';
import type { OverlapRules } from '../xml/merge-overlap-content';
import type { XmlMergeOptions } from '../xml/merge-three-way';
import { elements, parseXml } from '../xml/xml';
import type { MergeRun } from './merge-graph';
import type { MergePackage } from './merge-package';
import { allElements, type GraphRules, type PartGraph, type Version } from './merge-refs';

export interface MergeFormat extends GraphRules {
	/** Gives new things of both versions ids of their own, such as two new footnotes. */
	prepare?: (graph: PartGraph) => void;
	/** Marks what names other content by such an id with a digest of it; the main part is next. */
	annotate?: (graph: PartGraph) => void;
	options: (logical: string) => XmlMergeOptions;
	rules: (logical: string, run: MergeRun) => OverlapRules;
	/** The place of a part that is only taken whole; `owner` is the merged part that names it. */
	place: (path: string, owner: string, run: MergeRun) => MergeOverlapStep[];
	/** What depends on the merged text comes last: a number for each kind of relationship. */
	order: (kind: string) => number;
	/** The version to take when only bookkeeping differs, such as the editing time. */
	settled?: (path: string, bytes: readonly (Uint8Array | undefined)[]) => Version | undefined;
	/** Whether a part is there as long as a version has it; what is in it depends on the text. */
	isKept?: (path: string) => boolean;
	/** Changes the versions of a part to suit the parts merged before it. */
	hasInputs?: (logical: string) => boolean;
	inputs?: (logical: string, docs: readonly (Element | undefined)[], run: MergeRun) => void;
	/** Changes a merged part before it is checked and written. */
	finish?: (logical: string, root: Element, run: MergeRun) => void;
	/** What is wrong with a part, as one text for each fault. */
	faults?: (logical: string, root: Element) => readonly string[];
	/** Removes a link to a part that is not in the merged file; false when it cannot go. */
	unlink?: (element: Element) => boolean;
}

/** The text of a part and its size, for a preview. */
export function describePart(pack: MergePackage, path: string, digest: string): OverlapContent {
	const bytes = pack.bytes(path);
	const name = path.slice(path.lastIndexOf('/') + 1);
	const properties = [`${name}: ${bytes.length} bytes (SHA-256 ${digest.slice(0, 8)}\u2026)`];
	let text = '';
	if (/\+xml$|\/xml$/u.test(pack.type(path) ?? '') || path.endsWith('.xml'))
		try {
			const root = parseXml(decodeXmlPartText(bytes, true)).documentElement;
			text = allElements(root)
				.filter((node) => !elements(node).length && node.textContent?.trim())
				.slice(0, 500)
				.map((node) => node.textContent!.trim())
				.join(' ');
		} catch {
			// Shown by its size alone.
		}
	return { text, properties };
}
