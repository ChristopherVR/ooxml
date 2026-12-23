import type { SnapshotOverlaps } from '../../collab/merge-overlaps';
import type { SnapshotResolver } from '../../collab/merge-values';
import type { MergeOverlapStep } from '../../text/merge-overlap';
import { mergeTextThreeWay } from '../../text/merge-three-way';
import { decodeXmlEntities } from '../../xml/lite-doc';
import { escapeText } from '../../xml/lite-node';
import { CELLS } from './schema';
import { scanContainer } from './scan';

/** Retain the exact Visio run markers. Fields and nested markup need a separate resolution. */
function runs(xml: string) {
	const span = scanContainer(xml, 'Text');
	if (!span || span.start || span.end !== xml.length || span.selfClosing) return;
	const tags = [xml.slice(0, span.openEnd)];
	const text: string[] = [];
	let start = span.openEnd;
	for (const child of span.children) {
		if (!['cp', 'pp', 'tp'].includes(child.name) || !child.selfClosing) return;
		text.push(xml.slice(start, child.start));
		tags.push(xml.slice(child.start, child.end));
		start = child.end;
	}
	text.push(xml.slice(start, span.closeStart));
	tags.push(xml.slice(span.closeStart));
	if (text.some((part) => part.includes('<'))) return;
	return { tags, text };
}

const TEXT = new RegExp(`^${CELLS}/(.+?)/(.+)/x/Text#0/xml$`, 'u');

/**
 * Asks which version of a shape's label to take when both changed it. Only labels that point to the
 * same formatting rows can stand in for each other: a row of one version may not be in the result.
 */
export const chooseShapeText =
	(
		overlaps: SnapshotOverlaps,
		place: (page: string, shape: string) => MergeOverlapStep[],
	): SnapshotResolver =>
	(base, local, remote, path, issues) => {
		const merged = mergeShapeText(base, local, remote, path, issues);
		const [, page, shape] = TEXT.exec(path) ?? [];
		if (merged || page === undefined || shape === undefined) return merged;
		const versions = [base, local, remote] as const;
		const labels = versions.map((xml) => (typeof xml === 'string' ? runs(xml) : undefined));
		const [before, mine, theirs] = labels;
		if (!mine || !theirs || (base !== undefined && !before)) return undefined;
		if (JSON.stringify(mine.tags) !== JSON.stringify(theirs.tags)) return undefined;
		return overlaps.settle(
			{
				part: path,
				place: place(page, shape),
				versions,
				show: (xml) => {
					const label = runs(String(xml))!;
					const text = label.text.map((part) => decodeXmlEntities(part) ?? part).join('');
					return { text: text.trimEnd(), properties: label.tags.slice(1, -1) };
				},
			},
			`Concurrent changes overlap at ${path}.`,
			issues,
		);
	};

/** Independent changes in the same shape's label can merge without flattening its formatting. */
export const mergeShapeText: SnapshotResolver = (base, local, remote, path) => {
	if (!path.startsWith(CELLS + '/') || !path.endsWith('/x/Text#0/xml')) return;
	if (typeof base !== 'string' || typeof local !== 'string' || typeof remote !== 'string') return;
	const b = runs(base);
	const l = runs(local);
	const r = runs(remote);
	if (!b || !l || !r || b.tags.length !== l.tags.length || b.tags.length !== r.tags.length) return;
	let xml = '';
	for (const [i, tag] of b.tags.entries()) {
		if (l.tags[i] !== tag || r.tags[i] !== tag) return;
		xml += tag;
		if (i === b.text.length) break;
		const before = b.text[i]!;
		const left = l.text[i]!;
		const right = r.text[i]!;
		if (left === right || before === right) xml += left;
		else if (before === left) xml += right;
		else {
			const a = decodeXmlEntities(before);
			const x = decodeXmlEntities(left);
			const y = decodeXmlEntities(right);
			if (a === undefined || x === undefined || y === undefined) return;
			const result = mergeTextThreeWay(a, x, y, { rejectInsertionTies: true });
			if (result.status !== 'merged') return;
			xml += escapeText(result.text);
		}
	}
	return { value: xml };
};
