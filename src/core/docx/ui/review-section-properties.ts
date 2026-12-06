import type { Node } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import { twipsToPixels } from '../../units/units';
import type { SectionProperties } from '../model';
import { resolveSectionPropertyRevision } from '../property-revisions';

const sectionsOf = (doc: Node): SectionProperties[] =>
	typeof doc.attrs.sections === 'string'
		? (JSON.parse(doc.attrs.sections) as SectionProperties[])
		: [];

/** A section property change (`w:sectPrChange`) as a review range over the section's last block. */
export interface SectionRevisionRange {
	id: string;
	author: string;
	from: number;
	to: number;
}

/** The section changes of the editor document, at the last top-level block of each section. */
export function sectionRevisionRanges(doc: Node): SectionRevisionRange[] {
	const sections = sectionsOf(doc);
	if (!sections.some((section) => section.formatRevision)) return [];
	const ends = new Map<string, { from: number; to: number }>();
	let last: { from: number; to: number } | undefined;
	doc.forEach((block, offset) => {
		last = { from: offset + 1, to: offset + block.nodeSize - 1 };
		if (typeof block.attrs.id === 'string' && block.attrs.id) ends.set(block.attrs.id, last);
	});
	return sections.flatMap((section, index) => {
		const revision = section.formatRevision;
		const at =
			(index === sections.length - 1 ? last : undefined) ?? ends.get(section.endsAtBlockId) ?? last;
		return revision && at ? [{ id: revision.id, author: revision.author, ...at }] : [];
	});
}

/**
 * Accepts or rejects the section changes with one of `ids` (all of them when omitted) on the
 * editor document's section layout; a rejected last section also restores the page geometry.
 */
export function resolveSectionRevisions(
	tr: Transaction,
	mode: 'accept' | 'reject',
	ids?: ReadonlySet<string>,
): boolean {
	const sections = sectionsOf(tr.doc);
	let changed = false;
	for (const section of sections)
		if (section.formatRevision && (!ids || ids.has(section.formatRevision.id))) {
			resolveSectionPropertyRevision(section, mode);
			changed = true;
		}
	if (!changed) return false;
	tr.setDocAttribute('sections', JSON.stringify(sections));
	const page = sections.at(-1);
	if (mode === 'reject' && page) {
		const px = (value: number) => twipsToPixels(value as never);
		tr.setDocAttribute('pageWidth', px(page.pageWidthTwips))
			.setDocAttribute('pageHeight', px(page.pageHeightTwips))
			.setDocAttribute('marginTop', px(page.marginTopTwips))
			.setDocAttribute('marginRight', px(page.marginRightTwips))
			.setDocAttribute('marginBottom', px(page.marginBottomTwips))
			.setDocAttribute('marginLeft', px(page.marginLeftTwips));
	}
	return true;
}
