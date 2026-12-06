import type { EditorState, Transaction } from 'prosemirror-state';
import { DocAttrStep, type Step } from 'prosemirror-transform';
import type { Revision, SectionProperties } from '../model';
import { priorSectionProperties } from '../property-revisions';

/** Document attributes a page setup change writes along with the section layout. */
const PAGE_ATTRIBUTES = new Set([
	'pageWidth',
	'pageHeight',
	'marginTop',
	'marginRight',
	'marginBottom',
	'marginLeft',
	'sections',
	'sectionParts',
	'evenAndOddHeaders',
]);
/** Section fields whose changes Word records as a section property revision. */
const TRACKED = [
	'type',
	'pageWidthTwips',
	'pageHeightTwips',
	'orientation',
	'marginTopTwips',
	'marginRightTwips',
	'marginBottomTwips',
	'marginLeftTwips',
	'headerDistanceTwips',
	'footerDistanceTwips',
	'gutterTwips',
	'columns',
	'verticalAlign',
	'titlePage',
	'lineNumbering',
	'lineNumberSettings',
	'pageNumbering',
	'pageBorders',
	'documentLineGrid',
] as const satisfies readonly (keyof SectionProperties)[];

const parse = (json: unknown): SectionProperties[] =>
	typeof json === 'string' ? (JSON.parse(json) as SectionProperties[]) : [];
const value = (item: unknown) => JSON.stringify(item ?? null);

/**
 * The section revision after an edit: the earliest prior value of every property changed so far
 * (a value that was unset is recorded as `null`), or none once every property is back to it.
 */
function nextRevision(
	before: SectionProperties,
	after: SectionProperties,
	author: string,
	date: string,
	nextId: () => string,
): Revision | undefined | null {
	const pending = after.formatRevision ?? before.formatRevision;
	// An unset prior value is kept as `null` so it survives the editor's JSON.
	const prior: Record<string, unknown> = Object.fromEntries(
		Object.entries(pending ? (priorSectionProperties(pending) ?? {}) : {}).map(([key, item]) => [
			key,
			item ?? null,
		]),
	);
	let changed = false;
	for (const key of TRACKED) {
		if (value(before[key]) === value(after[key])) continue;
		changed = true;
		if (!(key in prior)) prior[key] = structuredClone(before[key]) ?? null;
	}
	if (!changed) return null;
	for (const key of Object.keys(prior))
		if (value(prior[key]) === value(after[key as keyof SectionProperties])) delete prior[key];
	if (!Object.keys(prior).length) return undefined;
	const { previousPropertiesXml: _xml, ...identity } = pending ?? {
		kind: 'sectionChange' as const,
		author,
		date,
		dateUtc: date,
		id: nextId(),
	};
	return { ...identity, previousProperties: prior };
}

/** Records page setup changes as section property revisions (`w:sectPrChange`), as Word does. */
export function trackSectionFormatting(
	steps: readonly Step[],
	oldState: EditorState,
	newState: EditorState,
	author: string,
	date: string,
	nextId: () => string,
): Transaction | null {
	if (
		!steps.length ||
		!steps.every((step) => step instanceof DocAttrStep && PAGE_ATTRIBUTES.has(step.attr))
	)
		return null;
	const before = parse(oldState.doc.attrs.sections);
	const after = parse(newState.doc.attrs.sections);
	if (!after.length) return null;
	let edited = false;
	const sections = after.map((section) => {
		const previous = before.find((item) => item.endsAtBlockId === section.endsAtBlockId);
		if (!previous) return section;
		const revision = nextRevision(previous, section, author, date, nextId);
		if (revision === null) return section;
		edited = true;
		const next = { ...section };
		if (revision) next.formatRevision = revision;
		else delete next.formatRevision;
		return next;
	});
	if (!edited) return null;
	return newState.tr.setDocAttribute('sections', JSON.stringify(sections));
}
