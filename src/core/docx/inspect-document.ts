// Word's File > Info > Check for Issues > Inspect Document: what each inspector category finds.
// DOM-free; `removeDocumentInformation` (remove-document-information.ts) removes what it reports.
import type { DocumentModel, HeaderFooterContent, Paragraph } from './model';
import { documentRevisionBlockLists } from './document-paragraphs';
import { collapsedHeadingIds } from './collapsed-headings';
import { forEachParagraph } from './parse-warnings';
import { listRevisions } from './revision-commands';
import { PROPERTY_FIELDS } from './core-properties';
import { ANONYMOUS_AUTHOR } from './personal-information';
import { resolveRunFormatting } from './run-formatting';

/** The inspector categories, in the order Word's Document Inspector lists them. */
export const INSPECTION_CATEGORIES = [
	'comments',
	'properties',
	'collapsedHeadings',
	'customXml',
	'headersFooters',
	'invisibleContent',
	'hiddenText',
] as const;
export type InspectionCategory = (typeof INSPECTION_CATEGORIES)[number];

export type InspectionFindingKind =
	| 'comments'
	| 'revisions'
	| 'documentProperties'
	| 'author'
	| 'reviewers'
	| 'company'
	| 'manager'
	| 'hyperlinkBase'
	| 'template'
	| 'customProperties'
	| 'collapsedHeadings'
	| 'customXml'
	| 'headers'
	| 'footers'
	| 'watermarks'
	| 'invisibleObjects'
	| 'hiddenText';

/** One item a category found: how many, and the values Word would remove (names, paths...). */
export interface InspectionFinding {
	kind: InspectionFindingKind;
	count: number;
	values?: string[];
}

/** A category's result; no findings means the category found nothing to remove. */
export interface CategoryInspection {
	category: InspectionCategory;
	findings: InspectionFinding[];
}

const finding = (
	kind: InspectionFindingKind,
	count: number,
	values?: string[],
): InspectionFinding[] =>
	count > 0 ? [values?.length ? { kind, count, values } : { kind, count }] : [];

const unique = (values: Array<string | undefined>) => [
	...new Set(values.filter((value): value is string => Boolean(value))),
];

/** Templates every document has; Word does not report the default template as information. */
const DEFAULT_TEMPLATES = new Set(['normal.dotm', 'normal.dotx', 'normal.dot', 'normal']);

function inspectComments(model: DocumentModel): InspectionFinding[] {
	return [
		...finding('comments', model.comments?.length ?? 0),
		...finding('revisions', listRevisions(model).length),
	];
}

function inspectProperties(model: DocumentModel): InspectionFinding[] {
	const props = model.properties ?? {};
	const info = model.packageInformation ?? {};
	const described = PROPERTY_FIELDS.filter(
		(key) => key !== 'creator' && key !== 'lastModifiedBy' && props[key],
	).map((key) => props[key]!);
	if (info.category) described.push(info.category);
	if (info.contentStatus) described.push(info.contentStatus);
	const authors = unique([props.creator, props.lastModifiedBy]);
	const reviewers = unique([
		...listRevisions(model).map((revision) => revision.author),
		...(model.comments ?? []).map((comment) => comment.author),
	]).filter((name) => name !== ANONYMOUS_AUTHOR);
	const template = info.attachedTemplate ?? info.template;
	const customTemplate =
		Boolean(info.attachedTemplate) ||
		Boolean(info.template && !DEFAULT_TEMPLATES.has(info.template.toLowerCase()));
	return [
		...finding('documentProperties', described.length),
		...finding('author', authors.length, authors),
		...finding('reviewers', Math.max(reviewers.length, info.people ? 1 : 0), reviewers),
		...finding('company', info.company ? 1 : 0, info.company ? [info.company] : []),
		...finding('manager', info.manager ? 1 : 0, info.manager ? [info.manager] : []),
		...finding('hyperlinkBase', info.hyperlinkBase ? 1 : 0),
		...finding('template', customTemplate ? 1 : 0, template ? [template] : []),
		...finding('customProperties', info.customProperties?.length ?? 0, info.customProperties ?? []),
	];
}

const hasContent = (paragraph: Paragraph) =>
	paragraph.runs.some((run) => run.text !== '' || run.image || run.fieldCode || run.field);

/** Header and footer stories with content, counted once per package part. */
function inspectHeadersFooters(model: DocumentModel): InspectionFinding[] {
	const seen = { headers: new Set<string>(), footers: new Set<string>() };
	const visited = new Set<string>();
	let watermarks = 0;
	let anonymous = 0;
	for (const section of model.sections ?? [])
		for (const kind of ['headers', 'footers'] as const)
			for (const slot of ['default', 'first', 'even'] as const) {
				const content: HeaderFooterContent | undefined = section[kind]?.[slot];
				if (!content) continue;
				const key = content.partName ?? `#${anonymous++}`;
				if (visited.has(key)) continue;
				visited.add(key);
				let filled = false;
				forEachParagraph(content.blocks, (paragraph) => {
					if (hasContent(paragraph)) filled = true;
					for (const run of paragraph.runs) if (run.image?.watermark) watermarks++;
				});
				if (filled || content.blocks.some((block) => block.type === 'table')) seen[kind].add(key);
			}
	return [
		...finding('headers', seen.headers.size),
		...finding('footers', seen.footers.size),
		...finding('watermarks', watermarks),
	];
}

/**
 * Keep inspection and removal on the same policy. Text hidden by a character or paragraph style
 * counts and goes in every story the inspector walks, as in Word 16.0.20625. Only the text goes:
 * the paragraph and its mark stay, hidden or not.
 */
export function hiddenTextMatcher(model: DocumentModel) {
	/** Whether the two styles together hide text, by paragraph and character style id. */
	const byStyles = new Map<string, boolean>();
	const hiddenByStyles = (paragraphStyle?: string, runStyle?: string) => {
		const key = JSON.stringify([paragraphStyle, runStyle]);
		let hidden = byStyles.get(key);
		if (hidden === undefined) {
			hidden =
				resolveRunFormatting(
					{ text: '', ...(runStyle ? { style: runStyle } : {}) },
					{
						runCatalog: model.characterStyles,
						paragraphCatalog: model.paragraphStyles,
						paragraphStyleId: paragraphStyle,
					},
				).vanish === true;
			byStyles.set(key, hidden);
		}
		return hidden;
	};
	return (paragraph: Paragraph, run: Paragraph['runs'][number]): boolean => {
		if (run.fieldChar || run.fieldCode !== undefined) return false;
		if (run.vanish !== undefined) return run.vanish;
		if (
			!run.text ||
			paragraph.contentControl ||
			paragraph.outerContentControls?.length ||
			run.contentControl ||
			run.outerContentControls?.length ||
			run.field ||
			run.fieldInstanceId ||
			run.image ||
			run.noteReference ||
			run.equation ||
			run.ruby ||
			run.revision
		)
			return false;
		return hiddenByStyles(paragraph.style, run.style);
	};
}

/** Hidden runs in every story, the text boxes and nested tables in them included. */
function inspectHiddenText(model: DocumentModel): InspectionFinding[] {
	const hidden = hiddenTextMatcher(model);
	let count = 0;
	for (const blocks of documentRevisionBlockLists(model))
		forEachParagraph(blocks, (paragraph) => {
			for (const run of paragraph.runs) if (hidden(paragraph, run)) count++;
		});
	return finding('hiddenText', count);
}

/** Objects formatted as invisible, in every story; those only covered by others do not count. */
function inspectInvisibleContent(model: DocumentModel): InspectionFinding[] {
	let count = 0;
	for (const blocks of documentRevisionBlockLists(model))
		forEachParagraph(blocks, ({ runs }) => {
			for (const run of runs) if (run.image?.hidden) count++;
		});
	return finding('invisibleObjects', count);
}

const INSPECTORS: Record<InspectionCategory, (model: DocumentModel) => InspectionFinding[]> = {
	comments: inspectComments,
	properties: inspectProperties,
	collapsedHeadings: (model) => finding('collapsedHeadings', collapsedHeadingIds(model).length),
	customXml: (model) =>
		finding(
			'customXml',
			(model.packageInformation?.customXmlParts?.length ?? 0) +
				(model.packageInformation?.bibliography && !model.packageInformation.bibliography.part
					? 1
					: 0),
		),
	headersFooters: inspectHeadersFooters,
	invisibleContent: inspectInvisibleContent,
	hiddenText: inspectHiddenText,
};

/** Inspects the document for each category (all of them by default), in Word's order. */
export function inspectDocument(
	model: DocumentModel,
	categories: readonly InspectionCategory[] = INSPECTION_CATEGORIES,
): CategoryInspection[] {
	return INSPECTION_CATEGORIES.filter((category) => categories.includes(category)).map(
		(category) => ({ category, findings: INSPECTORS[category](model) }),
	);
}
