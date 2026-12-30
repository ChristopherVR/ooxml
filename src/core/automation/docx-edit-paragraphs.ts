import { stylesForApply } from '../docx/builtin-styles';
import { withFieldCodeFormatting } from '../docx/field-result-spans';
import type { Block, DocumentModel, Paragraph, Revision, TextRun } from '../docx/model';
import { ensureListDefinition } from '../docx/numbering-editing';
import { resolveParagraphNumbering } from '../docx/numbering-format';
import { resolveNumberingLevel } from '../docx/numbering-parse';
import { PARAGRAPH_FORMAT_KEYS } from '../docx/restore-paragraph-format';
import { propertiesSignature } from '../docx/revision-properties';
import { defaultStyleId } from '../docx/style-inheritance';
import { headingLevel } from '../docx/table-of-contents';
import { newParagraphProperties } from '../docx/write-paragraph-mark';
import { buildXml, children, parseXml, WORD_NS } from '../docx/xml';
import { assertDeletable, formattingOf, placeOf, removeBlocks } from './docx-paragraphs';
import { inField } from './docx-run-guards';

/** Paragraphs added and removed inside a batch of Word edits, directly or as tracked changes. */

/** A paragraph to add: body text, a heading or a list item. */
export interface DocxNewParagraph {
	text: string;
	heading?: 1 | 2 | 3 | undefined;
	list?: 'bullet' | 'number' | undefined;
}

export interface DocxEditContext {
	model: DocumentModel;
	/** Makes a tracked change; absent when the edits are written directly. */
	revise?: ((kind: Revision['kind'], previous?: Partial<Revision>) => Revision) | undefined;
}

/** The document's own style for a heading level (named in any language), else Word's built-in. */
function headingStyle(model: DocumentModel, level: number): string {
	const catalog = model.paragraphStyles;
	const own = Object.keys(catalog?.styles ?? {}).find(
		(style) =>
			catalog?.styles[style]?.name?.toLowerCase() === `heading ${level}` ||
			(!catalog?.styles[style]?.name && style === `Heading${level}`),
	);
	const id = own ?? `Heading${level}`;
	Object.assign(model, stylesForApply(model, model.latentStyles, id));
	return id;
}

const numberingOf = (model: DocumentModel, paragraph: Paragraph) =>
	resolveParagraphNumbering(paragraph, model.paragraphStyles, model.numberingCatalog);
const isHeading = (model: DocumentModel, paragraph: Paragraph) =>
	headingLevel(paragraph, model.paragraphStyles) !== undefined;

/** Whether `paragraph` is an item of a list of this kind (a numbered heading is not). */
function inList(model: DocumentModel, paragraph: Paragraph, kind: 'bullet' | 'number'): boolean {
	const numbering = numberingOf(model, paragraph);
	if (!numbering || !model.numberingCatalog || isHeading(model, paragraph)) return false;
	const { numId, level } = numbering;
	const format = resolveNumberingLevel(model.numberingCatalog, String(numId), level)?.numFmt;
	return format !== undefined && (format === 'bullet') === (kind === 'bullet');
}

/** The style Enter gives after `paragraph` when its own does not go on (a title, a heading). */
function followingStyle(model: DocumentModel, paragraph: Paragraph): string | undefined {
	const styles = model.paragraphStyles?.styles ?? {};
	const next = paragraph.style ? styles[paragraph.style]?.next : undefined;
	if (next && next !== paragraph.style && Object.hasOwn(styles, next)) return next;
	return isHeading(model, paragraph) ? defaultStyleId(styles) : undefined;
}

/** The formatting body text takes beside a paragraph that is no title, heading or list item. */
function bodyFormatting(neighbour: Paragraph): Partial<Paragraph> {
	// A paragraph that starts a page does not make the next one start another.
	const { pageBreakBefore: _break, ...formatting } = formattingOf(neighbour);
	return formatting;
}

/** What new text does not take from the text beside it: emphasis, and what strikes or hides it. */
const EMPHASIS = [
	'bold',
	'italic',
	'underline',
	'underlineStyle',
	'strike',
	'doubleStrike',
	'vanish',
] as const;

/** `text` in the font, size and color most of `neighbour` has, without its emphasis. */
function bodyRun(neighbour: Paragraph, text: string): TextRun {
	const texts = neighbour.runs.filter((run) => run.text && !run.symbol && !run.symbols);
	const main = texts.reduce<TextRun | undefined>(
		(best, run) => (best && best.text.length >= run.text.length ? best : run),
		undefined,
	);
	if (!main) return { text };
	const run = withFieldCodeFormatting({ text: '' }, main, text);
	for (const key of EMPHASIS) delete run[key];
	// The model does not read this one, only keeps it.
	const source = run.sourceRunPropertiesXml;
	if (source) run.sourceRunPropertiesXml = source.replace(/<(?:\w+:)?webHidden\b[^>]*\/>/gu, '');
	return run;
}

/** The paragraphs `items` describe, to stand beside `neighbour` and after `previous`, if added. */
function newParagraphs(
	model: DocumentModel,
	neighbour: Paragraph,
	items: readonly DocxNewParagraph[],
	idBase: string,
	previous: Paragraph | undefined,
): Paragraph[] {
	const controls = {
		...(neighbour.contentControl && { contentControl: neighbour.contentControl }),
		...(neighbour.outerContentControls && {
			outerContentControls: neighbour.outerContentControls,
		}),
	};
	const following = followingStyle(model, neighbour);
	const standsOut = following !== undefined || isHeading(model, neighbour);
	const listed = !standsOut && numberingOf(model, neighbour) !== undefined;
	const textStyle = listed ? defaultStyleId(model.paragraphStyles?.styles ?? {}) : following;
	const style = textStyle === undefined ? {} : { style: textStyle };
	// Neighbouring items of one kind share a list; the first of them may continue the one there.
	// Items added at the same place by an earlier edit go on, too.
	let list: { kind: string; numbering: NonNullable<Paragraph['numbering']> } | undefined =
		previous?.numbering && {
			kind: inList(model, previous, 'bullet') ? 'bullet' : 'number',
			numbering: previous.numbering,
		};
	return items.map(({ text, heading, list: kind }, index) => {
		const base = { type: 'paragraph' as const, id: `${idBase}-${index}` };
		const run = standsOut ? { text } : bodyRun(neighbour, text);
		if (heading || !kind) list = undefined;
		if (heading)
			return { ...controls, style: headingStyle(model, heading), ...base, runs: [{ text }] };
		if (!kind)
			return standsOut || listed
				? { ...controls, ...style, ...base, runs: [run] }
				: { ...controls, ...bodyFormatting(neighbour), ...base, runs: [run] };
		if (inList(model, neighbour, kind))
			return { ...controls, ...bodyFormatting(neighbour), ...base, runs: [run] };
		if (list?.kind !== kind) {
			const created = ensureListDefinition(
				model.numberingCatalog,
				kind === 'bullet' ? 'bullet' : 'decimal',
			);
			model.numberingCatalog = created.catalog;
			list = { kind, numbering: { numId: created.numId, level: 0 } };
		}
		return { ...controls, numbering: { ...list.numbering }, ...base, runs: [run] };
	});
}

/** The paragraph's own `w:pPr`, without what a formatting change does not cover. */
function paragraphProperties(model: DocumentModel, paragraph: Paragraph) {
	const { markRevision: _mark, markInsertion: _insertion, formatRevision: _f, ...own } = paragraph;
	const doc = parseXml(`<w:p xmlns:w="${WORD_NS}"/>`);
	const properties = newParagraphProperties(doc, own, model.paragraphStyles);
	for (const name of ['rPr', 'sectPr', 'pPrChange'])
		for (const element of children(properties, name)) properties.removeChild(element);
	return properties;
}

/** Records on `paragraph` that its formatting was that of `before` (earlier history wins). */
function recordFormat(
	{ model, revise }: DocxEditContext,
	paragraph: Paragraph,
	before: Paragraph,
): void {
	const previous =
		before.formatRevision?.previousParagraphPropertiesXml ??
		buildXml(paragraphProperties(model, before));
	const now = paragraphProperties(model, paragraph);
	if (propertiesSignature(now) !== propertiesSignature(parseXml(previous).documentElement))
		paragraph.formatRevision = revise!('paragraphChange', {
			previousParagraphPropertiesXml: previous,
		});
}

/** Whether tracked changes wait on the paragraph: another edit there would tangle with them. */
const pending = (paragraph: Paragraph, runs: boolean) =>
	paragraph.markRevision ||
	paragraph.formatRevision ||
	(runs && paragraph.runs.some((run) => run.revision || run.formatRevision));
const PENDING = 'has tracked changes waiting: accept or reject them first';

/** Throws when a paragraph cannot be edited around as it is in the document. */
export function assertSettled(paragraph: Paragraph, use: 'delete' | 'insert'): void {
	if (pending(paragraph, use === 'delete'))
		throw new Error(
			use === 'delete' ? `This paragraph ${PENDING}` : `The paragraph to insert beside ${PENDING}`,
		);
}

/**
 * Inserts paragraphs at `index` of `list`. Tracked, the end of a story keeps its last paragraph
 * mark, as Word does: the paragraph that was last gets an inserted mark, and the new last one the
 * old mark, with the formatting it had recorded so that rejecting brings the paragraph back.
 */
function place(context: DocxEditContext, list: Block[], index: number, added: Paragraph[]): void {
	const { revise } = context;
	if (revise) {
		for (const paragraph of added)
			for (const run of paragraph.runs) run.revision = revise('insert');
		const last = list.length === index ? list[index - 1] : undefined;
		if (last?.type === 'paragraph') {
			recordFormat(context, added.at(-1)!, last);
			delete last.formatRevision;
			for (const paragraph of [last, ...added.slice(0, -1)])
				paragraph.markRevision = revise('insert');
		} else for (const paragraph of added) paragraph.markRevision = revise('insert');
	}
	list.splice(index, 0, ...added);
}

/** Adds `items` before or after `anchor`, following `last`, the last one added there so far. */
export function insertParagraphs(
	context: DocxEditContext,
	items: readonly DocxNewParagraph[],
	{ anchor, before, last }: { anchor: Paragraph; before: boolean; last: Paragraph | undefined },
	idBase: string,
): Paragraph[] {
	const { list, index } = placeOf(context.model, before ? anchor.id : (last ?? anchor).id);
	const added = newParagraphs(context.model, anchor, items, idBase, last);
	place(context, list, before ? index : index + 1, added);
	return added;
}

/** Marks the paragraph's break as deleted, keeping an insertion of it by the same edits. */
function deleteMark({ revise }: DocxEditContext, paragraph: Paragraph): void {
	if (paragraph.markRevision?.kind === 'insert') paragraph.markInsertion = paragraph.markRevision;
	paragraph.markRevision = revise!('delete');
}

/**
 * Deletes one paragraph. Tracked, `gone` collects the paragraphs marked so far; one that ends its
 * story gives its text and the break before it, taking that paragraph's formatting, as in Word.
 */
export function deleteParagraph(
	context: DocxEditContext,
	paragraph: Paragraph,
	gone: Set<Block>,
): void {
	const { model, revise } = context;
	const { list, index } = placeOf(model, paragraph.id);
	const span = { list, from: index, to: index };
	const rest = list.filter((block) => block !== paragraph && !gone.has(block));
	assertDeletable(model, span, rest, true);
	if (paragraph.runs.some((run) => run.image || run.equation))
		throw new Error('This paragraph cannot be deleted: it holds a picture or an equation');
	if (!revise) {
		removeBlocks(span, true);
		return;
	}
	if (paragraph.runs.some(inField))
		throw new Error(
			'This paragraph cannot be deleted as a tracked change: it holds a field, such as a page number',
		);
	gone.add(paragraph);
	for (const run of paragraph.runs) run.revision = revise('delete');
	if (index < list.length - 1) {
		deleteMark(context, paragraph);
		return;
	}
	const before = rest.at(-1) as Paragraph;
	deleteMark(context, before);
	const own = { ...paragraph };
	for (const key of PARAGRAPH_FORMAT_KEYS) delete paragraph[key];
	Object.assign(
		paragraph,
		Object.fromEntries(
			PARAGRAPH_FORMAT_KEYS.filter((key) => before[key] !== undefined).map((key) => [
				key,
				structuredClone(before[key]),
			]),
		),
	);
	delete paragraph.formatRevision;
	recordFormat(context, paragraph, own);
}
