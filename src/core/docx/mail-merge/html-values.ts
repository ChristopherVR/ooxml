// HTML merge values in the headless merge. The merge first writes each HTML value as a private-use
// placeholder, so that the field switches and the field result rules apply to it like to any
// value; the placeholders are then replaced by the content the HTML describes: runs in place for
// inline HTML, blocks for block HTML (replacing the host paragraph when the field was alone in
// it, after it otherwise, or splitting the host paragraph around them when they are the result of
// a kept field).
import { documentParagraphs } from '../cell-blocks';
import type { Block, DocumentModel, InlineImage, Paragraph, TextRun } from '../model';
import { MergePictures, type MergePicture } from './merge-pictures';
import { ensureListDefinition } from '../numbering-editing';
import { readHtmlMergeValue, type HtmlMergeContext } from './html-content';
import { isInlineHtml, type HtmlMergeIssue } from './html-format';
import { forEachBlockList, mapBlockLists } from './stories';

const OPEN = '';
const CLOSE = '';
const FIRST = 0xf300;
/** At most this many distinct HTML values in one merge. */
export const MAX_HTML_VALUES = 1024;
const PLACEHOLDER = /([-])/u;
const SPLIT = /([-])/u;

/**
 * What HTML values read into `model` need: new block ids no block of it has, the lists they
 * create (added to its numbering, `catalog()` after reading) and its heading styles.
 */
export function htmlMergeContext(
	model: DocumentModel,
	pictures = new MergePictures(),
): {
	context: HtmlMergeContext;
	pictures: MergePictures;
	catalog(): DocumentModel['numberingCatalog'];
} {
	let catalog = model.numberingCatalog;
	const ids = new Set<string>();
	forEachBlockList(model, (blocks) => blocks.forEach((block) => ids.add(block.id)));
	let suffix = '-html';
	while ([...ids].some((id) => id.includes(suffix))) suffix += 'l';
	let serial = 0;
	const context: HtmlMergeContext = {
		picture: (attrs) => pictures.html(attrs),
		id: () => `p${suffix}${serial++}`,
		list: (kind) => {
			const created = ensureListDefinition(catalog, kind);
			catalog = created.catalog;
			return created.numId;
		},
		headingStyle: (level) =>
			model.paragraphStyles?.styles[`Heading${level}`] ? `Heading${level}` : undefined,
	};
	return { context, pictures, catalog: () => catalog };
}

/**
 * `runs` with each simple field whose result holds block HTML written as a complex field, whose
 * result can span paragraphs.
 */
function complexFields(runs: readonly TextRun[], holdsBlocks: (text: string) => boolean) {
	const output: TextRun[] = [];
	for (let at = 0; at < runs.length;) {
		const { field, fieldInstanceId, fieldFlags } = runs[at]!;
		let end = at + 1;
		if (field?.simple)
			while (
				runs[end]?.field?.simple &&
				runs[end]!.field!.instr === field.instr &&
				runs[end]!.fieldInstanceId === fieldInstanceId
			)
				end++;
		const group = runs.slice(at, end);
		at = end;
		if (!field?.simple || !group.some((run) => holdsBlocks(run.text))) {
			output.push(...group);
			continue;
		}
		const id = fieldInstanceId ? { fieldInstanceId } : {};
		output.push(
			{ text: '', fieldChar: 'begin', ...id, ...(fieldFlags && { fieldFlags }) },
			{ text: '', fieldCode: ` ${field.instr} `, ...id },
			{ text: '', fieldChar: 'separate', ...id },
			...group.map(({ fieldFlags: _flags, ...run }) => ({ ...run, field: { instr: field.instr } })),
			{ text: '', fieldChar: 'end', ...id },
		);
	}
	return output;
}

export class HtmlValues {
	private readonly values: (string | InlineImage)[] = [];
	private readonly indexes = new Map<string | MergePicture, number>();
	readonly pictures = new MergePictures();
	readonly issues = new Set<HtmlMergeIssue>();

	/** `fieldResult`: block HTML in a kept field's result stays its result, across paragraphs. */
	constructor(private readonly fieldResult = false) {}

	/** The placeholder standing for `html` in a field result. */
	placeholder(html: string | MergePicture): string {
		let index = this.indexes.get(html);
		if (index === undefined) {
			if (this.values.length >= MAX_HTML_VALUES) throw new RangeError('Too many HTML values.');
			index = this.values.length;
			this.values.push(typeof html === 'string' ? html : this.pictures.picture(html));
			this.indexes.set(html, index);
		}
		return `${OPEN}${String.fromCharCode(FIRST + index)}${CLOSE}`;
	}

	/** Whether a field result holds block HTML, which cannot stay inside a field. */
	holdsBlocks(text: string): boolean {
		return text.split(SPLIT).some((part) => {
			if (!PLACEHOLDER.test(part)) return false;
			const value = this.valueOf(part);
			return typeof value === 'string' && !isInlineHtml(value);
		});
	}

	private valueOf(placeholder: string) {
		return this.values[placeholder.charCodeAt(1) - FIRST];
	}

	/** `model` with every placeholder replaced by its content. */
	expand(model: DocumentModel): DocumentModel {
		if (!this.values.length) return model;
		const { context, catalog: catalogOf } = htmlMergeContext(model, this.pictures);
		const expanded = mapBlockLists(model, (blocks, list) => {
			let changed = false;
			const output: Block[] = [];
			for (const block of blocks) {
				if (block.type !== 'paragraph' || !block.runs.some((run) => run.text.includes(OPEN))) {
					output.push(block);
					continue;
				}
				changed = true;
				const flatten = (items: Block[]) =>
					list.cell || list.story === 'textBox' ? this.flatten(items, context) : items;
				const { paragraph, blocks: added, before } = this.expandParagraph(block, context);
				const flat = flatten(added);
				if (before.length) {
					output.push(...flatten(before), paragraph, ...flat);
					continue;
				}
				const shown = paragraph.runs.some(
					(run) =>
						run.text.trim() ||
						run.image ||
						run.break ||
						run.noteReference ||
						run.equation ||
						run.ruby,
				);
				if (!flat.length || shown) output.push(paragraph, ...flat);
				else if (flat[0]?.type === 'paragraph') {
					// The first new paragraph takes the host's place, and with it its paragraph mark.
					output.push({ ...flat[0], id: paragraph.id }, ...flat.slice(1));
				} else output.push(...flat);
			}
			if (!changed) return blocks;
			if (output.at(-1)?.type !== 'paragraph')
				output.push({ type: 'paragraph', id: context.id(), runs: [{ text: '' }] });
			return output;
		});
		const catalog = catalogOf();
		return catalog === model.numberingCatalog
			? expanded
			: { ...expanded, ...(catalog && { numberingCatalog: catalog }) };
	}

	private expandParagraph(paragraph: Paragraph, context: HtmlMergeContext) {
		const runs: TextRun[] = [];
		const blocks: Block[] = [];
		// Kept fields with block results: the paragraphs and blocks before `runs`.
		const before: Block[] = [];
		const open: (string | undefined)[] = [];
		const source = this.fieldResult
			? complexFields(paragraph.runs, (text) => this.holdsBlocks(text))
			: paragraph.runs;
		for (const run of source) {
			if (run.fieldChar === 'begin') open.push(run.fieldInstanceId);
			else if (run.fieldChar === 'end') open.pop();
			if (!run.text.includes(OPEN)) {
				runs.push(run);
				continue;
			}
			for (const part of run.text.split(SPLIT)) {
				if (!part) continue;
				if (!PLACEHOLDER.test(part)) {
					runs.push({ ...run, text: part });
					continue;
				}
				const value = this.valueOf(part);
				if (typeof value !== 'string') {
					runs.push(value ? { ...run, text: '', image: { ...value } } : { ...run, text: part });
					continue;
				}
				const content = readHtmlMergeValue(value, run, paragraph, context);
				for (const issue of content.issues) this.issues.add(issue);
				if (!content.inline && this.fieldResult && open.length) {
					const id = before.length ? context.id() : paragraph.id;
					before.push({ ...paragraph, id, runs: runs.length ? runs.splice(0) : [{ text: '' }] });
					const fieldInstanceId = open.at(-1);
					if (fieldInstanceId)
						for (const item of documentParagraphs(content.blocks))
							item.runs = item.runs.map((created) => ({ ...created, fieldInstanceId }));
					before.push(...content.blocks);
					continue;
				}
				if (!content.inline) {
					blocks.push(...content.blocks);
					continue;
				}
				// A kept field's result runs stay part of its result.
				const field = {
					...(run.field && { field: run.field }),
					...(run.fieldInstanceId && { fieldInstanceId: run.fieldInstanceId }),
					...(run.fieldFlags && { fieldFlags: run.fieldFlags }),
				};
				runs.push(...content.runs.map((item) => ({ ...item, ...field })));
			}
		}
		const rest = runs.length ? runs : [{ text: '' }];
		if (!before.length) return { paragraph: { ...paragraph, runs: rest }, blocks, before };
		// The rest of a split paragraph: its bookmarks and editable ranges stay in the first part.
		const {
			bookmarks: _bookmarks,
			bookmarkAnchors: _anchors,
			permissions: _permissions,
			...mark
		} = paragraph;
		return { paragraph: { ...mark, id: context.id(), runs: rest }, blocks, before };
	}

	/** Tables cannot go into a table cell or a text box here: each row becomes a paragraph. */
	private flatten(blocks: Block[], context: HtmlMergeContext): Paragraph[] {
		return blocks.flatMap((block): Paragraph[] => {
			if (block.type === 'paragraph') return [block];
			this.issues.add('nested-table-flattened');
			return block.rows.map((row) => ({
				type: 'paragraph',
				id: context.id(),
				runs: row.flatMap((cell, index) => [
					...(index ? [{ text: '\t' }] : []),
					...cell.paragraphs.flatMap((paragraph, at) => [
						...(at ? [{ text: ' ' }] : []),
						...paragraph.runs,
					]),
				]),
			}));
		});
	}
}
