import { computedFields, type ComputedFieldResult } from '../computed-fields';
import { fieldResultSpans, type FieldResultSpan } from '../field-result-spans';
import { isFieldLocked } from '../field-lock';
import { fieldName } from '../field-runs';
import { withStoryBlocks } from '../field-stories';
import type { Block, DocumentModel, Paragraph, TextRun } from '../model';
import { holdsBlockMark, mapMergeStory, markSpaces } from './cross-paragraph';
import { keptField, resultRun } from './result-runs';
import type { MailMergeData } from './data-source';
import {
	isMergeField,
	mergeFieldColumn,
	MergeFields,
	type MailMergeOptions,
	type MergeHooks,
} from './field-values';

interface FieldNode {
	span: FieldResultSpan;
	children: FieldNode[];
	containsMerge: boolean;
}

interface EvaluatedField {
	result: ComputedFieldResult;
	kept?: TextRun[];
}

function fieldTree(runs: readonly TextRun[]): FieldNode[] {
	const roots: FieldNode[] = [];
	const open: FieldNode[] = [];
	for (const span of fieldResultSpans(runs, { resultless: true }).sort(
		(a, b) => a.from - b.from || b.to - a.to,
	)) {
		while (open.length && open.at(-1)!.span.to < span.from) {
			const closed = open.pop()!;
			if (closed.containsMerge && open.length) open.at(-1)!.containsMerge = true;
		}
		const parent = open.at(-1);
		const node = { span, children: [], containsMerge: isMergeField(fieldName(span.instr)) };
		(parent?.children ?? roots).push(node);
		open.push(node);
	}
	while (open.length > 1) {
		const closed = open.pop()!;
		if (closed.containsMerge) open.at(-1)!.containsMerge = true;
	}
	return roots;
}

function cachedText(runs: readonly TextRun[], span: FieldResultSpan): string {
	if (span.runs.length) return span.runs.map((index) => runs[index]?.text ?? '').join('');
	const cache = runs.slice(span.insertAt, span.to);
	return cache.every((run) => run.fieldCode !== undefined)
		? cache.map((run) => run.fieldCode).join('')
		: '';
}

/** `paragraph` without the result of `span`, which then ends at its `insertAt`. */
const withoutResult = (paragraph: Paragraph, span: FieldResultSpan): Paragraph => ({
	...paragraph,
	runs: [...paragraph.runs.slice(0, span.insertAt), ...paragraph.runs.slice(span.to)],
});

function projectParagraph(
	paragraph: Paragraph,
	fields: MergeFields,
	computed: ReturnType<typeof computedFields>,
	body: boolean,
	story: { openFields: number; index: number },
	tableMarks?: ReadonlySet<string>,
): Paragraph {
	if (fields.skipped) return paragraph;
	const runs = paragraph.runs;
	// A cross-paragraph field can enclose locally balanced fields. Preserve that whole range.
	let first = story.openFields ? runs.length : 0;
	let last = first;
	for (const [index, run] of runs.entries()) {
		if (run.fieldChar === 'begin') story.openFields++;
		if (run.fieldChar === 'end' && story.openFields > 0) {
			story.openFields--;
			if (story.openFields === 0 && first === runs.length) first = index + 1;
		}
		if (!story.openFields) last = index + 1;
	}
	const roots = fieldTree(runs).filter(({ span }) => span.from >= first && span.to < last);
	const evaluate = (
		node: FieldNode,
		depth: number,
		nested: boolean,
	): EvaluatedField | undefined => {
		const { span } = node;
		if (span.locked || span.removed) {
			const column = span.locked && mergeFieldColumn(span.instr);
			if (column) fields.hooks.observe?.({ blockId: paragraph.id, name: column, status: 'locked' });
			return undefined;
		}
		if (depth > 64) return fields.issue('invalid-instruction', paragraph.id, fieldName(span.instr));
		const codeEnd = span.insertAt - (span.resultless ? 0 : 1);
		const codeChildren = node.children.filter((child) => child.span.to < codeEnd);
		let tablesInCode: string[] | undefined;
		let hasTables = false;
		if (tableMarks?.size) {
			for (let at = span.from + 1; at < span.to; at++) {
				const run = runs[at]!;
				const mark = run.fieldCode ?? run.text;
				if (!tableMarks.has(mark)) continue;
				hasTables = true;
				if (
					at < codeEnd &&
					!codeChildren.some((child) => child.span.from <= at && child.span.to >= at)
				)
					(tablesInCode ??= []).push(mark);
			}
		}
		const nestedMerge = codeChildren.some((child) => child.containsMerge);
		const name = fieldName(span.instr);
		// A MERGEFIELD whose saved result spans blocks: its value replaces that whole result.
		const blockResult =
			name === 'MERGEFIELD' &&
			!nested &&
			!tablesInCode &&
			!nestedMerge &&
			runs.slice(span.insertAt, span.to).some((run) => holdsBlockMark(run.text));
		if (hasTables && name !== 'IF' && !blockResult) {
			if (nestedMerge || node.containsMerge)
				fields.issue(
					'unsupported-field',
					paragraph.id,
					name,
					`a ${name} field spanning a table keeps its saved result`,
				);
			return undefined;
		}
		const codeNodes = new Map(
			codeChildren.map((child, index) => [child.span.from, { child, index }]),
		);
		let instruction = markSpaces(span.instr);
		if (codeNodes.size) {
			instruction = '';
			for (let at = span.from + 1; at < span.insertAt; at++) {
				const entry = codeNodes.get(at);
				if (entry) {
					instruction += `\uE000${entry.index}\uE001`;
					at = entry.child.span.to;
				} else instruction += runs[at]?.fieldCode ?? '';
			}
			instruction = markSpaces(instruction);
		}
		const resolved = new Map<number, { text: string; kept?: TextRun[] }>();
		const result = fields.evaluate({
			instruction,
			blockId: paragraph.id,
			cached: cachedText(runs, span),
			allowRecordRules: body && !nested,
			nestedMerge,
			...(tablesInCode && { tablesInCode }),
			position: `${story.index}:${span.from}`,
			resolve: (arg) =>
				arg.replace(/\uE000(\d+)\uE001/g, (placeholder: string, index: string) => {
					const id = Number(index);
					const child = codeChildren[id];
					if (!child) return placeholder;
					const old = resolved.get(id);
					if (old) return old.text;
					const evaluated = evaluate(child, depth + 1, true);
					const text = evaluated?.result.text ?? cachedText(runs, child.span);
					resolved.set(id, { text, ...(evaluated?.kept && { kept: evaluated.kept }) });
					return text;
				}),
		});
		const value =
			result ??
			(nested && !node.containsMerge && !hasTables ? computed.result(span, paragraph) : undefined);
		if (!value) return undefined;
		// Keep the selected blocks as real document content. Keeping the outer field would also
		// leave the instruction's tables in the model and duplicate the selected ones.
		if (
			(hasTables && !blockResult) ||
			!fields.hooks.keepFields ||
			('unlink' in value && value.unlink)
		)
			return { result: value };
		const kept = blockResult
			? keptField(
					withoutResult(paragraph, span),
					{ ...span, to: span.insertAt, runs: [] },
					value,
					value.charFormat === true,
				)
			: keptField(paragraph, span, value, value.charFormat === true, nested);
		for (let index = codeChildren.length - 1; index >= 0; index--) {
			const replacement = resolved.get(index)?.kept;
			if (!replacement) continue;
			const child = codeChildren[index]!.span;
			kept.splice(child.from - span.from, child.to - child.from + 1, ...replacement);
		}
		return { result: value, kept };
	};
	const next: TextRun[] = [];
	let cursor = 0;
	let changed = false;
	const visit = (nodes: FieldNode[]) => {
		for (const node of nodes) {
			if (fields.skipped) break;
			const { span } = node;
			const evaluated = evaluate(node, 0, false);
			if (evaluated) {
				const { result, kept } = evaluated;
				next.push(...runs.slice(cursor, span.from));
				if (kept) next.push(...kept);
				else if (result.text)
					next.push(resultRun(paragraph, span, result.text, result.charFormat === true));
				cursor = span.to + 1;
				changed = true;
			} else if (!span.locked && !span.removed) {
				// A saved result can itself contain a merge field. Its outer instruction stays intact.
				visit(node.children.filter((child) => child.span.from >= span.insertAt));
			}
		}
	};
	visit(roots);
	let rootIndex = 0;
	for (const [index, run] of runs.entries()) {
		if (index < first || index >= last) continue;
		while (roots[rootIndex] && roots[rootIndex]!.span.to < index) rootIndex++;
		const root = roots[rootIndex];
		if (run.fieldCode && (!root || index < root.span.from)) {
			const name = fieldName(run.fieldCode);
			if (isMergeField(name)) fields.issue('invalid-instruction', paragraph.id, name);
		}
	}
	const unclosed = runs[last];
	if (unclosed?.fieldChar === 'begin' && !isFieldLocked(unclosed)) {
		const code = runs.slice(last + 1).find((run) => run.fieldChar || run.fieldCode?.trim());
		const name = fieldName(code?.fieldCode ?? '');
		if (name === 'IF')
			fields.issue(
				'unsupported-field',
				paragraph.id,
				name,
				'the IF could not be rewritten across its blocks, so it keeps its result',
			);
		else if (isMergeField(name)) fields.issue('invalid-instruction', paragraph.id, name);
	}
	if (!changed) return paragraph;
	next.push(...runs.slice(cursor));
	return { ...paragraph, runs: next.length ? next : [{ text: '' }] };
}

/** The text of a text box's top-level paragraphs, as `InlineImage.textBoxText` keeps it. */
function textBoxLines(blocks: readonly Block[]): string[] {
	return blocks.flatMap((block) =>
		block.type === 'paragraph' ? [block.runs.map((run) => run.text).join('')] : [],
	);
}

export function projectMerge(
	model: DocumentModel,
	data: MailMergeData,
	start: number,
	sequence: number,
	options: MailMergeOptions,
	hooks: MergeHooks = {},
) {
	const fields = new MergeFields(data, start, sequence, options, hooks);
	const computed = computedFields(model);
	let storyIndex = 0;
	const textBoxes = (value: Paragraph): Paragraph => {
		let changed = false;
		const runs = value.runs.map((run) => {
			const content = run.image?.textBoxContent;
			if (!content?.blocks.length || run.image?.textBoxEditable) return run;
			const blocks = project(content.blocks, false, false);
			if (blocks === content.blocks) return run;
			changed = true;
			const image = { ...run.image!, textBoxContent: { ...content, blocks } };
			if (image.textBoxText) image.textBoxText = textBoxLines(blocks);
			return { ...run, image };
		});
		return changed ? { ...value, runs } : value;
	};
	function project(blocks: Block[], body: boolean, boxes = true): Block[] {
		const story = { openFields: 0, index: storyIndex++ };
		const paragraph = (value: Paragraph, tableMarks?: ReadonlySet<string>) =>
			projectParagraph(boxes ? textBoxes(value) : value, fields, computed, body, story, tableMarks);
		const table = blocks[0];
		if (!body || model.mailMerge?.mainDocumentType !== 'mailingLabels' || table?.type !== 'table')
			return mapMergeStory(blocks, paragraph);
		const rows = table.rows.map((row) =>
			row.map((cell) => {
				if (cell.sourceBlocks) return cell;
				const paragraphs = mapMergeStory(cell.paragraphs, paragraph).filter(
					(item): item is Paragraph => item.type === 'paragraph',
				);
				if (!fields.exhausted) return { ...cell, paragraphs };
				return { ...cell, paragraphs: paragraphs.map((p) => ({ ...p, runs: [{ text: '' }] })) };
			}),
		);
		return [{ ...table, rows }, ...mapMergeStory(blocks.slice(1), paragraph)];
	}
	const blocks = project(model.blocks, true);
	const nextIndex = fields.index + 1;
	fields.index = start;
	const stories = { ...model, blocks };
	const projected = withStoryBlocks(stories, (blocks) => project([...blocks], false));
	for (const key of ['footnotes', 'endnotes'] as const) {
		const notes = projected[key];
		if (notes)
			projected[key] = notes.map((note) => ({ ...note, blocks: project(note.blocks, false) }));
	}
	return { model: projected, skipped: fields.skipped, nextIndex, issues: fields.issues };
}
