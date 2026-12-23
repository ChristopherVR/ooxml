import { closeHistory } from 'prosemirror-history';
import { Mark, type Node as ProseMirrorNode } from 'prosemirror-model';
import {
	COMPUTED_FIELD_NAMES,
	PAGE_FIELD_NAMES,
	bodyStyleRefResult,
	computedFields,
	fieldName,
	fieldResultRun,
	isFieldLocked,
	parseStyleReference,
	styleRefSource,
	withFieldCodeFormatting,
	type ClockFieldDefaults,
	type DocumentModel,
	type FieldPageLookup,
	type FormulaReferences,
	type Paragraph,
	type StyleRefSource,
	type TextRun,
} from 'ooxml-core/docx';
import { reviewSourceLength } from 'ooxml-core/docx/layout';
import {
	emptySimpleFieldResult,
	fieldResultRanges,
	inlineNodeRun,
	markGenerated,
	runToInlineNodes,
	type FieldResultRange,
} from 'ooxml-core/docx/ui';
import type { Transaction } from 'prosemirror-state';
import type { Mappable } from 'prosemirror-transform';
import type { EditorView } from 'prosemirror-view';
import { bookmarkRanges } from './bookmark-commands';
import { renumberCaptions, seqLabelOf } from './caption-commands';
import { docToModel } from './model-adapter';
import { schema } from './schema';

const REFERENCE = /^\s*(REF|PAGEREF)\s+("[^"]+"|\S+)(.*)$/i;

/**
 * Switches that do not change a REF/PAGEREF result (`\h` hyperlink, `\* MERGEFORMAT`). Any other
 * switch (`\n`, `\r`, `\w`, `\p`, `\f`...) changes what the field shows, so those fields are left
 * alone rather than being given a wrong result.
 */
function plainSwitches(rest: string): boolean {
	return !/\\/.test(rest.replace(/\\h\b/gi, '').replace(/\\\*\s+\S+/g, ''));
}

/** The paragraph each bookmark starts in, and the text it covers (paragraphs joined by spaces). */
function bookmarkTargets(
	doc: ProseMirrorNode,
): Map<string, { paragraph: ProseMirrorNode; text: string }> {
	const targets = new Map<string, { paragraph: ProseMirrorNode; text: string }>();
	for (const { name, from, to } of bookmarkRanges(doc))
		if (name && !targets.has(name))
			targets.set(name, {
				paragraph: doc.resolve(from).parent,
				text: doc.textBetween(from, to, ' ', ''),
			});
	return targets;
}

/** "Figure 3": the caption text up to and including its SEQ number, or undefined without one. */
function captionLabel(paragraph: ProseMirrorNode): string | undefined {
	const text = paragraph.textContent;
	let number: string | undefined;
	paragraph.forEach((child) => {
		if (seqLabelOf(child) !== undefined) number = child.text ?? '';
	});
	return number === undefined
		? undefined
		: text.slice(0, text.indexOf(number) + number.length).trim();
}

/**
 * The instruction marker holding the first letter of the field name, for the result of a
 * complex field that starts at child `index` of `paragraph`; undefined for a simple field.
 */
function fieldNameMarker(paragraph: ProseMirrorNode, index: number): ProseMirrorNode | undefined {
	const marker = (at: number) => {
		const child = paragraph.maybeChild(at);
		return child?.type.name === 'fieldMarker' ? child : undefined;
	};
	if (marker(index - 1)?.attrs.kind !== 'separate') return undefined;
	let name: ProseMirrorNode | undefined;
	for (let at = index - 2; at >= 0; at--) {
		const child = marker(at);
		if (child?.attrs.kind === 'begin') return name;
		if (child?.attrs.kind !== 'code') return undefined;
		if (/\S/.test(String(child.attrs.code ?? ''))) name = child;
	}
	return undefined;
}

/** A complex field whose result is empty, in one paragraph. */
interface EmptyField {
	/** Where its result goes: just after its `separate` marker. */
	at: number;
	instr: string;
	paragraph: ProseMirrorNode;
	begin: ProseMirrorNode;
	/** Its first instruction marker, and the one holding the first letter of the field name. */
	code?: ProseMirrorNode;
	name?: ProseMirrorNode;
	/** Where its markers start and end in the paragraph. */
	from: number;
	to: number;
}

/** The complex fields of `doc` that begin and end in one paragraph with nothing as their result. */
function emptyFields(doc: ProseMirrorNode): EmptyField[] {
	const found: EmptyField[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name !== 'paragraph') return true;
		const open: (Omit<EmptyField, 'at' | 'to'> & { separate?: number })[] = [];
		node.forEach((child, offset) => {
			if (child.type.name !== 'fieldMarker') return;
			const top = open.at(-1);
			const kind = child.attrs.kind;
			if (kind === 'begin') open.push({ instr: '', paragraph: node, begin: child, from: offset });
			else if (kind === 'code' && top && top.separate === undefined) {
				const code = String(child.attrs.code ?? '');
				top.instr += code;
				top.code ??= child;
				if (!top.name && /\S/.test(code)) top.name = child;
			} else if (kind === 'separate' && top) top.separate = offset + child.nodeSize;
			else if (kind === 'end' && top) {
				open.pop();
				const { separate, ...field } = top;
				if (separate === offset)
					found.push({ ...field, instr: field.instr.trim(), at: pos + 1 + offset, to: offset + 1 });
			}
		});
		return false;
	});
	return found;
}

/**
 * The result runs for the empty STYLEREF fields of `doc`: each takes the nearest text in its
 * style, formatted like its instruction (with `\* CHARFORMAT`, like the first letter of its name).
 */
function emptyStyleRefResults(
	doc: ProseMirrorNode,
	source: StyleRefSource,
): { at: number; nodes: ProseMirrorNode[] }[] {
	const results: { at: number; nodes: ProseMirrorNode[] }[] = [];
	for (const field of emptyFields(doc)) {
		const reference = parseStyleReference(field.instr);
		if (!reference || isFieldLocked(inlineNodeRun(field.begin))) continue;
		const at = source.index.get(String(field.paragraph.attrs.id));
		const paragraph = at === undefined ? undefined : source.paragraphs[at];
		const own = paragraph && runsAt(paragraph, field.from, field.to);
		const text = paragraph && bodyStyleRefResult(source, reference, paragraph, own);
		const code = reference.charFormat ? (field.name ?? field.code) : field.code;
		const run = code && inlineNodeRun(code);
		if (text && run)
			results.push({
				at: field.at,
				nodes: runToInlineNodes(fieldResultRun(run, field.instr, text), schema),
			});
	}
	return results;
}

/** The result `result` as `text` formatted like the instruction marker `code` (`\* CHARFORMAT`). */
function codeFormattedResult(
	result: FieldResult,
	code: ProseMirrorNode,
	text: string,
): ProseMirrorNode[] | undefined {
	const codeRun = inlineNodeRun(code);
	return codeRun
		? runToInlineNodes(withFieldCodeFormatting(result.run, codeRun, text), schema)
		: undefined;
}

/**
 * The marks of text formatted like `node`: its own for text, those its run properties give for a
 * line break, which holds them in `format`.
 */
function textMarks(node: ProseMirrorNode): readonly Mark[] {
	return node.isText
		? node.marks
		: runToInlineNodes({ ...inlineNodeRun(node)!, text: ' ' }, schema)[0]!.marks;
}

/** Whether the text and line breaks of `result` that show are formatted like the first of `nodes`. */
function formattedAs(doc: ProseMirrorNode, result: FieldResult, nodes: ProseMirrorNode[]) {
	const marks = nodes[0] && textMarks(nodes[0]);
	let same = marks !== undefined;
	for (const part of result.parts)
		doc.nodesBetween(part.from, part.to, (node) => {
			if (node.isInline && marks && !Mark.sameSet(textMarks(node), marks)) same = false;
		});
	return same;
}

/** What makes runs parts of one field's result: the field, its identity and its flags. */
function fieldIdentity(run: TextRun | undefined): string | undefined {
	return run?.field
		? JSON.stringify([
				run.field.instr,
				run.field.simple === true,
				run.fieldInstanceId ?? null,
				run.fieldFlags?.locked ?? null,
				run.fieldFlags?.dirty ?? null,
			])
		: undefined;
}

/** Whether a revision takes a run's text out of the document: deleted, or moved away. */
const removed = (run: TextRun | undefined) =>
	run?.revision?.kind === 'delete' || run?.revision?.kind === 'moveFrom';

/**
 * A field's whole result, with its line breaks. Text a revision removes is part of the field but
 * not of its result: `text` is what shows, a break read as `\n` as the model holds it.
 */
interface FieldResult extends FieldResultRange {
	/** The stretches that show, first to last: a new result goes into the first. */
	parts: { from: number; to: number }[];
	/** Its first text that shows, else its first line break: how a new result is formatted. */
	run: TextRun;
	/** Whether a revision removes some of its text. */
	removed: boolean;
}

/** The run of a node of a field's result: text marked with the field, or a line break of it. */
function resultRun(node: ProseMirrorNode): TextRun | undefined {
	const holds = node.isText
		? schema.marks.field!.isInSet(node.marks) !== undefined
		: node.type.name === 'hardBreak' && String(node.attrs.format ?? '').includes('"field"');
	const run = holds ? inlineNodeRun(node) : undefined;
	return run?.field ? run : undefined;
}

/**
 * The result of each field in `doc`: its text and the line breaks in it, before, between or after
 * the text, which the editor holds as `hardBreak` nodes of the field (the model holds them as
 * `\n` in the text). A result that is only line breaks is a result too; a field whose result a
 * revision removes whole has none that shows, and is left out: it keeps its text until the
 * revision is settled.
 */
function fieldResults(doc: ProseMirrorNode): FieldResult[] {
	const spans: { from: number; to: number; identity: string }[] = [];
	doc.descendants((node, pos) => {
		if (node.type.name !== 'paragraph') return true;
		let open: (typeof spans)[number] | undefined;
		node.forEach((child, offset) => {
			const identity = fieldIdentity(resultRun(child));
			const at = pos + 1 + offset;
			if (identity === undefined) open = undefined;
			else if (open?.identity === identity) open.to = at + child.nodeSize;
			else spans.push((open = { from: at, to: at + child.nodeSize, identity }));
		});
		return false;
	});
	return spans.flatMap(({ from, to }): FieldResult[] => {
		const parts: FieldResult['parts'] = [];
		let text = '';
		let first: ProseMirrorNode | undefined;
		let shown: ProseMirrorNode | undefined;
		let gone = false;
		doc.nodesBetween(from, to, (node, pos) => {
			if (!node.isInline) return true;
			if (removed(inlineNodeRun(node))) gone = true;
			else {
				const last = parts.at(-1);
				if (last?.to === pos) last.to = pos + node.nodeSize;
				else parts.push({ from: pos, to: pos + node.nodeSize });
				text += node.isText ? node.text! : '\n';
				shown ??= node;
				if (node.isText) first ??= node;
			}
			return false;
		});
		const run = shown && inlineNodeRun(first ?? shown);
		if (!run) return [];
		const marks = textMarks(first ?? shown!);
		const mark = schema.marks.field!.isInSet(marks)!;
		return [{ from, to, text, mark, marks, parts, run, removed: gone }];
	});
}

/** `text` as the result of `field`, formatted as its first run, a line break as `hardBreak`. */
function resultNodes(field: FieldResult, text: string): ProseMirrorNode[] {
	return text
		.split(/(\n)/)
		.flatMap((piece) =>
			piece === '\n'
				? runToInlineNodes({ ...field.run, text: piece }, schema)
				: piece
					? [schema.text(piece, field.marks)]
					: [],
		);
}

/** The runs of a model paragraph that hold its editor positions `start` to `end`. */
function runsAt(
	paragraph: Paragraph,
	start: number,
	end: number,
): { from: number; to: number } | undefined {
	let offset = 0;
	let from: number | undefined;
	let to: number | undefined;
	paragraph.runs.forEach((run, index) => {
		const next = offset + reviewSourceLength(run);
		if (from === undefined && next > start) from = index;
		if (offset < end) to = index;
		offset = next;
	});
	return from === undefined || to === undefined ? undefined : { from, to };
}

/**
 * Word's Update Field for the whole body: every `SEQ` caption is renumbered, then `REF` results
 * follow their bookmarked paragraph and `PAGEREF` results take the page from `pageOf`. A REF that
 * pointed at a caption's label and number keeps showing the label; a longer result is treated as
 * the entire caption. With the document's `model`, DOCPROPERTY results follow its properties and
 * `STYLEREF` results take the nearest text in their style before the field, else after it, which
 * an empty paragraph in the style makes empty (the field stays, with its instruction, and a later
 * update fills it). Fields with other
 * switches or a missing bookmark or style are left as they are. One undoable step; returns
 * whether anything changed.
 */
export function updateFields(
	view: EditorView,
	pageOf: (id: string) => string | undefined,
	model?: DocumentModel,
	options: FieldUpdateOptions = {},
): boolean {
	if (!view.editable) return false;
	const tr = view.state.tr;
	refreshFieldResults(tr, pageOf, false, model, options);
	if (!tr.docChanged) return false;
	view.dispatch(closeHistory(tr));
	return true;
}

/**
 * The refresh behind `updateFields`, applied to `tr` so other commands (a new caption) can include
 * it in their own undo step. Without `pageOf`, `PAGEREF` results are left alone: pages need a layout.
 * With `captionsOnly`, only references that quote a caption are refreshed.
 */
export function refreshFieldResults(
	tr: Transaction,
	pageOf?: (id: string) => string | undefined,
	captionsOnly = false,
	model?: DocumentModel,
	options: FieldUpdateOptions = {},
): Transaction {
	const start = tr.steps.length;
	const scope: FieldScope = {
		...options,
		inScope: (from, to) => {
			if (!options.ranges) return true;
			const mapping: Mappable = tr.mapping.slice(start);
			return options.ranges.some(
				(range) => from >= mapping.map(range.from, -1) && to <= mapping.map(range.to, 1),
			);
		},
	};
	for (const label of new Set(
		fieldResultRanges(tr.doc)
			.filter((run) => scope.inScope(run.from, run.to))
			.map((run) => seqLabelOf(schema.text('x', [run.mark])))
			.filter((label): label is string => label !== undefined)
			.map((label) => label.toLowerCase()),
	))
		renumberCaptions(tr, label);
	// Fields read one another: a REF quotes a caption whose chapter number is a STYLEREF, a
	// STYLEREF reads a heading that holds a REF. Each pass reads the document as the one before
	// left it, so one update brings both up to date (a longer chain or a loop stops after three).
	for (let pass = 0; pass < 3 && refreshPass(tr, pageOf, captionsOnly, model, scope); pass++);
	return tr;
}

/** What else an update gives fields, and which fields it updates. */
export interface FieldUpdateOptions {
	/** PAGE, NUMPAGES and SECTIONPAGES results, from a pagination of the document. */
	pages?: FieldPageLookup;
	/** DATE and TIME results: the time of the update. */
	now?: Date;
	clockDefaults?: ClockFieldDefaults;
	/** Update only the fields whose results lie in these ranges (positions when called). */
	ranges?: readonly { from: number; to: number }[];
	/** Formats the `\#` number pictures of formulas (the mail merge's `formatMergeNumber`). */
	numberPicture?: (value: number, picture: string) => string;
	/** FILENAME's result: the file's name as the host gave it. */
	fileName?: string;
	/** USERNAME's result: the review author, unless it is the placeholder name. */
	userName?: string;
	/** The table references of formulas (`loadFormulaTableReferences`). */
	tableReferences?: (
		blocks: readonly DocumentModel['blocks'][number][],
	) => (paragraph: Paragraph) => FormulaReferences | undefined;
}

interface FieldScope extends FieldUpdateOptions {
	inScope(from: number, to: number): boolean;
}

const CLOCK_FIELD_NAMES: ReadonlySet<string> = new Set(['DATE', 'TIME']);

/** One pass of `refreshFieldResults` over the fields as `tr` has them; whether it changed any. */
function refreshPass(
	tr: Transaction,
	pageOf: ((id: string) => string | undefined) | undefined,
	captionsOnly: boolean,
	model: DocumentModel | undefined,
	scope: FieldScope,
): boolean {
	const targets = bookmarkTargets(tr.doc);
	// STYLEREF reads the document as the captions renumbered above and the passes before have
	// left it.
	const current =
		model && !captionsOnly && tr.docChanged ? docToModel(tr.doc, model, tr.before) : model;
	const source = current && !captionsOnly ? styleRefSource(current) : undefined;
	// DOCPROPERTY and the other fields whose results the document itself gives.
	const computed =
		current && !captionsOnly
			? computedFields(current, {
					errors: true,
					explicitUpdate: true,
					...(scope.pages && { pages: scope.pages }),
					...(scope.now && { now: scope.now }),
					...(scope.clockDefaults && { clockDefaults: scope.clockDefaults }),
					...(scope.numberPicture && { numberPicture: scope.numberPicture }),
					...(scope.tableReferences && { tableReferences: scope.tableReferences }),
					...(scope.fileName && { fileName: scope.fileName }),
					...(scope.userName && { userName: scope.userName }),
				})
			: undefined;
	const computes = (name: string) =>
		COMPUTED_FIELD_NAMES.has(name.startsWith('=') ? '=' : name) ||
		(scope.now !== undefined && CLOCK_FIELD_NAMES.has(name)) ||
		(scope.pages !== undefined && PAGE_FIELD_NAMES.has(name));
	const changes: Array<{ run: FieldResult; text: string; formatted?: ProseMirrorNode[] }> = [];
	for (const run of fieldResults(tr.doc)) {
		if (!scope.inScope(run.from, run.to)) continue;
		if (isFieldLocked(inlineNodeRun(schema.text('x', run.marks)))) continue;
		const styleRef = source && parseStyleReference(String(run.mark.attrs.instr ?? ''));
		if (styleRef) {
			const $from = tr.doc.resolve(run.from);
			const at = source.index.get(String($from.parent.attrs.id));
			const paragraph = at === undefined ? undefined : source.paragraphs[at];
			const field =
				paragraph && runsAt(paragraph, run.from - $from.start(), run.to - $from.start());
			const text = paragraph && bodyStyleRefResult(source, styleRef, paragraph, field);
			// `\* CHARFORMAT`: the result takes the formatting of the field name's first letter, also
			// when its text is already current.
			const code = styleRef.charFormat ? fieldNameMarker($from.parent, $from.index()) : undefined;
			const formatted = code && text ? codeFormattedResult(run, code, text) : undefined;
			if (
				text !== undefined &&
				(text !== run.text || (formatted && !formattedAs(tr.doc, run, formatted)))
			)
				changes.push({ run, text, ...(formatted ? { formatted } : {}) });
			continue;
		}
		const instr = String(run.mark.attrs.instr ?? '');
		if (computed && computes(fieldName(instr))) {
			const $from = tr.doc.resolve(run.from);
			const at = source?.index.get(String($from.parent.attrs.id));
			const paragraph = at === undefined ? undefined : source?.paragraphs[at];
			const field =
				paragraph && runsAt(paragraph, run.from - $from.start(), run.to - $from.start());
			const result = paragraph && field && computed.result({ from: field.from, instr }, paragraph);
			if (result) {
				const formatted = result.bold
					? runToInlineNodes({ ...run.run, text: result.text, bold: true }, schema)
					: undefined;
				if (result.text !== run.text || (formatted && !formattedAs(tr.doc, run, formatted)))
					changes.push({ run, text: result.text, ...(formatted ? { formatted } : {}) });
			}
			continue;
		}
		const match = REFERENCE.exec(instr);
		if (!match || !plainSwitches(match[3] ?? '')) continue;
		const bookmark = targets.get((match[2] ?? '').replace(/^"|"$/g, ''));
		const target = bookmark?.paragraph;
		if (!target || (captionsOnly && captionLabel(target) === undefined)) continue;
		let text: string | undefined;
		if (match[1]!.toUpperCase() === 'PAGEREF') text = pageOf?.(String(target.attrs.id));
		else {
			// A REF shows the bookmarked text (Word's result); a caption's number may follow it.
			const label = captionLabel(target);
			const whole = bookmark.text.trim();
			text = label !== undefined && run.text.trim().length <= label.length ? label : whole;
		}
		if (text && text !== run.text) changes.push({ run, text });
	}
	const edits = changes.map(({ run, text, formatted }) => ({
		at: run.from,
		apply: () => {
			const [first, ...rest] = run.parts;
			// The new result goes into the first stretch that shows; text a revision removes stays.
			for (const part of rest.reverse()) tr.delete(part.from, part.to);
			if (text)
				markGenerated(tr, formatted ?? []).replaceWith(
					first!.from,
					first!.to,
					formatted ?? resultNodes(run, text),
				);
			// An empty result keeps its field: removed text that stays holds it, or what shows
			// becomes one letter of its text first, so that a simple field is found as one result to
			// empty, which keeps its instruction.
			else if (run.removed) tr.delete(first!.from, first!.to);
			else {
				tr.replaceWith(first!.from, first!.to, schema.text('x', run.marks));
				if (!emptySimpleFieldResult(tr, first!.from, first!.from + 1))
					tr.delete(first!.from, first!.from + 1);
			}
		},
	}));
	if (source)
		for (const { at, nodes } of emptyStyleRefResults(tr.doc, source))
			if (scope.inScope(at, at))
				edits.push({ at, apply: () => void markGenerated(tr, nodes).insert(at, nodes) });
	// Later fields first, so an edit never shifts the positions still to be processed.
	for (const edit of edits.sort((a, b) => b.at - a.at)) edit.apply();
	return edits.length > 0;
}
