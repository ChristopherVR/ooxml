// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Word's structural field edits on an editor document: Lock Fields (Ctrl+F11) and Unlock Fields
// (Ctrl+Shift+F11) set `w:fldLock` on a field; Unlink Fields (Ctrl+Shift+F9) replaces a field with
// its result; a new instruction replaces a field's code (Edit Hyperlink on a HYPERLINK field).
// Each node is rewritten through its run, so the model sees exactly the change. DOM-free.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import type { TextRun } from '../model';
import { inlineNodeRun, runToInlineNodes } from './run-adapter';
import type { EditorField } from './editor-fields';

/** Rewrites the inline node at `pos` (a position in `tr.doc`) through its run. */
function rewriteNode(tr: Transaction, pos: number, change: (run: TextRun) => TextRun | undefined) {
	const node = tr.doc.nodeAt(pos);
	const run = node && inlineNodeRun(node);
	if (!node || !run) return;
	const next = change(run);
	if (!next) return;
	tr.replaceWith(pos, pos + node.nodeSize, runToInlineNodes(next, tr.doc.type.schema));
}

/** The inline nodes of `from..to` in `doc`, last first, so rewriting one never moves the others. */
function inlineNodesBackwards(doc: ProseMirrorNode, from: number, to: number): number[] {
	const found: number[] = [];
	doc.nodesBetween(from, to, (node, pos) => {
		if (!node.isInline) return true;
		if (pos >= from && pos + node.nodeSize <= to) found.push(pos);
		return false;
	});
	return found.reverse();
}

function withLock(run: TextRun, locked: boolean): TextRun {
	const flags = { ...run.fieldFlags };
	if (locked) flags.locked = true;
	else delete flags.locked;
	const { fieldFlags: _old, ...rest } = run;
	return Object.keys(flags).length ? { ...rest, fieldFlags: flags } : rest;
}

/**
 * Locks or unlocks `fields` (of `tr.doc`): a complex field's `begin` marker carries `w:fldLock`
 * and its result runs mirror it, as the loader reads them; a simple field's result runs carry it
 * for its `w:fldSimple`. Returns whether anything changed.
 */
export function setFieldsLocked(
	tr: Transaction,
	fields: readonly EditorField[],
	locked: boolean,
): boolean {
	const before = tr.steps.length;
	for (const field of [...fields].filter((item) => item.locked !== locked).reverse()) {
		const result = field.result && {
			from: tr.mapping.map(field.result.from),
			to: tr.mapping.map(field.result.to, -1),
		};
		if (result)
			for (const pos of inlineNodesBackwards(tr.doc, result.from, result.to))
				rewriteNode(tr, pos, (run) =>
					run.field?.instr === field.instr ? withLock(run, locked) : undefined,
				);
		if (!field.simple)
			rewriteNode(tr, tr.mapping.map(field.from), (run) =>
				run.fieldChar === 'begin' ? withLock(run, locked) : undefined,
			);
	}
	return tr.steps.length > before;
}

/**
 * Replaces each of `fields` with its result, as Word's Unlink Fields does: the markers and the
 * instruction go, the result text stays as plain text (a field without a result leaves nothing).
 * A field nested in an unlinked field's instruction goes with that instruction. Returns whether
 * anything changed.
 */
export function unlinkFields(tr: Transaction, fields: readonly EditorField[]): boolean {
	const before = tr.steps.length;
	// The outermost first would move the nested ones: work from the last start backwards.
	for (const field of [...fields].sort((a, b) => b.from - a.from)) {
		if (tr.mapping.map(field.from) >= tr.mapping.map(field.to, -1)) continue;
		const result = field.result && {
			from: tr.mapping.map(field.result.from),
			to: tr.mapping.map(field.result.to, -1),
		};
		if (result)
			for (const pos of inlineNodesBackwards(tr.doc, result.from, result.to))
				rewriteNode(tr, pos, (run) => {
					if (run.field?.instr !== field.instr) return undefined;
					const { field: _field, fieldFlags: _flags, fieldInstanceId: _id, ...plain } = run;
					return plain;
				});
		if (field.simple) continue;
		// Its end marker, then everything from its begin marker to its result.
		const end = tr.mapping.map(field.to, -1);
		if (tr.doc.nodeAt(end - 1)?.attrs.kind === 'end') tr.delete(end - 1, end);
		const start = tr.mapping.map(field.from);
		const resultStart =
			field.separate === undefined
				? tr.mapping.map(field.to, -1)
				: tr.mapping.map(field.separate) + 1;
		if (resultStart > start) tr.delete(start, resultStart);
	}
	return tr.steps.length > before;
}

/**
 * Gives the complex `field` the instruction `instr`: its first instruction marker takes the whole
 * code (formatted as it was) and the others go. Returns whether anything changed.
 */
export function setFieldInstruction(tr: Transaction, field: EditorField, instr: string): boolean {
	if (field.simple || !field.codes.length) return false;
	const [first, ...rest] = field.codes;
	const before = tr.steps.length;
	for (const pos of [...rest].reverse()) {
		const at = tr.mapping.map(pos);
		if (tr.doc.nodeAt(at)?.type.name === 'fieldMarker') tr.delete(at, at + 1);
	}
	const at = tr.mapping.map(first!);
	const node = tr.doc.nodeAt(at);
	if (node?.type.name === 'fieldMarker' && node.attrs.code !== instr)
		tr.setNodeMarkup(at, undefined, { ...node.attrs, code: instr });
	return tr.steps.length > before;
}
