// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The fields of an editor document, as Word's field commands (Update Field, Toggle Field Codes,
// Lock, Unlink) see them: a complex field from its `begin` marker to its `end` marker (which may be
// in a later paragraph, as a table of contents is), with its instruction and result; a simple
// field (`w:fldSimple`) as the result text that carries its mark. DOM-free.
import type { Mark, Node as ProseMirrorNode } from 'prosemirror-model';

/** One field of the document, in document order of its start. */
export interface EditorField {
	simple: boolean;
	/** The field's own instruction (a nested field's code is not part of it), trimmed. */
	instr: string;
	/** Its `begin` marker, or the first node of a simple field's result. */
	from: number;
	/** Just past its `end` marker, or past the last node of a simple field's result. */
	to: number;
	/** Its `separate` marker; undefined for a simple field and a field saved without a result. */
	separate?: number;
	/** Its result: from after `separate` to its `end` marker; a simple field's own text. */
	result?: { from: number; to: number };
	/** The instruction markers of its own code, in order. */
	codes: number[];
	/** `w:fldLock`: updates leave its result alone. */
	locked: boolean;
	/** The field this one is nested in (its index in the list), if any. */
	parent?: number;
	/** Whether it sits in its parent's instruction rather than its result. */
	inCode: boolean;
}

/** The run properties a marker or a text node carries in its editor form. */
function formatOf(node: ProseMirrorNode): Record<string, unknown> | undefined {
	if (node.isText) {
		const props = node.marks.find((mark) => mark.type.name === 'runProperties')?.attrs.props;
		return props && typeof props === 'object' ? (props as Record<string, unknown>) : undefined;
	}
	const format = node.attrs.format;
	if (typeof format !== 'string' || !format) return undefined;
	try {
		const parsed: unknown = JSON.parse(format);
		return parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>) : undefined;
	} catch {
		return undefined;
	}
}

const lockedFormat = (format: Record<string, unknown> | undefined): boolean =>
	(format?.fieldFlags as { locked?: unknown } | undefined)?.locked === true;

/** The field mark of a text node, when it shows a field's result. */
export function fieldMarkOf(node: ProseMirrorNode | null | undefined): Mark | undefined {
	return node?.isText ? node.marks.find((mark) => mark.type.name === 'field') : undefined;
}

/** What makes adjacent text one simple field: its instruction, identity and flags. */
function simpleIdentity(node: ProseMirrorNode): string | undefined {
	const mark = fieldMarkOf(node);
	if (!mark?.attrs.simple) return undefined;
	const format = formatOf(node);
	return JSON.stringify([
		mark.attrs.instr,
		format?.fieldInstanceId ?? null,
		lockedFormat(format),
		(format?.fieldFlags as { dirty?: unknown } | undefined)?.dirty ?? null,
	]);
}

/**
 * The fields of `doc`, nested ones included, ordered by where they start. A `begin` marker
 * without its `end` (a document cut in the middle of a field) closes at the end of the document.
 */
export function editorFields(doc: ProseMirrorNode): EditorField[] {
	const fields: EditorField[] = [];
	const open: { index: number; inResult: boolean }[] = [];
	let simple: { index: number; identity: string } | undefined;
	doc.descendants((node, pos) => {
		if (!node.isInline) {
			simple = undefined;
			return true;
		}
		const top = open.at(-1);
		const parentOf = () => (top === undefined ? {} : { parent: top.index, inCode: !top.inResult });
		if (node.type.name === 'fieldMarker') {
			simple = undefined;
			const kind = node.attrs.kind;
			if (kind === 'begin') {
				fields.push({
					simple: false,
					instr: '',
					from: pos,
					to: pos + 1,
					codes: [],
					locked: lockedFormat(formatOf(node)),
					inCode: false,
					...parentOf(),
				});
				open.push({ index: fields.length - 1, inResult: false });
			} else if (top && kind === 'code' && !top.inResult) {
				const field = fields[top.index]!;
				field.instr += String(node.attrs.code ?? '');
				field.codes.push(pos);
			} else if (top && kind === 'separate' && !top.inResult) {
				top.inResult = true;
				fields[top.index]!.separate = pos;
			} else if (top && kind === 'end') {
				open.pop();
				const field = fields[top.index]!;
				field.to = pos + 1;
				if (field.separate !== undefined) field.result = { from: field.separate + 1, to: pos };
			}
			return false;
		}
		const identity = simpleIdentity(node);
		if (identity === undefined) simple = undefined;
		else if (simple?.identity === identity && fields[simple.index]!.to === pos) {
			const field = fields[simple.index]!;
			field.to = pos + node.nodeSize;
			field.result = { from: field.from, to: field.to };
		} else {
			fields.push({
				simple: true,
				instr: String(fieldMarkOf(node)!.attrs.instr ?? ''),
				from: pos,
				to: pos + node.nodeSize,
				result: { from: pos, to: pos + node.nodeSize },
				codes: [],
				locked: lockedFormat(formatOf(node)),
				...parentOf(),
				inCode: top !== undefined && !top.inResult,
			});
			simple = { index: fields.length - 1, identity };
		}
		return false;
	});
	for (const { index } of open) {
		const field = fields[index]!;
		field.to = doc.content.size;
		if (field.separate !== undefined) field.result = { from: field.separate + 1, to: field.to };
	}
	for (const field of fields) field.instr = field.instr.trim();
	return fields;
}

/**
 * The fields a command acts on for the selection `from..to`, as Word's do: those the selection
 * overlaps, or with a caret, those the caret is inside (between the field's first and last
 * position, so the innermost field and the fields around it).
 */
export function fieldsInRange(fields: readonly EditorField[], from: number, to: number) {
	return fields.filter((field) =>
		from === to ? field.from < from && from < field.to : field.from < to && from < field.to,
	);
}
