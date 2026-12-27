import { Fragment, Slice, type Node } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';
import { fieldRefusedInPaste } from '../field-from-outside';
import { fieldResultRanges } from './field-results';
import { inlineRunProperties, updatedInlineRunAttributes } from './inline-run-properties';

/**
 * A copy of a complex field is another field: it gives up the field's identity
 * (`TextRun.fieldInstanceId`), so that two fields never share one.
 */
function withoutIdentity(node: Node): Node {
	const marks = node.marks.flatMap((mark) => {
		if (mark.type.name !== 'runProperties' || !mark.attrs.props?.fieldInstanceId) return [mark];
		const { fieldInstanceId: _identity, ...props } = mark.attrs.props;
		return Object.keys(props).length ? [mark.type.create({ ...mark.attrs, props })] : [];
	});
	const format = !node.isText && node.type.spec.attrs?.format ? inlineRunProperties(node) : {};
	if (!format.fieldInstanceId) return node.mark(marks);
	const { fieldInstanceId: _identity, ...rest } = format;
	return node.type.create(
		updatedInlineRunAttributes(node, Object.keys(rest).length ? JSON.stringify(rest) : null),
		node.content,
		marks,
	);
}

interface OpenField {
	positions: number[];
	result: boolean;
	valid: boolean;
	/** The instruction so far: its code markers and any text between them. */
	code: string;
	/** Whether the text of the instruction so far is a tracked insertion or deletion. */
	tracked: string | undefined;
	/**
	 * All the instruction holds, nested fields and their results included, and all the result holds;
	 * undefined when that is too much to compare.
	 */
	content: string | undefined;
	shown: string | undefined;
	/** How deep fields nest in it. */
	depth: number;
}

/** How long an instruction may be, and how deep fields may nest in it, to be known again when pasted. */
const MAX_KNOWN = 65_536;
const MAX_KNOWN_DEPTH = 8;

/**
 * Adds to what an instruction, or the result after it, holds. Each part has its length, so that
 * parts cannot be confused; undefined is a part that is too much to compare.
 */
function addContent(field: OpenField, part: string | undefined): void {
	const side = field.result ? 'shown' : 'content';
	const known = field[side];
	if (known === undefined) return;
	const next = part === undefined ? undefined : `${known}${part.length}:${part}`;
	field[side] = next !== undefined && next.length <= MAX_KNOWN ? next : undefined;
}

/** Adds a nested field, with the result it shows, to the field around it. */
function addNested(field: OpenField, { content, shown, depth }: OpenField): void {
	field.depth = Math.max(field.depth, depth + 1);
	addContent(
		field,
		content === undefined || shown === undefined || field.depth > MAX_KNOWN_DEPTH
			? undefined
			: `field ${content.length} ${content}${shown}`,
	);
}

/**
 * The instructions a paste refuses (`fieldRefusedInPaste`) of the fields that were copied, cut or
 * dragged in one editor, exactly as they were. Pasted there again they may stay, since the document
 * holds them already; markup that anyone else puts on the clipboard can at most repeat one of them.
 */
export class CopiedFields {
	static readonly #MAX = 10_000;
	static readonly #MAX_LENGTH = 1_048_576;
	readonly #known = new Set<string>();
	#length = 0;

	/** Remembers the fields of a copied slice, the oldest making room, and gives the slice back. */
	remember(slice: Slice): Slice {
		wholeFields(slice, (content) => {
			if (content !== undefined) this.#add(`c${content}`);
			return true;
		});
		slice.content.descendants((node) => {
			for (const { instr } of fieldsOf(node))
				if (fieldRefusedInPaste(instr) && instr.length <= MAX_KNOWN) this.#add(`f${instr}`);
		});
		return slice;
	}

	#add(key: string): void {
		if (this.#known.delete(key)) this.#length -= key.length;
		this.#known.add(key);
		this.#length += key.length;
		for (const oldest of this.#known) {
			if (this.#known.size <= CopiedFields.#MAX && this.#length <= CopiedFields.#MAX_LENGTH) break;
			this.#known.delete(oldest);
			this.#length -= oldest.length;
		}
	}

	/** Whether the markers of a field hold an instruction that was copied here. */
	hasMarkers = (content: string | undefined): boolean =>
		content !== undefined && this.#known.size > 0 && this.#known.has(`c${content}`);

	/** Whether the text of a field names an instruction that was copied here. */
	hasInstruction = (instr: string): boolean => this.#known.has(`f${instr}`);
}

/** The field metadata a node carries: its mark's, and an inline object's own. */
function fieldsOf(node: Node): { instr: string; simple?: boolean }[] {
	const mark = node.marks.find(({ type }) => type.name === 'field');
	const own =
		!node.isText && node.type.spec.attrs?.format ? inlineRunProperties(node).field : undefined;
	return [...(mark ? [mark.attrs] : []), ...(own ? [own] : [])] as {
		instr: string;
		simple?: boolean;
	}[];
}

/** How long an instruction may go on without its name being settled, in a pasted field. */
const MAX_UNNAMED = 256;

/** Whether an instruction's name can no longer change with what follows. */
const isNamed = (code: string) => /^[\s"\\]*(?:[a-z]+[^a-z]|[^\s"\\a-z])/iu.test(code);

/** The tracked change a node is part of, as far as it decides whether the node stays. */
function trackedChange(node: Node): string {
	const marks = node.marks.map((mark) => mark.type.name);
	const format = !node.isText && node.type.spec.attrs?.format ? inlineRunProperties(node) : {};
	const revision =
		format.revision ?? node.marks.find((mark) => mark.attrs.props?.revision)?.attrs.props.revision;
	return (
		['insertion', 'deletion'].filter((name) => marks.includes(name)).join() + (revision?.kind ?? '')
	);
}

/**
 * Adds a piece of an instruction. The name must be plain to read: one that depends on which
 * tracked changes are accepted, or that is not settled within `MAX_UNNAMED` characters, makes the
 * field invalid.
 */
function addCode(field: OpenField, node: Node, code: string): void {
	if (field.result || !field.valid || !code) return;
	if (!isNamed(field.code)) {
		if (field.code.length > MAX_UNNAMED) {
			field.valid = false;
			return;
		}
		const tracked = trackedChange(node);
		if (field.tracked !== undefined && field.tracked !== tracked) field.valid = false;
		field.tracked = tracked;
	}
	field.code += code;
}

/**
 * The positions of the whole complex fields of `slice`: their markers and the objects in them.
 * With `allows`, which is asked about each field that a paste must not bring, one it refuses is not
 * one of them, nor one whose name another field supplies.
 */
function wholeFields(slice: Slice, allows?: (content: string | undefined) => boolean): Set<number> {
	const refuseOutside = allows !== undefined;
	const complete = new Set<number>();
	const stack: OpenField[] = [];
	slice.content.descendants((node, pos) => {
		if (node.type.name === 'fieldMarker') {
			if (node.attrs.kind === 'begin') {
				const outer = stack.at(-1);
				if (refuseOutside && outer && !outer.result && !isNamed(outer.code)) outer.valid = false;
				stack.push({
					positions: [pos],
					result: false,
					valid: true,
					code: '',
					tracked: undefined,
					content: '',
					shown: '',
					depth: 0,
				});
			} else if (node.attrs.kind === 'end') {
				const open = stack.pop();
				if (allows && open?.valid && fieldRefusedInPaste(open.code) && !allows(open.content))
					open.valid = false;
				if (open?.valid) {
					complete.add(pos);
					for (const child of open.positions) complete.add(child);
				}
				const outer = stack.at(-1);
				if (refuseOutside && outer) {
					if (!open?.valid && !outer.result) outer.valid = false;
					if (open) addNested(outer, open);
				}
			} else {
				const open = stack.at(-1);
				if (open) {
					open.positions.push(pos);
					if (node.attrs.kind === 'code') {
						open.valid &&= !open.result;
						if (refuseOutside) {
							const code = String(node.attrs.code ?? '');
							addCode(open, node, code);
							addContent(open, `code ${trackedChange(node)} ${code}`);
						}
					} else if (node.attrs.kind === 'separate') {
						open.valid &&= !open.result;
						open.result = true;
					} else open.valid = false;
				}
			}
		} else if (node.isInline && node.isLeaf && stack.length) {
			const open = stack.at(-1)!;
			open.positions.push(pos);
			if (refuseOutside) {
				addCode(open, node, node.text ?? ' ');
				addContent(open, `${node.type.name} ${trackedChange(node)} ${node.text ?? ''}`);
			}
		}
	});
	return complete;
}

/**
 * Incomplete field fragments become literals; complete complex fields retain their markers and
 * result, without their identity. A field without markers has only its result in the slice, so
 * `isWhole` tells whether the one at a position of the slice is all there.
 */
export function fieldClipboardSlice(
	slice: Slice,
	isWhole: (pos: number) => boolean = () => false,
): Slice {
	const complete = wholeFields(slice);
	return projectFields(
		slice,
		complete,
		({ simple }, pos) => (simple ? isWhole(pos) : complete.has(pos)),
		withoutIdentity,
	);
}

/**
 * `slice`, copied from the selection of `state`, with the fields that are whole in it. A selection
 * of just what a field shows is its text, as with a field that has markers.
 */
export function copiedFieldSlice(slice: Slice, { doc, selection }: EditorState): Slice {
	const { from, to } = selection;
	const cut = fieldResultRanges(doc).filter(
		(range) =>
			range.mark.attrs.simple &&
			(range.from < from || range.to > to || (range.from === from && range.to === to)),
	);
	return fieldClipboardSlice(slice, (pos) => {
		const at = pos - slice.openStart + from;
		return !cut.some((range) => at < range.to && at >= Math.max(from, range.from));
	});
}

/**
 * A pasted or dropped slice without the fields a paste must not bring (`fieldRefusedInPaste`):
 * they leave their result as text, and so does a complex field that is not whole. Any page can write
 * the markup of the editor's own copies, so only an instruction that `copied` holds, exactly, stays.
 */
export function pastedFieldSlice(slice: Slice, copied?: CopiedFields): Slice {
	const complete = wholeFields(slice, (content) => Boolean(copied?.hasMarkers(content)));
	return projectFields(
		slice,
		complete,
		({ instr, simple }, pos) =>
			(!fieldRefusedInPaste(instr) || Boolean(copied?.hasInstruction(instr))) &&
			(Boolean(simple) || complete.has(pos)),
		(node) => node,
	);
}

/**
 * The run properties mark never holds a field here (the field mark does), but a page's
 * `data-run-props` can, and it would win over the field mark when the text becomes a run.
 */
function withoutStrayField(node: Node): Node {
	if (!node.marks.some((mark) => mark.attrs.props?.field)) return node;
	return node.mark(
		node.marks.map((mark) => {
			if (!mark.attrs.props?.field) return mark;
			const { field: _field, ...props } = mark.attrs.props;
			return mark.type.create({ ...mark.attrs, props });
		}),
	);
}

/** `slice` with the markers in `complete`, and with the field metadata `keep` accepts. */
function projectFields(
	slice: Slice,
	complete: ReadonlySet<number>,
	keep: (field: { instr: string; simple?: boolean }, pos: number) => boolean,
	kept: (node: Node) => Node,
): Slice {
	const project = (node: Node, pos: number): Node | null => {
		if (node.type.name === 'fieldMarker' && !complete.has(pos)) return null;
		if (!node.isLeaf) {
			const children: Node[] = [];
			node.forEach((child, offset) => {
				const projected = project(withoutStrayField(child), pos + 1 + offset);
				if (projected) children.push(projected);
			});
			return node.copy(Fragment.fromArray(children));
		}
		const properties =
			!node.isText && node.type.spec.attrs?.format ? inlineRunProperties(node) : undefined;
		const field = node.marks.find((mark) => mark.type.name === 'field');
		const cached = properties?.field;
		const sources = fieldsOf(node);
		if (!sources.length) return complete.has(pos) ? kept(node) : node;
		if (sources.every((source) => keep(source, pos))) return kept(node);
		const marks = node.marks.flatMap((mark) => {
			if (mark.type === field?.type) return [];
			if (mark.type.name !== 'runProperties') return [mark];
			const { fieldInstanceId: _identity, fieldFlags: _flags, ...props } = mark.attrs.props ?? {};
			return Object.keys(props).length ? [mark.type.create({ ...mark.attrs, props })] : [];
		});
		if (!properties || !cached) return node.mark(marks);
		const { field: _field, fieldInstanceId: _id, fieldFlags: _flags, ...literal } = properties;
		return node.type.create(
			updatedInlineRunAttributes(
				node,
				Object.keys(literal).length ? JSON.stringify(literal) : null,
			),
			node.content,
			marks,
		);
	};
	const children: Node[] = [];
	slice.content.forEach((node, offset) => {
		const projected = project(withoutStrayField(node), offset);
		if (projected) children.push(projected);
	});
	return new Slice(Fragment.fromArray(children), slice.openStart, slice.openEnd);
}
