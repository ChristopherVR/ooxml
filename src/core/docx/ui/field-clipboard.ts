import { Fragment, Slice, type Node } from 'prosemirror-model';
import { fieldFromOutside } from '../field-from-outside';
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
 * With `refuseOutside`, a field that reaches outside the document is not one of them, nor one
 * whose name another field supplies.
 */
function wholeFields(slice: Slice, refuseOutside: boolean): Set<number> {
	const complete = new Set<number>();
	const stack: OpenField[] = [];
	slice.content.descendants((node, pos) => {
		if (node.type.name === 'fieldMarker') {
			if (node.attrs.kind === 'begin') {
				const outer = stack.at(-1);
				if (refuseOutside && outer && !outer.result && !isNamed(outer.code)) outer.valid = false;
				stack.push({ positions: [pos], result: false, valid: true, code: '', tracked: undefined });
			} else if (node.attrs.kind === 'end') {
				const open = stack.pop();
				if (refuseOutside && open && fieldFromOutside(open.code)) open.valid = false;
				if (open?.valid) {
					complete.add(pos);
					for (const child of open.positions) complete.add(child);
				}
				const outer = stack.at(-1);
				if (refuseOutside && !open?.valid && outer && !outer.result) outer.valid = false;
			} else {
				const open = stack.at(-1);
				if (open) {
					open.positions.push(pos);
					if (node.attrs.kind === 'code') {
						open.valid &&= !open.result;
						if (refuseOutside) addCode(open, node, String(node.attrs.code ?? ''));
					} else if (node.attrs.kind === 'separate') {
						open.valid &&= !open.result;
						open.result = true;
					} else open.valid = false;
				}
			}
		} else if (node.isInline && node.isLeaf && stack.length) {
			const open = stack.at(-1)!;
			open.positions.push(pos);
			if (refuseOutside) addCode(open, node, node.text ?? ' ');
		}
	});
	return complete;
}

/**
 * Incomplete field fragments become literals; complete complex fields retain their markers and
 * result, without their identity.
 */
export function fieldClipboardSlice(slice: Slice): Slice {
	const complete = wholeFields(slice, false);
	return projectFields(
		slice,
		complete,
		({ simple }, pos) => !simple && complete.has(pos),
		withoutIdentity,
	);
}

/**
 * A pasted or dropped slice without the fields that reach outside the document (`fieldFromOutside`):
 * they leave their result as text, and so does a complex field that is not whole. It applies to any
 * slice, the editor's own copies included, because any page can write the same markup.
 */
export function pastedFieldSlice(slice: Slice): Slice {
	const complete = wholeFields(slice, true);
	return projectFields(
		slice,
		complete,
		({ instr, simple }, pos) => !fieldFromOutside(instr) && (Boolean(simple) || complete.has(pos)),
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
		if (!field && !cached) return complete.has(pos) ? kept(node) : node;
		const sources = [...(field ? [field.attrs] : []), ...(cached ? [cached] : [])];
		if (sources.every((source) => keep(source as { instr: string; simple?: boolean }, pos)))
			return kept(node);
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
