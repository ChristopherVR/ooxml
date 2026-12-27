import { describe, expect, it } from 'vitest';
import { Fragment, Schema, Slice, type Mark, type Node } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import {
	copiedFieldSlice,
	CopiedFields,
	fieldClipboardSlice,
	pastedFieldSlice,
} from './field-clipboard';
import { markSpecs } from './schema-marks';
import {
	fieldMarkerNodeSpec,
	hardBreakNodeSpec,
	pageBreakNodeSpec,
	noteReferenceNodeSpec,
} from './break-note-schema';
import { runToInlineNodes, inlineNodeRun } from './run-adapter';
const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*' },
		text: { group: 'inline' },
		fieldMarker: fieldMarkerNodeSpec,
		hardBreak: hardBreakNodeSpec,
		pageBreak: pageBreakNodeSpec,
		noteReference: noteReferenceNodeSpec,
	},
	marks: markSpecs,
});
const result = runToInlineNodes(
	{ text: 'AB', field: { instr: 'REF Bookmark' }, bold: true },
	schema,
)[0]!;
const marker = (kind: 'begin' | 'end') => schema.node('fieldMarker', { kind });
it.each([
	{ text: '\n' },
	{ text: '', break: 'page' as const },
	{ text: '', noteReference: { kind: 'footnote' as const, id: '7' } },
])(
	'projects standalone cached inline objects without losing their own properties: %j',
	(content) => {
		const atom = runToInlineNodes(
			{
				...content,
				bold: true,
				field: { instr: 'REF Target', simple: true },
				fieldInstanceId: 'source',
			},
			schema,
		)[0]!;
		const copied = fieldClipboardSlice(new Slice(Fragment.from(atom), 0, 0)).content.firstChild!;
		expect(inlineNodeRun(copied)).toEqual({ ...content, bold: true });
		expect(inlineNodeRun(atom)?.field).toEqual({ instr: 'REF Target', simple: true });
	},
);
it('retains a complete complex field cached line break and its effective formatting', () => {
	const atom = runToInlineNodes(
		{ text: '\n', bold: true, field: { instr: 'REF Target' } },
		schema,
	)[0]!;
	const effective = atom.type.create(
		{ ...atom.attrs, runFormat_bold: 'false' },
		undefined,
		atom.marks,
	);
	const slice = new Slice(Fragment.fromArray([marker('begin'), effective, marker('end')]), 0, 0);
	const copied = fieldClipboardSlice(slice);
	expect(inlineNodeRun(copied.content.child(1))).toMatchObject({
		text: '\n',
		bold: false,
		field: { instr: 'REF Target' },
	});
	const literal = fieldClipboardSlice(new Slice(Fragment.from(effective), 0, 0));
	expect(inlineNodeRun(literal.content.firstChild!)).toEqual({ text: '\n', bold: false });
});
it('strips field metadata from an incomplete complex field without changing slice openness', () => {
	const doc = schema.node('doc', null, schema.node('paragraph', null, [marker('begin'), result]));
	const slice = new Slice(doc.content, 1, 1);
	const copied = fieldClipboardSlice(slice);
	expect(copied.openStart).toBe(1);
	expect(copied.openEnd).toBe(1);
	expect(copied.content.firstChild!.childCount).toBe(1);
	const marks = copied.content.firstChild!.lastChild!.marks.map((mark) => mark.type.name);
	expect(marks).toEqual(['bold']);
	expect(doc.firstChild!.lastChild!.marks.some((mark) => mark.type.name === 'field')).toBe(true);
});

it('drops unmatched result separators, instruction runs and end markers from copied text', () => {
	const paragraph = schema.node('paragraph', null, [
		schema.node('fieldMarker', { kind: 'code', code: 'REF Secret' }),
		schema.node('fieldMarker', { kind: 'separate' }),
		result,
		marker('end'),
		schema.text('R'),
	]);
	const copied = fieldClipboardSlice(new Slice(Fragment.from(paragraph), 1, 1));
	expect(copied.content.firstChild!.textContent).toBe('ABR');
	expect(copied.content.firstChild!.childCount).toBe(2);
});

it('retains a complete inner field inside an incomplete outer field', () => {
	const doc = schema.node(
		'doc',
		null,
		schema.node('paragraph', null, [
			marker('begin'),
			marker('begin'),
			result,
			marker('end'),
			result,
		]),
	);
	const copied = fieldClipboardSlice(new Slice(doc.content, 1, 1));
	const paragraph = copied.content.firstChild!;
	expect(paragraph.childCount).toBe(4);
	expect(paragraph.child(0).attrs.kind).toBe('begin');
	expect(paragraph.child(1).marks.some((mark) => mark.type.name === 'field')).toBe(true);
	expect(paragraph.child(2).attrs.kind).toBe('end');
	expect(paragraph.child(3).marks.map((mark) => mark.type.name)).toEqual(['bold']);
});
it('removes structural markers from a complete-looking field with invalid marker ordering', () => {
	const doc = schema.node(
		'doc',
		null,
		schema.node('paragraph', null, [
			marker('begin'),
			schema.node('fieldMarker', { kind: 'separate' }),
			schema.node('fieldMarker', { kind: 'code', code: 'REF Target' }),
			result,
			marker('end'),
		]),
	);
	const copied = fieldClipboardSlice(new Slice(doc.content, 1, 1));
	expect(copied.content.firstChild!.childCount).toBe(1);
	expect(copied.content.firstChild!.firstChild!.marks.map((mark) => mark.type.name)).toEqual([
		'bold',
	]);
});
it('retains complete nested complex fields without retaining an unrelated result-only run', () => {
	const doc = schema.node(
		'doc',
		null,
		schema.node('paragraph', null, [
			marker('begin'),
			marker('begin'),
			result,
			marker('end'),
			marker('end'),
			result,
		]),
	);
	const copied = fieldClipboardSlice(new Slice(doc.content, 0, 0));
	expect(copied.content.firstChild!.child(2).marks.some((mark) => mark.type.name === 'field')).toBe(
		true,
	);
	expect(copied.content.firstChild!.lastChild!.marks.map((mark) => mark.type.name)).toEqual([
		'bold',
	]);
});

describe('pasted fields that reach outside the document', () => {
	const code = (text: string, ...marks: Mark[]) =>
		schema.node('fieldMarker', { kind: 'code', code: text }, undefined, marks);
	const separate = () => schema.node('fieldMarker', { kind: 'separate' });
	const shown = (instr: string, simple = false) =>
		schema.text('AB', [schema.mark('field', { instr, simple })]);
	const field = (instr: string, ...codes: Node[]) => [
		marker('begin'),
		...(codes.length ? codes : [code(instr)]),
		separate(),
		shown(instr),
		marker('end'),
	];
	const sliceOf = (...content: Node[]) =>
		new Slice(Fragment.from(schema.node('paragraph', null, content)), 1, 1);
	const paste = (...content: Node[]) => {
		const pasted = pastedFieldSlice(sliceOf(...content));
		expect([pasted.openStart, pasted.openEnd]).toEqual([1, 1]);
		return pasted.content.firstChild!;
	};
	const kinds = (paragraph: Node) => {
		const found: string[] = [];
		paragraph.forEach((node) => found.push(node.isText ? node.text! : String(node.attrs.kind)));
		return found;
	};
	const fieldMarks = (paragraph: Node) =>
		paragraph.children.filter((node) => node.marks.some((mark) => mark.type.name === 'field'));

	it.each([
		'DDEAUTO app file',
		' ddeauto app file ',
		'"INCLUDETEXT" "a"',
		'RD "a"',
		'PRINT "a"',
		'MACROBUTTON Run AB',
		'EMBED Package',
	])('keeps only the result of a complete field: %s', (instr) => {
		const paragraph = paste(schema.text('x'), ...field(instr), schema.text('y'));
		expect(paragraph.textContent).toBe('xABy');
		expect(kinds(paragraph)).toEqual(['xABy']);
	});

	it('keeps a refused field that was copied in the same editor, exactly as it was', () => {
		const own = new CopiedFields();
		const again = (...content: Node[]) =>
			pastedFieldSlice(sliceOf(...content), own).content.firstChild!;
		const picture = field('INCLUDEPICTURE "a.png"');
		expect(kinds(again(...picture))).toEqual(['AB']);
		own.remember(sliceOf(...picture, shown('USERNAME', true)));
		expect(again(...picture).eq(schema.node('paragraph', null, picture))).toBe(true);
		expect(fieldMarks(again(shown('USERNAME', true)))).toHaveLength(1);
		// Another instruction, and one that only begins alike, come from elsewhere.
		expect(kinds(again(...field('INCLUDEPICTURE "b.png"')))).toEqual(['AB']);
		expect(kinds(again(...field('INCLUDEPICTURE "a.png" \\d')))).toEqual(['AB']);
		// The markers and the text's own field must both be known.
		const mixed = [marker('begin'), code('PAGE'), separate(), shown('LINK "x"'), marker('end')];
		expect(fieldMarks(again(...mixed))).toEqual([]);
	});

	it('compares the fields nested in a copied instruction, and what they show', () => {
		const nested = (instr: string, text: string) => [
			marker('begin'),
			code('INCLUDEPICTURE '),
			marker('begin'),
			code(instr),
			separate(),
			schema.text(text),
			marker('end'),
			separate(),
			schema.text('P'),
			marker('end'),
		];
		const own = new CopiedFields();
		own.remember(sliceOf(...nested('MERGEFIELD Photo', 'a.png')));
		const begins = (...content: Node[]) =>
			kinds(pastedFieldSlice(sliceOf(...content), own).content.firstChild!).filter(
				(kind) => kind === 'begin',
			).length;
		expect(begins(...nested('MERGEFIELD Photo', 'a.png'))).toBe(2);
		expect(begins(...nested('QUOTE "elsewhere"', 'a.png'))).toBe(1);
		expect(begins(...nested('MERGEFIELD Photo', 'elsewhere'))).toBe(1);
	});

	it('keeps only the text of a simple field', () => {
		expect(fieldMarks(paste(shown('LINK app file', true)))).toEqual([]);
		expect(fieldMarks(paste(shown(' PAGE ', true)))).toHaveLength(1);
	});

	it.each([' PAGE ', '= 1 + 1', 'PRINTDATE', 'REF Target \\h'])(
		'keeps an ordinary field: %s',
		(instr) => {
			const source = schema.node('paragraph', null, field(instr));
			expect(paste(...field(instr)).eq(source)).toBe(true);
		},
	);

	it('reads a name written in several pieces', () => {
		const pieces = [code('DDE'), code('AUTO app file')];
		expect(kinds(paste(...field('PAGE', ...pieces)))).toEqual(['AB']);
	});

	it('refuses a name that depends on which tracked changes are accepted', () => {
		const deleted = schema.mark('deletion', { author: 'A', id: '1' });
		const pieces = [code('X', deleted), code('DDEAUTO app file')];
		expect(kinds(paste(...field('PAGE', ...pieces)))).toEqual(['AB']);
	});

	it('refuses a name that another field supplies, and a field holding one that is refused', () => {
		const supplied = [code('D'), ...field('REF Target'), code('EAUTO app file')];
		const outer = paste(...field('PAGE', ...supplied));
		expect(kinds(outer).filter((kind) => kind === 'begin')).toHaveLength(1);
		const held = [code('IF 1 = 1 '), ...field('INCLUDETEXT "a"')];
		expect(kinds(paste(...field('IF', ...held)))).toEqual(['ABAB']);
	});

	it('keeps an ordinary field around the result of one that is refused', () => {
		const paragraph = paste(
			marker('begin'),
			code('TOC'),
			separate(),
			...field('INCLUDETEXT "a"'),
			marker('end'),
		);
		expect(kinds(paragraph)).toEqual(['begin', 'code', 'separate', 'AB', 'end']);
	});

	it('drops a field that a run property or a marker carries', () => {
		const outside = { instr: 'DDEAUTO app file', simple: true };
		const text = schema.text('x', [schema.mark('runProperties', { props: { field: outside } })]);
		expect(inlineNodeRun(paste(text).firstChild!)?.field).toBeUndefined();
		const begin = schema.node('fieldMarker', {
			kind: 'begin',
			format: JSON.stringify({ field: outside }),
		});
		const paragraph = paste(begin, ...field('PAGE').slice(1));
		expect(paragraph.childCount).toBe(5);
		expect(inlineNodeRun(paragraph.firstChild!)?.field).toBeUndefined();
	});
});

describe('a simple field in copied text', () => {
	const shown = runToInlineNodes(
		{ text: '12', field: { instr: 'PAGEREF Here', simple: true } },
		schema,
	)[0]!;
	// "a" is at 1, the field at 2 to 4, "b" at 4.
	const doc = schema.node('doc', null, [
		schema.node('paragraph', null, [schema.text('a'), shown, schema.text('b')]),
	]);
	it.each([
		['is a field when text around it is copied too', 1, 5, 'PAGEREF Here'],
		['is a field with text on one side', 1, 4, 'PAGEREF Here'],
		['is text when a part of it is copied', 1, 3, undefined],
		['is text when only what it shows is copied', 2, 4, undefined],
	])('%s', (_name, from, to, instr) => {
		const state = EditorState.create({ doc, selection: TextSelection.create(doc, from, to) });
		const { content } = copiedFieldSlice(state.selection.content(), state);
		const instructions = content.firstChild!.children.map(
			(node) => inlineNodeRun(node)?.field?.instr,
		);
		expect(instructions.find(Boolean)).toBe(instr);
		expect(content.firstChild!.textContent).toBe(doc.textBetween(from, to));
	});
});
