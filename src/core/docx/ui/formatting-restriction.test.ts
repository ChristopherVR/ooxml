import { describe, expect, it } from 'vitest';
import { Fragment, Schema, Slice } from 'prosemirror-model';
import { EditorState, TextSelection, type Transaction } from 'prosemirror-state';
import { history, undo } from 'prosemirror-history';
import { readStyleMetadata } from '../style-metadata';
import { parseXml, type XmlElement } from '../xml';
import type { DocumentProtection } from '../model';
import { editRestrictionPlugin } from './edit-restriction';
import { formattingRestricted, isStyleLocked } from '../style-locks';
import { stripPastedFormatting } from './formatting-restriction';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+', attrs: { trackChanges: { default: false } } },
		paragraph: {
			content: 'text*',
			attrs: {
				id: { default: '' },
				style: { default: '' },
				align: { default: null },
				numId: { default: null },
				permissions: { default: null },
			},
			toDOM: () => ['p', 0],
		},
		text: {},
	},
	marks: {
		bold: {},
		characterStyle: { attrs: { id: { default: null } } },
		comment: { attrs: { ids: { default: [] } } },
	},
});
const LOCKED = new Set(['Title', 'Strong']);
const locked = (id: string) => LOCKED.has(id);

let protection: DocumentProtection | undefined = { edit: 'none', enforced: true, formatting: true };
const bold = schema.marks.bold!.create();
const para = (text: string, attrs: Record<string, unknown> = {}, marks = [] as never[]) =>
	schema.node('paragraph', { id: 'p', ...attrs }, text ? schema.text(text, marks) : []);

function start(...paragraphs: ReturnType<typeof para>[]) {
	return EditorState.create({
		doc: schema.node('doc', null, paragraphs),
		schema,
		plugins: [
			history(),
			editRestrictionPlugin(
				() => protection,
				() => 'Ann',
				() => ({ locked }),
			),
		],
	});
}
const apply = (state: EditorState, build: (tr: Transaction) => Transaction) =>
	state.applyTransaction(build(state.tr));
const accepted = (state: EditorState, build: (tr: Transaction) => Transaction) =>
	apply(state, build).transactions.length > 0;
const reset = () => (protection = { edit: 'none', enforced: true, formatting: true });

describe('formatting protection', () => {
	it('is enforced only with formatting and enforcement on', () => {
		expect(formattingRestricted({ edit: 'none', enforced: true, formatting: true })).toBe(true);
		expect(formattingRestricted({ edit: 'none', enforced: false, formatting: true })).toBe(false);
		expect(formattingRestricted({ edit: 'readOnly', enforced: true })).toBe(false);
	});

	it('refuses direct character formatting and the stored mark of a shortcut', () => {
		reset();
		const state = start(para('hello'));
		expect(accepted(state, (tr) => tr.addMark(1, 4, bold))).toBe(false);
		const caret = state.apply(state.tr.setSelection(TextSelection.create(state.doc, 3)));
		expect(accepted(caret, (tr) => tr.addStoredMark(bold))).toBe(false);
		const marked = start(para('hello', {}, [bold] as never[]));
		expect(accepted(marked, (tr) => tr.removeMark(1, 4, bold))).toBe(false);
	});

	it('refuses direct paragraph formatting and list changes, keeps bookkeeping', () => {
		reset();
		const state = start(para('hello'));
		expect(accepted(state, (tr) => tr.setNodeAttribute(0, 'align', 'center'))).toBe(false);
		expect(accepted(state, (tr) => tr.setNodeAttribute(0, 'numId', 3))).toBe(false);
		expect(accepted(state, (tr) => tr.setNodeMarkup(0, null, { id: 'p', align: 'right' }))).toBe(
			false,
		);
		expect(accepted(state, (tr) => tr.setNodeAttribute(0, 'id', 'q'))).toBe(true);
	});

	it('applies only styles that are not locked', () => {
		reset();
		const state = start(para('hello'));
		expect(accepted(state, (tr) => tr.setNodeAttribute(0, 'style', 'Heading1'))).toBe(true);
		expect(accepted(state, (tr) => tr.setNodeAttribute(0, 'style', 'Title'))).toBe(false);
		const style = (id: string) => schema.marks.characterStyle!.create({ id });
		expect(accepted(state, (tr) => tr.addMark(1, 4, style('Emphasis')))).toBe(true);
		expect(accepted(state, (tr) => tr.addMark(1, 4, style('Strong')))).toBe(false);
	});

	it('lets typing, Enter, deleting and pasting inherit the formatting around them', () => {
		reset();
		const state = start(
			para('hello', { align: 'center', numId: 2, style: 'Title' }, [bold] as never[]),
		);
		expect(accepted(state, (tr) => tr.insert(3, schema.text('X', [bold])))).toBe(true);
		expect(accepted(state, (tr) => tr.insertText('Y', 3))).toBe(true);
		expect(accepted(state, (tr) => tr.split(3))).toBe(true);
		expect(accepted(state, (tr) => tr.delete(1, 3))).toBe(true);
		// An unformatted paste into bold text, and a paste that brings formatting.
		expect(accepted(state, (tr) => tr.insert(3, schema.text('plain')))).toBe(true);
		expect(
			accepted(state, (tr) => tr.insert(3, schema.text('c', [schema.marks.comment!.create()]))),
		).toBe(true);
		const plain = start(para('hello'));
		expect(accepted(plain, (tr) => tr.insert(3, schema.text('B', [bold])))).toBe(false);
		const formatted = para('new', { align: 'right' });
		expect(accepted(plain, (tr) => tr.insert(7, formatted))).toBe(false);
	});

	it('typing after a refused bold shortcut stays unformatted', () => {
		reset();
		const state = start(para('hello'));
		const caret = state.apply(state.tr.setSelection(TextSelection.create(state.doc, 6)));
		const toggled = caret.applyTransaction(caret.tr.addStoredMark(bold)).state;
		expect(toggled.storedMarks).toBeNull();
	});

	it('strips formatting from pasted content but keeps allowed styles', () => {
		const slice = new Slice(
			Fragment.from(
				para('x', { align: 'center', style: 'Title', numId: 4, id: 'k' }, [bold] as never[]),
			),
			0,
			0,
		);
		const state = start(para('hello'));
		const out = stripPastedFormatting(slice, locked, state).content.firstChild!;
		expect(out.attrs).toMatchObject({ align: null, style: '', numId: null, id: 'k' });
		expect(out.firstChild!.marks).toHaveLength(0);
		const kept = stripPastedFormatting(
			new Slice(Fragment.from(para('x', { style: 'Heading1' })), 0, 0),
			locked,
			state,
		);
		expect(kept.content.firstChild!.attrs.style).toBe('Heading1');
	});

	it('lets undo restore what an earlier edit changed', () => {
		reset();
		protection = undefined;
		let state = start(para('hello', {}, [bold] as never[]));
		state = state.apply(state.tr.delete(1, 6));
		reset();
		let restored = false;
		undo(state, (tr) => {
			restored = accepted(state, () => tr);
		});
		expect(restored).toBe(true);
	});

	it('does not judge a peer update, and stops judging once protection is off', () => {
		reset();
		const state = start(para('hello'));
		expect(
			accepted(state, (tr) => tr.addMark(1, 4, bold).setMeta('y-sync$', { isChangeOrigin: true })),
		).toBe(true);
		protection = { edit: 'none', enforced: false, formatting: true };
		expect(accepted(state, (tr) => tr.addMark(1, 4, bold))).toBe(true);
		protection = undefined;
		expect(accepted(state, (tr) => tr.setNodeAttribute(0, 'align', 'center'))).toBe(true);
	});

	it('is left to hosts that give the plugin no model, whose edit protection stays', () => {
		const edit = (type: 'none' | 'readOnly') => {
			const plugin = editRestrictionPlugin(
				() => ({ edit: type, enforced: true, formatting: true }),
				() => 'Ann',
			);
			const doc = schema.node('doc', null, [para('hello')]);
			return EditorState.create({ doc, schema, plugins: [plugin] });
		};
		expect(accepted(edit('none'), (tr) => tr.addMark(1, 4, bold))).toBe(true);
		expect(accepted(edit('readOnly'), (tr) => tr.insertText('X', 2))).toBe(false);
	});

	it('also holds while an editable range allows editing', () => {
		protection = { edit: 'readOnly', enforced: true, formatting: true };
		const state = start(
			para('hello', { permissions: [{ id: '1', group: 'everyone', from: 0, to: 5 }] }),
		);
		expect(accepted(state, (tr) => tr.insertText('Z', 2))).toBe(true);
		expect(accepted(state, (tr) => tr.addMark(1, 4, bold))).toBe(false);
		reset();
	});

	it('reads and answers locked styles, explicit and latent', () => {
		const style = parseXml(
			'<w:style xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:styleId="Fancy"><w:name w:val="Fancy"/><w:locked/></w:style>',
		).documentElement as XmlElement;
		expect(readStyleMetadata(style, 'Fancy').locked).toBe(true);
		const source = {
			paragraphStyles: {
				styles: { Fancy: { locked: true }, Plain: {} },
				docDefaults: {},
				warnings: [],
			},
		};
		expect(isStyleLocked(source as never, 'Fancy')).toBe(true);
		expect(isStyleLocked(source as never, 'Plain')).toBe(false);
		const latent = { defaults: {}, exceptions: [{ name: 'heading 2', locked: true }] };
		expect(isStyleLocked({ latentStyles: latent }, 'Heading2')).toBe(true);
		expect(isStyleLocked({ latentStyles: latent }, 'Heading1')).toBe(false);
		expect(
			isStyleLocked({ latentStyles: { defaults: { locked: true }, exceptions: [] } }, 'Heading1'),
		).toBe(true);
	});
});
