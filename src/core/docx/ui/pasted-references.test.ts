import { Fragment, Schema, Slice, type Node } from 'prosemirror-model';
import { describe, expect, it } from 'vitest';
import { noteReferenceNodeSpec } from './break-note-schema';
import { withoutReferences, withReferences, type PastedReferences } from './pasted-references';
import { inlineNodeRun } from './run-adapter';
import { markSpecs } from './schema-marks';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: {
			content: 'inline*',
			attrs: { style: { default: '' }, numId: { default: null }, ilvl: { default: null } },
		},
		text: { group: 'inline' },
		noteReference: noteReferenceNodeSpec,
	},
	marks: markSpecs,
});
const reference = (attrs: object) => schema.node('noteReference', { kind: 'footnote', ...attrs });
const slice = (attrs: object | null, ...content: Node[]) =>
	new Slice(Fragment.from(schema.node('paragraph', attrs, content)), 1, 1);
const runsOf = (pasted: Slice) => pasted.content.firstChild!.children.map(inlineNodeRun);
const comment = (...ids: string[]) => schema.mark('comment', { ids });
const inserted = (id: string) => schema.mark('insertion', { id, author: 'A' });

describe('withoutReferences', () => {
	it('makes a note reference that nobody here knows its number, or its own mark', () => {
		const pasted = withoutReferences(
			slice(null, reference({ id: '1', number: 3 }), reference({ id: '2', customMark: '*' })),
			{},
			() => false,
		);
		expect(runsOf(pasted)).toEqual([{ text: '3*', verticalAlign: 'superscript' }]);
	});

	it('keeps the references that are known, and the styles that the document has', () => {
		const catalogs = {
			paragraphStyles: {
				docDefaults: {},
				warnings: [],
				styles: { Own: { id: 'Own', formatting: {} } },
			},
		};
		const own = slice({ style: 'Own' }, reference({ id: '7' }), schema.text('a', [comment('0')]));
		const { firstChild } = withoutReferences(
			own,
			catalogs,
			({ attrs }) => attrs.id === '7',
		).content;
		expect(firstChild!.attrs.style).toBe('Own');
		expect(firstChild!.child(0).attrs.id).toBe('7');
		expect(firstChild!.child(1).marks).toEqual([]);
		for (const style of ['Other', 'constructor', '__proto__'])
			expect(
				withoutReferences(slice({ style }), catalogs, () => false).content.firstChild!.attrs.style,
			).toBe('');
	});

	it('gives the tracked changes other ids, one for each', () => {
		const text = [
			schema.text('a', [inserted('1')]),
			schema.text('b', [inserted('1'), schema.mark('bold')]),
			schema.text('c', [inserted('2')]),
		];
		const pasted = withoutReferences(
			slice(null, ...text),
			{},
			() => false,
			(id) => `new ${id}`,
		);
		expect(
			pasted.content.firstChild!.children.map(
				({ marks }) => marks.find(({ type }) => type.name === 'insertion')!.attrs.id,
			),
		).toEqual(['new 1', 'new 1', 'new 2']);
	});
});

it('strikes the text that an unknown source says is deleted', () => {
	const deletion = schema.mark('deletion', { id: '1', author: 'Mallory' });
	const text = [
		schema.text('a', [deletion]),
		schema.text('b', [schema.mark('strike'), deletion]),
		schema.text('c', [inserted('2')]),
	];
	expect(runsOf(withoutReferences(slice(null, ...text), {}, () => false))).toMatchObject([
		{ text: 'ab', strike: true },
		{ text: 'c' },
	]);
	const kept = withReferences(slice(null, ...text), { note: () => undefined, comment: () => '' });
	expect(kept.content.firstChild!.child(0).marks[0]!.eq(deletion)).toBe(true);
});

describe('withReferences', () => {
	const references = (extra: Partial<PastedReferences> = {}): PastedReferences => ({
		note: () => undefined,
		comment: (id) => (id === '1' ? 'c1' : undefined),
		...extra,
	});

	it('names the comments, styles and lists of the document, and nothing where it has none', () => {
		const text = slice(
			{ style: 'A', numId: 4, ilvl: 1 },
			schema.text('x', [comment('0', '1'), schema.mark('characterStyle', { id: 'B' })]),
			schema.text('y', [comment('0')]),
		);
		const mapped = withReferences(
			text,
			references({ style: (kind, id) => `${kind} ${id}`, list: () => 9 }),
		).content.firstChild!;
		expect(mapped.attrs).toMatchObject({ style: 'paragraph A', numId: 9, ilvl: 1 });
		expect(inlineNodeRun(mapped.child(0))).toMatchObject({
			commentIds: ['c1'],
			style: 'character B',
		});
		expect(mapped.child(1).marks).toEqual([]);
		const none = withReferences(text, references({ style: () => undefined, list: () => undefined }))
			.content.firstChild!;
		expect(none.attrs).toMatchObject({ style: '', numId: null, ilvl: null });
	});

	it('leaves a note reference out where there are no notes, and keeps the text', () => {
		const text = slice(null, schema.text('a'), reference({ id: '1' }), schema.text('b'));
		expect(withReferences(text, references()).content.firstChild!.textContent).toBe('ab');
		expect(withReferences(text, references()).content.firstChild!.childCount).toBe(1);
	});
});
