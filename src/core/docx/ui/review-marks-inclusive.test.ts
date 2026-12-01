// Typing at the edge of a tracked insertion or deletion belongs to the person
// typing, not to the revision's author.
import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { reviewMarks } from './review-schema';
import { collectRevisionRanges } from './review-commands';
import { trackChangesPlugin } from './track-changes-mode';

const schema = new Schema({
	nodes: { doc: { content: 'paragraph+' }, paragraph: { content: 'text*' }, text: {} },
	marks: { insertion: reviewMarks.insertion, deletion: reviewMarks.deletion },
});
const GRACE = { author: 'Grace', date: '2026-11-12T10:00:00Z', id: 'grace-1' };

/** `Hi` carries the review mark `kind` (Grace's revision), followed by plain ` there`. */
function room(
	kind: 'insertion' | 'deletion',
	tracking: boolean,
	order: 'markedFirst' | 'markedLast',
) {
	const mark = schema.marks[kind]!.create(GRACE);
	const children =
		order === 'markedFirst'
			? [schema.text('Hi', [mark]), schema.text(' there')]
			: [schema.text('Say '), schema.text('Hi', [mark])];
	return EditorState.create({
		doc: schema.node('doc', null, schema.node('paragraph', null, children)),
		plugins: [
			trackChangesPlugin(
				() => 'Ada',
				() => tracking,
			),
		],
	});
}
const marksAt = (state: EditorState, pos: number) =>
	state.doc.nodeAt(pos)!.marks.map((mark) => `${mark.type.name}:${mark.attrs.author}`);

describe('review marks are not inclusive', () => {
	it('declares both review marks non-inclusive', () => {
		expect(reviewMarks.insertion.inclusive).toBe(false);
		expect(reviewMarks.deletion.inclusive).toBe(false);
	});

	it.each(['insertion', 'deletion'] as const)(
		'text typed after a %s with track changes off is untracked',
		(kind) => {
			let editor = room(kind, false, 'markedLast');
			editor = editor.apply(editor.tr.insertText('!', 7));
			expect(editor.doc.textContent).toBe('Say Hi!');
			expect(marksAt(editor, 7)).toEqual([]);
			expect(collectRevisionRanges(editor.doc)).toHaveLength(1);
			expect(collectRevisionRanges(editor.doc)[0]).toMatchObject({ author: GRACE.author });
		},
	);

	it.each(['insertion', 'deletion'] as const)(
		'text typed before a %s with track changes off is untracked',
		(kind) => {
			let editor = room(kind, false, 'markedFirst');
			editor = editor.apply(editor.tr.insertText('>', 1));
			expect(editor.doc.textContent).toBe('>Hi there');
			expect(marksAt(editor, 1)).toEqual([]);
		},
	);

	it('text typed inside an insertion with track changes off stays in it', () => {
		let editor = room('insertion', false, 'markedFirst');
		editor = editor.apply(editor.tr.insertText('-', 2));
		expect(editor.doc.textContent).toBe('H-i there');
		expect(marksAt(editor, 2)).toEqual([`insertion:${GRACE.author}`]);
		expect(collectRevisionRanges(editor.doc)).toHaveLength(1);
	});

	it('text typed after an insertion with track changes on is the typist’s own revision', () => {
		let editor = room('insertion', true, 'markedLast');
		editor = editor.apply(editor.tr.insertText('!', 7));
		expect(marksAt(editor, 7)).toEqual(['insertion:Ada']);
		const ranges = collectRevisionRanges(editor.doc);
		expect(ranges.map(({ kind, author }) => ({ kind, author }))).toEqual([
			{ kind: 'insert', author: GRACE.author },
			{ kind: 'insert', author: 'Ada' },
		]);
		expect(new Set(ranges.map((range) => range.id)).size).toBe(2);
	});

	it('the same author typing after their own insertion with track changes on keeps one mark', () => {
		const mark = schema.marks.insertion!.create({ ...GRACE, author: 'Ada' });
		let editor = EditorState.create({
			doc: schema.node(
				'doc',
				null,
				schema.node('paragraph', null, [schema.text('Say '), schema.text('Hi', [mark])]),
			),
			plugins: [
				trackChangesPlugin(
					() => 'Ada',
					() => true,
				),
			],
		});
		editor = editor.apply(editor.tr.insertText('!', 7));
		expect(marksAt(editor, 7)).toEqual(['insertion:Ada']);
		expect(collectRevisionRanges(editor.doc).every((range) => range.author === 'Ada')).toBe(true);
	});
});
