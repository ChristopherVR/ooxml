// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { undo, undoDepth } from 'prosemirror-history';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import { scopeLabel, storyLabel } from './search-panel-options';
import { boxes, fixture, para, text } from './__fixtures__/search-stories';

afterEach(() => document.body.replaceChildren());

describe('Find across stories', () => {
	it('walks the body, headers and footers, notes, comments, then text boxes, and wraps', () => {
		const { search, shown, view } = fixture();
		expect(search.search('zq').count).toBe(11);
		const kinds: string[] = [];
		for (let step = 0; step < 12; step++) {
			search.findNext();
			kinds.push(search.status.story?.kind ?? '');
		}
		expect(kinds).toEqual([
			'main',
			'header',
			'header',
			'footer',
			'footnote',
			'footnote',
			'endnote',
			'comment',
			'comment',
			'textBoxes',
			'textBoxes',
			'main',
		]);
		// The linked second section's header is the same part: it is searched once. The text box
		// inside the header opens the header too.
		expect(shown).toEqual(['header', 'header', 'footer', 'footnote', 'footnote', 'endnote']);
		search.findPrevious();
		expect(search.status).toMatchObject({ active: 11, story: { kind: 'textBoxes' } });
		view.destroy();
	});

	it('selects a text box match as the box, and the next Find moves on from it', () => {
		const { search, view } = fixture();
		search.search('zq');
		for (let step = 0; step < 10; step++) search.findNext();
		expect(view.state.selection).toBeInstanceOf(NodeSelection);
		expect(search.status).toMatchObject({ active: 10, story: { kind: 'textBoxes' } });
		search.refresh();
		expect(search.status.active).toBe(10);
		search.findNext();
		expect(search.status).toMatchObject({ active: 11, story: { kind: 'textBoxes' } });
		view.destroy();
	});

	it('shows a comment match in the Comments pane and moves on from it', () => {
		const { search, host, view } = fixture();
		search.search('zq');
		for (let step = 0; step < 8; step++) search.findNext();
		expect(host.showComment).toHaveBeenLastCalledWith('10', { start: 0, length: 2 });
		expect(search.status).toMatchObject({ active: 8, story: { kind: 'comment' } });
		search.refresh();
		expect(search.status.active).toBe(8);
		search.findNext();
		expect(host.showComment).toHaveBeenLastCalledWith('11', { start: 0, length: 2 });
		expect(search.status.active).toBe(9);
		view.destroy();
	});

	it('says where in a comment of several lines the match is, and withdraws the mark', () => {
		const { search, host, view } = fixture();
		const clearComment = vi.fn();
		host.clearComment = clearComment;
		search.search('line');
		search.findNext();
		// "zq mine", a line break, "second ", then the match.
		expect(host.showComment).toHaveBeenLastCalledWith('10', { start: 15, length: 4 });
		expect(clearComment).toHaveBeenCalledTimes(1);
		search.search('body');
		search.findNext();
		expect(clearComment).toHaveBeenCalledTimes(3);
		view.destroy();
	});

	it('never matches or replaces a note number mark', () => {
		const { search, model, view } = fixture();
		expect(search.search('1 zq').count).toBe(0);
		search.search('note one');
		expect(search.replaceAll('first')).toBe(1);
		const blocks = model().footnotes![0]!.blocks;
		expect(blocks[0]?.type === 'paragraph' && blocks[0].runs[0]?.noteMark).toBe('footnote');
		expect(text(blocks)).toBe('1 zq first');
		view.destroy();
	});

	it('replaces every story as one undo step, skipping what it cannot change', () => {
		const { search, model, view } = fixture();
		search.search('zq');
		// Not the locked text box, nor another reviewer's comment.
		expect(search.replaceAll('ok')).toBe(9);
		expect(view.state.doc.textContent).toBe('ok body ');
		expect(boxes(view)).toEqual([['ok box'], ['zq locked']]);
		const after = model();
		expect(text(after.footnotes![0]!.blocks)).toBe('1 ok note one');
		expect(text(after.footnotes![1]!.blocks)).toBe('1 ok note two');
		expect(text(after.endnotes![0]!.blocks)).toBe('1 ok end');
		expect(text(after.sections![0]!.headers!.default!.blocks)).toBe('ok header ok header box');
		expect(text(after.sections![0]!.footers!.first!.blocks)).toBe('ok footer');
		expect(after.comments?.map((comment) => comment.text)).toEqual([
			'ok mine\nsecond line',
			'zq theirs',
		]);
		expect(search.status.count).toBe(2);
		expect(undoDepth(view.state)).toBe(1);
		undo(view.state, view.dispatch);
		const before = model();
		expect(view.state.doc.textContent).toBe('zq body ');
		expect(boxes(view)).toEqual([['zq box'], ['zq locked']]);
		expect(text(before.footnotes![1]!.blocks)).toBe('1 zq note two');
		expect(text(before.sections![0]!.headers!.default!.blocks)).toBe('zq header zq header box');
		expect(before.comments?.[0]?.text).toBe('zq mine\nsecond line');
		view.destroy();
	});

	it('finds but does not replace locked stories or comments', () => {
		const { search, model, view } = fixture({ canEdit: false, comments: false });
		expect(search.search('zq').count).toBe(11);
		expect(search.replaceAll('ok')).toBe(2);
		expect(text(model().endnotes![0]!.blocks)).toBe('1 zq end');
		expect(model().comments?.[0]?.text).toBe('zq mine\nsecond line');
		view.destroy();
	});

	it('replaces in an open story editor and resumes Find from its caret', () => {
		const { search, openStory, view, model } = fixture();
		const editor = openStory('endnote:3', [para('e1', ' zq end')]);
		editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 2, 4)));
		search.search('zq');
		expect(search.status).toMatchObject({ active: 7, story: { kind: 'endnote' } });
		expect(search.replaceOne('ok')).toBe(true);
		expect(editor.state.doc.textContent).toBe(' ok end');
		expect(text(model().endnotes![0]!.blocks)).toBe('1 zq end');
		expect(search.status).toMatchObject({ count: 10, active: 0 });
		search.findNext();
		expect(search.status).toMatchObject({ active: 7, story: { kind: 'comment' } });
		editor.destroy();
		view.destroy();
	});

	it('limits Find and Replace All to the Find In choice', () => {
		const { search, model, view } = fixture();
		expect(search.scopes()).toEqual([
			'main',
			'headersFooters',
			'comments',
			'footnotes',
			'endnotes',
			'textBoxes',
		]);
		search.search('zq');
		expect(search.setScope('headersFooters')).toMatchObject({ count: 3, scope: 'headersFooters' });
		search.findNext();
		expect(search.status).toMatchObject({ active: 1, story: { kind: 'header' } });
		expect(search.setScope('comments').count).toBe(2);
		expect(search.setScope('textBoxes').count).toBe(2);
		expect(search.replaceAll('ok')).toBe(1);
		expect(view.state.doc.textContent).toBe('zq body ');
		expect(text(model().sections![0]!.headers!.default!.blocks)).toBe('zq header zq header box');
		expect(search.setScope('all').count).toBe(10);
		view.destroy();
	});

	it('lists every result with its story and context', () => {
		const { search, view } = fixture();
		search.search('zq');
		const results = search.results();
		expect(results).toHaveLength(11);
		expect(results[0]).toMatchObject({
			index: 0,
			story: { kind: 'main' },
			before: '',
			text: 'zq',
			after: ' body ',
			textBox: false,
		});
		expect(results[2]).toMatchObject({
			story: { kind: 'header', slot: 'default', sectionIndex: 0 },
			text: 'zq',
			after: ' header box',
			textBox: true,
		});
		expect(results[7]).toMatchObject({ story: { kind: 'comment' }, after: ' mine' });
		search.selectResult(6);
		expect(search.status).toMatchObject({ active: 7, story: { kind: 'endnote' } });
		view.destroy();
	});

	it('names the story and the Find In choices the way Word does, in every locale', () => {
		expect(storyLabel('en', { kind: 'main' })).toBe('Main Document');
		expect(storyLabel('en', { kind: 'comment' })).toBe('Comments');
		expect(storyLabel('en', { kind: 'header', slot: 'default', sectionIndex: 0 })).toBe(
			'Header -Section 1-',
		);
		expect(storyLabel('de', { kind: 'footer', slot: 'first', sectionIndex: 1 })).toBe(
			'Fußzeile der ersten Seite -Abschnitt 2-',
		);
		expect(storyLabel('fr', { kind: 'textBoxes' })).toBe('Zones de texte');
		expect(storyLabel('en', undefined)).toBe('');
		expect(scopeLabel('en', 'headersFooters')).toBe('Headers and Footers');
		expect(scopeLabel('en', 'all')).toBe('Entire document');
		expect(scopeLabel('de', 'headersFooters')).toBe('Kopf- und Fußzeilen');
	});
});
