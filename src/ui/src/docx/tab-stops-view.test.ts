import { describe, expect, it, vi } from 'vitest';
import { EditorState } from 'prosemirror-state';
import { schema } from './schema';
import { hasTab } from './tab-stops-view';

const paragraph = (text: string) => schema.node('paragraph', null, [schema.text(text)]);

describe('hasTab', () => {
	it('finds tabs in a textblock and in its containers', () => {
		const doc = schema.node('doc', null, [paragraph('no tab'), paragraph('a\ttab')]);
		expect(hasTab(doc)).toBe(true);
		expect(hasTab(doc.child(0))).toBe(false);
		expect(hasTab(doc.child(1))).toBe(true);
	});

	it('reads the text of only the paragraphs an edit changed', () => {
		const state = EditorState.create({
			doc: schema.node('doc', null, [paragraph('first'), paragraph('second\t')]),
		});
		hasTab(state.doc.child(0));
		hasTab(state.doc.child(1));
		const edited = state.apply(state.tr.insertText('\t', 2)).doc;
		const untouched = vi.spyOn(edited.child(1), 'textContent', 'get');
		try {
			expect(hasTab(edited.child(0))).toBe(true);
			expect(hasTab(edited.child(1))).toBe(true);
			expect(untouched).not.toHaveBeenCalled();
		} finally {
			untouched.mockRestore();
		}
	});
});
