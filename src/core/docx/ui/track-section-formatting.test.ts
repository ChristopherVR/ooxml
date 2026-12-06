import { describe, expect, it } from 'vitest';
import { Schema } from 'prosemirror-model';
import { strFromU8, unzipSync } from 'fflate';
import { EditorState, type Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { history } from 'prosemirror-history';
import { twips } from '../../units/units';
import { createDocument, loadDocx, listRevisions, saveDocx } from '../index';
import type { SectionProperties } from '../model';
import { sectionLayoutJson, sectionsFromLayout, sectionsOf } from '../section-layout';
import { trackChangesPlugin } from './track-changes-mode';
import { acceptAllChanges, collectRevisionRanges, rejectAllChanges } from './review-commands';

const schema = new Schema({
	nodes: {
		doc: {
			content: 'paragraph+',
			attrs: {
				trackFormatting: { default: true },
				sections: { default: null },
				marginTop: { default: 96 },
			},
		},
		paragraph: { content: 'text*', attrs: { id: { default: '' } } },
		text: {},
	},
});

const original = (): SectionProperties[] => sectionsOf(createDocument());

function view(sections = original()) {
	const doc = schema.node('doc', { sections: sectionLayoutJson(sections) }, [
		schema.node('paragraph', { id: 'p1' }, [schema.text('Body')]),
	]);
	const state = EditorState.create({
		doc,
		plugins: [
			history(),
			trackChangesPlugin(
				() => 'Ada',
				() => true,
			),
		],
	});
	const host = {
		state,
		editable: true,
		dispatch(tr: Transaction) {
			this.state = this.state.apply(tr);
		},
		focus() {},
	};
	return host as unknown as EditorView;
}
const sections = (editor: EditorView) =>
	JSON.parse(editor.state.doc.attrs.sections as string) as SectionProperties[];
function setTopMargin(editor: EditorView, value: number) {
	const next = sections(editor).map((section) => ({ ...section, marginTopTwips: twips(value) }));
	editor.dispatch(
		editor.state.tr
			.setDocAttribute('marginTop', value / 15)
			.setDocAttribute('sections', JSON.stringify(next)),
	);
}

describe('tracked section property changes in the editor', () => {
	it('records the first prior value once across successive page setup changes', () => {
		const editor = view();
		setTopMargin(editor, 2000);
		setTopMargin(editor, 2880);
		const revision = sections(editor)[0]?.formatRevision;
		expect(revision).toMatchObject({ kind: 'sectionChange', author: 'Ada' });
		expect(revision?.previousProperties).toEqual({ marginTopTwips: 1440 });
		expect(collectRevisionRanges(editor.state.doc).map((range) => range.kind)).toEqual([
			'sectionChange',
		]);
	});

	it('drops the revision once the property is back to its prior value', () => {
		const editor = view();
		setTopMargin(editor, 2000);
		setTopMargin(editor, 1440);
		expect(sections(editor)[0]?.formatRevision).toBeUndefined();
	});

	it('rejects to the prior margins and restores the page geometry', () => {
		const editor = view();
		setTopMargin(editor, 2880);
		expect(rejectAllChanges(editor)).toBe(true);
		expect(sections(editor)[0]).toMatchObject({ marginTopTwips: 1440 });
		expect(sections(editor)[0]?.formatRevision).toBeUndefined();
		expect(editor.state.doc.attrs.marginTop).toBe(96);
	});

	it('accepts by keeping the new margins', () => {
		const editor = view();
		setTopMargin(editor, 2880);
		expect(acceptAllChanges(editor)).toBe(true);
		expect(sections(editor)[0]).toMatchObject({ marginTopTwips: 2880 });
		expect(sections(editor)[0]?.formatRevision).toBeUndefined();
	});

	it('saves the recorded change as w:sectPrChange that Word can reject', async () => {
		const editor = view();
		setTopMargin(editor, 2880);
		const base = createDocument();
		const model = {
			...base,
			sections: sectionsFromLayout(
				editor.state.doc.attrs.sections as string,
				base.sections,
				base.blocks,
			),
		};
		const bytes = await saveDocx(model);
		const xml = strFromU8(unzipSync(bytes)['word/document.xml']!);
		expect(xml).toMatch(
			/<w:sectPrChange [^>]*w:author="Ada"[^>]*>\s*<w:sectPr>\s*<w:pgMar [^>]*w:top="1440"/,
		);
		const reloaded = (await loadDocx(bytes)).model;
		expect(listRevisions(reloaded).map((entry) => entry.kind)).toEqual(['sectionChange']);
	});
});
