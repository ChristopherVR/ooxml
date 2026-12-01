// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import { createDocument } from 'ooxml-core/docx';
import { layoutDocumentModel } from 'ooxml-core/docx/layout';
import { EditorState, TextSelection } from 'prosemirror-state';
import { docToModel, modelToDoc } from './model-adapter';
import { insertPageBreak } from './page-break-command';

// Insert > Blank page is two page breaks, and each is its own edit. The editor
// converts its document to the model incrementally (`docToModel` with the previous document); the
// second break must reach the model, or Print Layout shows one blank page too few.
const measurer = { widthOf: (text: string) => text.length * 7, lineHeightOf: () => 20 };

describe('two page breaks in a row', () => {
	it('lay text, two page breaks and a second paragraph out as 3 pages', () => {
		const start = createDocument();
		start.blocks = [
			{ type: 'paragraph', id: 'p1', runs: [{ text: 'Scope of the test.' }] },
			{ type: 'paragraph', id: 'p2', runs: [{ text: 'Procedure steps.' }] },
		];
		const doc = modelToDoc(start);
		let state = EditorState.create({ doc, selection: TextSelection.create(doc, 19) });
		let model = docToModel(state.doc, start, undefined);
		const pages: number[] = [layoutDocumentModel(model, measurer).pages.length];
		for (let insert = 0; insert < 2; insert++) {
			const before = state.doc;
			insertPageBreak(state, (transaction) => (state = state.apply(transaction)));
			model = docToModel(state.doc, model, before);
			pages.push(layoutDocumentModel(model, measurer).pages.length);
		}
		expect(pages).toEqual([1, 2, 3]);
		expect(model.blocks[0]).toMatchObject({
			runs: [{ text: 'Scope of the test.' }, { break: 'page' }, { break: 'page' }],
		});
	});
});
