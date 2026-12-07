import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { loadDocx, numberNotesInOrder } from '../index';
import { adaptDocumentModel } from './adapter';
import type { LayoutParagraph } from './input';
import { layoutDocumentModel } from './layout';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = { widthOf: (text: string) => text.length * 5, lineHeightOf: () => 18 };

async function example(inCell: boolean) {
	const custom =
		'<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="2" w:customMarkFollows="on"/><w:t>*</w:t></w:r></w:p>';
	const normal = '<w:p><w:r><w:t>Next</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r></w:p>';
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}"><w:body>${inCell ? `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc>${custom}</w:tc></w:tr></w:tbl>` : custom}${normal}</w:body></w:document>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes xmlns:w="${w}"><w:footnote w:id="2"><w:p><w:r><w:t>* Custom mark note.</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Automatic note.</w:t></w:r></w:p></w:footnote></w:footnotes>`,
	);
	return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
}

describe('custom-mark notes through DOCX import, layout and save', () => {
	it.each([false, true])(
		'lays out and rewrites the custom footnote (table cell: %s)',
		async (inCell) => {
			const loaded = await example(inCell);
			const first = loaded.model.blocks[0]!;
			const paragraph = first.type === 'table' ? first.rows[0]![0]!.paragraphs[0]! : first;
			const run = paragraph.runs[1]!;
			expect(run).toMatchObject({
				text: '',
				noteReference: { kind: 'footnote', id: '2', customMark: '*' },
			});
			expect([...numberNotesInOrder(loaded.model.blocks, 'footnote')]).toEqual([['3', 1]]);

			const layout = layoutDocumentModel(loaded.model, measurer);
			expect(layout.pages[0]!.footnotes?.map((note) => note.id)).toEqual(['2', '3']);
			const text = layout.pages[0]!.footnotes!.map((note) =>
				note.paragraphs
					.flatMap((p) => p.lines.flatMap((line) => line.fragments.map((f) => f.text)))
					.join(''),
			);
			expect(text).toEqual(['* Custom mark note.', '1 Automatic note.']);

			const [adapted, numbered] = adaptDocumentModel(loaded.model).sections[0]!.blocks;
			if (!inCell && adapted?.kind === 'paragraph') {
				expect(adapted.runs[1]!.text).toBe('*');
				expect(adapted.runs[1]!.script).toBeUndefined();
			}
			expect((numbered as LayoutParagraph).runs[1]).toMatchObject({ text: '1', script: 'super' });

			run.noteReference!.customMark = '†';
			const saved = await loaded.save(loaded.model);
			const archive = await JSZip.loadAsync(saved);
			const xml = await archive.file('word/document.xml')!.async('string');
			expect(xml).toMatch(/<w:footnoteReference[^>]+w:customMarkFollows="1"[^>]*\/><w:t>†<\/w:t>/u);
			const reopened = await loadDocx(saved);
			expect(
				layoutDocumentModel(reopened.model, measurer).pages[0]!.footnotes?.map((note) => note.id),
			).toEqual(['2', '3']);
		},
	);
});
