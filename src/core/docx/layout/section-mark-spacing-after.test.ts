import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';

// M-76 (Word 16, mode 15): a section ends with an empty mark paragraph whose space after (24 pt)
// is larger than the paragraph before it (6 pt); the next section opens a new page with a title
// that has 24 pt before. Word collapses that space before with the MARK's space after and sets the
// title at the top margin (« Sommaire », p. 13); a 12 pt mark takes 12 pt off a 200 pt space before
// (« Avertissement », p. 7).
it('collapses the space before of a new section with its empty mark’s space after', async () => {
	const page =
		'<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1080" w:bottom="1440" w:left="1080" w:header="709" w:footer="794" w:gutter="0"/>';
	const sp = (before: number, after: number) =>
		`<w:spacing w:before="${before}" w:after="${after}" w:line="240" w:lineRule="auto"/>`;
	const body =
		`<w:p><w:pPr>${sp(0, 120)}</w:pPr><w:r><w:t>last text</w:t></w:r></w:p>` +
		`<w:p><w:pPr>${sp(0, 480)}<w:sectPr>${page}</w:sectPr></w:pPr></w:p>` +
		`<w:p><w:pPr>${sp(480, 0)}</w:pPr><w:r><w:t>title</w:t></w:r></w:p>`;
	const { model } = await loadDocx(
		await packProbe(body, `<w:sectPr><w:type w:val="oddPage"/>${page}</w:sectPr>`, 15, false),
	);
	const { pages } = layoutDocumentModel(model, {
		widthOf: (t) => t.length * 7,
		lineHeightOf: () => 18,
	});
	const title = pages.at(-1)!.columns[0]!.blocks[0]!;
	expect(title.yPx).toBeCloseTo(0);
});
