import { expect, it } from 'vitest';
import { loadDocx } from '../index';
import { packProbe } from '../word-spacing-docs';
import { createFakeMeasurer, layoutDocumentModel } from '../layout/index';
import { pageMarks } from './pdf-page-marks';

// 4020 (Word 16): a right-to-left section (`w:bidi` in its w:sectPr) prints its line numbers in
// the RIGHT margin, each number starting the numbering distance right of the text column (x 572.5
// for a column ending at 559.3 with 259 twips); a left-to-right section keeps them on the left.
it('prints the line numbers of a right-to-left section in the right margin', async () => {
	const page =
		'<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1411" w:right="720" w:bottom="907" w:left="720" w:header="720" w:footer="619" w:gutter="0"/>';
	const numbers = '<w:lnNumType w:countBy="1" w:distance="259" w:restart="continuous"/>';
	for (const bidi of [true, false]) {
		const { model } = await loadDocx(
			await packProbe(
				'<w:p><w:r><w:t>line</w:t></w:r></w:p>',
				`<w:sectPr>${page}${numbers}<w:cols w:space="425"/>${bidi ? '<w:bidi/>' : ''}</w:sectPr>`,
				15,
				false,
			),
		);
		expect(model.sections?.[0]?.rightToLeft).toBe(bidi ? true : undefined);
		const { pages } = layoutDocumentModel(model, createFakeMeasurer());
		const [mark] = [...pageMarks(model, pages)[0]!.lineNumbers.values()];
		const columnRightPx = (11906 - 720) / 15;
		if (bidi) expect(mark!.leftPx).toBeCloseTo(columnRightPx + 259 / 15, 0);
		else {
			expect(mark!.leftPx).toBeUndefined();
			expect(mark!.rightPx).toBeCloseTo(720 / 15 - 259 / 15, 0);
		}
	}
});
