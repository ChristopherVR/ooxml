import { loadDocx } from '../../../docx/parse';
import {
	commentCell,
	commentDocx,
	commentText,
} from '../../../docx/test-support/comment-content-fixture';
import type { SecurityCase } from '../case';

const summary = async (comment: string) => {
	const { model } = await loadDocx(await commentDocx(comment));
	return {
		shown: Object.keys(model.commentContent ?? {}).length,
		kept: model.comments?.[0]?.text.includes('end'),
	};
};
const end = `<w:p>${commentText('end')}</w:p>`;

export const cases: readonly SecurityCase[] = [
	{
		name: 'a comment with more table cells than the pane shows keeps only its text',
		limits: { ms: 10_000, heapMb: 384 },
		run: () =>
			summary(`<w:tbl>${`<w:tr>${commentCell('x').repeat(50)}</w:tr>`.repeat(600)}</w:tbl>${end}`),
		expected: { shown: 0, kept: true },
	},
	{
		name: 'tables nested deep in a comment are not drawn',
		limits: { ms: 5_000, heapMb: 256 },
		run: () =>
			summary(
				`${'<w:tbl><w:tr><w:tc>'.repeat(40)}${end}${'<w:p/></w:tc></w:tr></w:tbl>'.repeat(40)}<w:p/>`,
			),
		expected: { shown: 0, kept: true },
	},
];
