import JSZip from 'jszip';
import { withImportedContent } from '../../../docx/imported-content';
import { loadDocx } from '../../../docx/parse';
import {
	altChunkDocx,
	chunkElement,
	docxPart,
	htmlPart,
} from '../../../docx/test-support/alt-chunk-fixture';
import { bodyText, p } from '../../../docx/test-support/compare-docs';
import type { SecurityCase } from '../case';

const summary = async (bytes: Uint8Array) => {
	const { model } = await loadDocx(bytes);
	return {
		own: bodyText(model),
		shown: bodyText(withImportedContent(model)),
		notices: model.warnings.filter((warning) => warning.includes('altChunk')).length,
	};
};

export const cases: readonly SecurityCase[] = [
	{
		name: 'imported HTML gives text only: no script, no active link and no request',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const { model } = await loadDocx(
				await altChunkDocx(chunkElement(1) + p('end'), [
					htmlPart(
						'<p onclick="x()"><a href="javascript:">link</a><img src="https://tracker.test/p.png"></p><script>x()</script><iframe src="https://tracker.test/"></iframe>',
					),
				]),
			);
			const blocks = model.importedContent?.[0]?.blocks;
			return blocks?.flatMap((block) =>
				block.type === 'paragraph'
					? block.runs.map(({ text, link }) => ({ text, link: link ?? null }))
					: [],
			);
		},
		expected: [{ text: 'link', link: null }],
	},
	{
		// Each level names the level below it eight times: 8^6 documents without a shared budget.
		name: 'imported documents nested in each other share one budget',
		limits: { ms: 10_000, heapMb: 384 },
		async run() {
			let inner = await altChunkDocx(p('x'), []);
			for (let level = 0; level < 6; level++)
				inner = await altChunkDocx(chunkElement(1).repeat(8) + p('x'), [docxPart(inner)]);
			const { shown, own } = await summary(inner);
			return { own, bounded: shown.length <= 65 };
		},
		expected: { own: ['x'], bounded: true },
	},
	{
		name: 'an imported package that inflates past the budget is refused before it is read',
		limits: { ms: 10_000, heapMb: 384 },
		async run() {
			const zip = await JSZip.loadAsync(await altChunkDocx(p('x'), []));
			zip.file('word/filler.bin', new Uint8Array(70 * 1024 * 1024));
			const bomb = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
			return summary(await altChunkDocx(chunkElement(1) + p('end'), [docxPart(bomb)]));
		},
		expected: { own: ['end'], shown: ['end'], notices: 1 },
	},
	{
		name: 'imported text of many lines is refused, not laid out line by line',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const text = { name: 'c.txt', contentType: 'text/plain', content: '\n'.repeat(4_000_000) };
			return summary(await altChunkDocx(chunkElement(1) + p('end'), [text]));
		},
		expected: { own: ['end'], shown: ['end'], notices: 1 },
	},
];
