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

/** The runs shown of a document whose chunks are paragraphs of many runs. */
const shownRuns = async (bytes: Uint8Array): Promise<number> => {
	const { model } = await loadDocx(bytes);
	return withImportedContent(model).blocks.reduce(
		(total, block) => total + (block.type === 'paragraph' ? block.runs.length : 0),
		0,
	);
};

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
		// Long addresses, each named again and again, that are no part of the archive.
		name: 'a web archive only compares the locations of its pictures, within a length',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const long = `https://tracker.test/${'a/../'.repeat(20_000)}`;
			const content = [
				'MIME-Version: 1.0',
				'Content-Type: multipart/related; boundary="b"',
				'',
				'--b',
				'Content-Type: text/html',
				'',
				`<p>x${`<img src="${long.slice(0, 2_000)}p.png">`.repeat(1_000)}<img src="${long}"></p>`,
				'--b',
				`Content-Location: ${long}`,
				'Content-Type: image/png',
				'',
				'no picture',
				'--b--',
				'',
			].join('\r\n');
			const { model } = await loadDocx(
				await altChunkDocx(chunkElement(1) + p('end'), [
					{ name: 'c1.mht', contentType: 'message/rfc822', content },
				]),
			);
			const blocks = model.importedContent?.[0]?.blocks;
			return blocks?.flatMap((block) =>
				block.type === 'paragraph'
					? block.runs.map(({ text, image }) => ({ text, picture: !!image }))
					: [],
			);
		},
		expected: [{ text: 'x', picture: false }],
	},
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
		// Each level names the level below it eight times: 8^6 copies without the limits on depth
		// (three levels, 8^3 copies) and on chunks: showing a part again costs what reading it did.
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
		// 63 elements and one paragraph: 21^3 copies of its 60,000 runs if a copy cost nothing.
		name: 'imported documents that name each other many times copy a bounded number of runs',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			let part = htmlPart(`<p>${'<b>a</b>'.repeat(60_000)}</p>`);
			for (let level = 0; level < 2; level++)
				part = docxPart(await altChunkDocx(chunkElement(1).repeat(21) + p('x'), [part]));
			const runs = await shownRuns(await altChunkDocx(chunkElement(1).repeat(21) + p('x'), [part]));
			return runs <= 1_000_000;
		},
		expected: true,
	},
	{
		name: 'one imported part of 8 MiB named 64 times is copied within the budget',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const part = htmlPart('<b>a</b>'.repeat(1024 * 1024));
			return (
				(await shownRuns(await altChunkDocx(chunkElement(1).repeat(64) + p('x'), [part]))) <=
				1_000_000
			);
		},
		expected: true,
	},
	{
		name: 'an imported package of many UTF-16 paragraphs is refused before it is read',
		limits: { ms: 10_000, heapMb: 384 },
		async run() {
			const zip = await JSZip.loadAsync(await altChunkDocx('<w:p/>'.repeat(600_000), []));
			const xml = `\ufeff${await zip.file('word/document.xml')!.async('string')}`;
			const wide = new Uint8Array(xml.length * 2);
			for (let index = 0; index < xml.length; index++) wide[index * 2] = xml.charCodeAt(index);
			wide.set([0xff, 0xfe]);
			zip.file('word/document.xml', wide);
			const inner = await zip.generateAsync({ type: 'uint8array' });
			return summary(await altChunkDocx(chunkElement(1) + p('end'), [docxPart(inner)]));
		},
		expected: { own: ['end'], shown: ['end'], notices: 1 },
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
	{
		// Every header, footer and note names the same part: the budget is the document's, not a story's.
		name: 'imported content in many notes shares the budget of the document',
		limits: { ms: 10_000, heapMb: 384 },
		async run() {
			const notes = Array.from(
				{ length: 500 },
				(_, id) => `<w:footnote w:id="${id + 1}">${p('n')}${chunkElement(1)}</w:footnote>`,
			).join('');
			const { model } = await loadDocx(
				await altChunkDocx(p('end'), [htmlPart('<p>x</p>')], undefined, [
					{ kind: 'footnotes', content: notes },
				]),
			);
			const shown = withImportedContent(model).footnotes ?? [];
			return {
				body: bodyText(withImportedContent(model)),
				filled: shown.filter((note) => note.blocks.length > 1).length <= 64,
			};
		},
		expected: { body: ['end'], filled: true },
	},
	{
		name: 'a style sheet of many rules in imported HTML is matched within a budget',
		limits: { ms: 5_000, heapMb: 256 },
		async run() {
			const rules = Array.from({ length: 5_000 }, (_, n) => `.c${n % 9}{color:#00${n % 9}000}`);
			const body = Array.from({ length: 5_000 }, (_, n) => `<p class="c${n % 9} x${n}">x</p>`);
			const { shown } = await summary(
				await altChunkDocx(chunkElement(1) + p('end'), [
					htmlPart(`<style>${rules.join('')}</style>${body.join('')}`),
				]),
			);
			return shown.at(-1);
		},
		expected: 'end',
	},
	{
		name: 'one large imported part named many times is refused once, before it is built',
		limits: { ms: 10_000, heapMb: 384 },
		async run() {
			const rtf = String.raw`{\rtf1\ansi ${String.raw`x\par `.repeat(400_000)}}`;
			const large = { name: 'a.rtf', contentType: 'application/rtf', content: rtf };
			return summary(
				await altChunkDocx(chunkElement(1).repeat(8) + chunkElement(2) + p('end'), [
					large,
					htmlPart('<p>small</p>'),
				]),
			);
		},
		expected: { own: ['end'], shown: ['small', 'end'], notices: 2 },
	},
	{
		name: 'an imported package of a million empty paragraphs is refused before it is read',
		limits: { ms: 10_000, heapMb: 384 },
		async run() {
			const inner = await altChunkDocx('<w:p/>'.repeat(1_000_000), []);
			return summary(await altChunkDocx(chunkElement(1) + p('end'), [docxPart(inner)]));
		},
		expected: { own: ['end'], shown: ['end'], notices: 1 },
	},
];
