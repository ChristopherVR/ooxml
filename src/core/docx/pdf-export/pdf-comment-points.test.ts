import { inflateSync } from 'node:zlib';
import { expect, it } from 'vitest';
import { createDocument } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { exportDocxPdf } from './export-pdf';

function inspect(bytes: Uint8Array) {
	const raw = Buffer.from(bytes).toString('latin1');
	const streams: string[] = [];
	for (const match of raw.matchAll(/<<([^]*?)>>\nstream\n/g)) {
		const start = match.index + match[0].length;
		const length = Number(/\/Length (\d+)/.exec(match[1]!)?.[1]);
		if (
			/\/Filter \/FlateDecode/.test(match[1]!) &&
			!/\/Subtype \/(Image|Form)|\/Length1|\/N 3/.test(match[1]!)
		)
			streams.push(inflateSync(bytes.subarray(start, start + length)).toString('latin1'));
	}
	return { raw, content: streams.join('\n') };
}

it('prints the balloon and note of a comment at a point and in an empty paragraph', async () => {
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'a',
			runs: [{ text: 'Hello ' }, { text: '', commentIds: ['0'] }, { text: 'world' }],
		},
		{ type: 'paragraph', id: 'b', runs: [{ text: '', commentIds: ['1'] }] },
		{ type: 'paragraph', id: 'c', runs: [{ text: 'aaa ' }, { text: 'bbb', commentIds: ['2'] }] },
	];
	model.comments = ['point', 'empty paragraph', 'range'].map((text, id) => ({
		id: String(id),
		author: 'Ann',
		initials: 'A',
		text,
	}));
	const pdf = inspect(
		(await exportDocxPdf(model, { measurer: createFakeMeasurer(), markup: 'all' })).bytes,
	);
	expect(pdf.content.match(/\(Commented \[A\d\]: \) Tj/g)).toEqual([
		'(Commented [A1]: ) Tj',
		'(Commented [A2]: ) Tj',
		'(Commented [A3]: ) Tj',
	]);
	expect(pdf.raw.match(/\/Subtype \/Text/g)).toHaveLength(3);
});
