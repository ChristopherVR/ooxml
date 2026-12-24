import { describe, expect, it } from 'vitest';
import type { Node } from 'prosemirror-model';
import { Transform } from 'prosemirror-transform';
import {
	cell,
	paragraph,
	run,
	styled,
	table,
	template,
} from '../../../../core/docx/content-controls/test-fixture';
import { modelToDoc } from '../model-adapter';
import { pairNodes } from './blocks';
import { alignItems, equalPairs } from './pairs';
import { changeTo } from './steps';

const docOf = async (body: string) => modelToDoc((await template(body)).model);

function change(from: Node, to: Node) {
	const tr = new Transform(from);
	changeTo(tr, to, pairNodes(from, to));
	return tr;
}
/** How much of the document the steps replace. */
const replaced = (tr: Transform) => {
	let size = 0;
	for (const map of tr.mapping.maps)
		map.forEach((from, to, start, end) => (size += to - from + end - start));
	return size;
};
const same = (tr: Transform, next: Node) => expect(tr.doc.toJSON()).toEqual(next.toJSON());

const row = (...texts: string[]) =>
	`<w:tr>${texts.map((text) => cell(paragraph(run(text)))).join('')}</w:tr>`;

describe('equalPairs', () => {
	it('finds what stayed between what changed', () => {
		const a = 'a b c d e f'.split(' ');
		expect(equalPairs(a, 'a x c d f g'.split(' '))).toEqual([
			[0, 0],
			[2, 2],
			[3, 3],
			[5, 4],
		]);
		expect(equalPairs(a, a).length).toBe(6);
		expect(equalPairs(['a', 'a', 'b'], ['b', 'a', 'a'])).toHaveLength(2);
		// The word stays, not the space.
		expect(equalPairs(['mine', '  '], ['x', '  ', 'mine', '   '])).toEqual([[0, 2]]);
	});

	it('pairs a changed item with the one most like it', () => {
		const a = ['one two three', 'four five six', 'end'];
		const b = ['new', 'one two 3', 'four five six seven', 'end'];
		expect(alignItems(a, b, () => true)).toEqual([
			[0, 1],
			[1, 2],
			[2, 3],
		]);
	});

	it('stays quick for long lists that have nothing or everything in common', () => {
		const list = (prefix: string) => Array.from({ length: 20_000 }, (_, i) => `${prefix}${i}`);
		const start = performance.now();
		expect(alignItems(list('a'), list('b'), () => true)).toHaveLength(20_000);
		expect(alignItems(list('a'), list('a').reverse(), () => true).length).toBeGreaterThan(0);
		expect(alignItems(Array(5_000).fill('x'), Array(4_000).fill('y'), () => true)).toEqual([]);
		expect(performance.now() - start).toBeLessThan(5_000);
	});
});

describe('changeTo', () => {
	it('changes the words that differ, and leaves the other paragraphs alone', async () => {
		const rest = Array.from({ length: 30 }, (_, i) => paragraph(run(`Paragraph ${i}`)));
		const a = await docOf([paragraph(run('The quick brown fox')), ...rest].join(''));
		const b = await docOf(
			[paragraph(run('New first')), paragraph(run('The slow brown foxes')), ...rest].join(''),
		);
		const tr = change(a, b);
		same(tr, b);
		// "New first" with its paragraph, "quick" to "slow", and "es".
		expect(replaced(tr)).toBe('New first'.length + 2 + 'quickslow'.length + 'es'.length);
	});

	it('changes formatting without replacing the text', async () => {
		const a = await docOf(paragraph(run('Plain and ') + run('more')));
		const b = await docOf(paragraph(styled('Plain', '<w:b/>') + run(' and more')));
		const tr = change(a, b);
		same(tr, b);
		expect(replaced(tr)).toBe(0);
		same(change(b, a), a);
	});

	it('changes one cell, and adds and removes rows', async () => {
		const a = await docOf(
			paragraph(run('Top')) + table(row('A', '1') + row('B', '2') + row('C', '3')),
		);
		const b = await docOf(
			paragraph(run('Top')) + table(row('A', '1') + row('B', '20') + row('X', 'y') + row('C', '3')),
		);
		const tr = change(a, b);
		same(tr, b);
		expect(replaced(tr)).toBeLessThan(20);
		same(change(b, a), a);
		const c = await docOf(paragraph(run('Top')) + table(row('Q', '7')) + paragraph(run('End')));
		same(change(a, c), c);
		same(change(c, a), a);
	});

	it('keeps characters of two halves and texts without spaces whole', async () => {
		const a = await docOf(paragraph(run('x😀y 文書を編集する')));
		const b = await docOf(paragraph(run('x😁y 文書も編集する')));
		const tr = change(a, b);
		same(tr, b);
		expect(replaced(tr)).toBe(4 + 2);
	});

	it('reaches any other document', async () => {
		let seed = 7;
		const random = (max: number) => (seed = (seed * 48_271) % 2_147_483_647) % max;
		const words = ['alpha', 'beta', ' ', 'gamma,', '\u00e9t\u00e9', 'x'];
		const text = () =>
			Array.from({ length: random(6) }, () => words[random(words.length)]).join(' ');
		const block = (): string => {
			const kind = random(8);
			if (kind === 0) return table(row(text(), text()) + (random(2) ? row(text(), text()) : ''));
			if (kind === 1)
				return paragraph(styled(text(), '<w:i/>') + '<w:r><w:br/></w:r>' + run(text()));
			if (kind === 2)
				return paragraph(
					run(text()) + '<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>',
				);
			return paragraph(run(text()) + styled(text(), random(2) ? '<w:b/>' : '<w:sz w:val="40"/>'));
		};
		let blocks = Array.from({ length: 12 }, block);
		let doc = await docOf(blocks.join('') + paragraph(''));
		for (let round = 0; round < 40; round++) {
			blocks = blocks.flatMap((item) => {
				const what = random(10);
				return what === 0 ? [] : what === 1 ? [item, block()] : what === 2 ? [block()] : [item];
			});
			const next = await docOf(blocks.join('') + paragraph(''));
			same(change(doc, next), next);
			doc = next;
		}
	});
});
