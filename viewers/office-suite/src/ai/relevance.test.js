import assert from 'node:assert/strict';
import test from 'node:test';
import { fitContent, size } from './file-context.js';
import { cellRanks, ranks, scorer, searchTerms, shares, textOf } from './relevance.js';

const paragraph = (id, text, style) => ({ id, ...(style && { style }), runs: [{ text }] });
const filler = (n) => `Ordinary sentence number ${n} about the weather and the office plants.`;

test('a long document keeps what the question is about, wherever it is, in order', () => {
	const paragraphs = Array.from({ length: 400 }, (_, i) => paragraph(`p${i}`, filler(i)));
	paragraphs[300] = paragraph('p300', 'Termination', 'Heading2');
	paragraphs[301] = paragraph('p301', 'Either party may end the contract with ninety days notice.');
	const view = { paragraphs };
	const score = scorer('What is the notice period to end the contract?', paragraphs.map(textOf));
	const kept = fitContent('docx', { view }, 4000, (list) => ranks(list, score));
	const ids = kept.paragraphs.map((p) => p.id);
	assert.ok(ids.includes('p301') && ids.includes('p300'));
	assert.deepEqual(
		ids,
		ids.toSorted((a, b) => Number(a.slice(1)) - Number(b.slice(1))),
	);
	assert.ok(size(kept) <= 4000);
	assert.match(kept.omitted, /^Paragraphs left out to fit: \d+\. The parts that share words/u);
	// Without a question the start is kept, as before.
	assert.equal(fitContent('docx', { view }, 4000).paragraphs[0].id, 'p0');
	assert.ok(!fitContent('docx', { view }, 4000).paragraphs.some((p) => p.id === 'p301'));
});

test('selected parts stay even when nothing in them matches', () => {
	const paragraphs = Array.from({ length: 200 }, (_, i) => paragraph(`p${i}`, filler(i)));
	const score = scorer('weather', paragraphs.map(textOf));
	const kept = fitContent('docx', { view: { paragraphs } }, 2000, (list) =>
		ranks(list, score, (p) => p.id === 'p150'),
	);
	assert.ok(kept.paragraphs.some((p) => p.id === 'p150'));
});

test('a large sheet keeps its header row and whole matching rows', () => {
	const cells = [];
	for (let row = 1; row <= 500; row++)
		for (const [i, letter] of ['A', 'B', 'C'].entries())
			cells.push({
				address: `${letter}${row}`,
				value:
					row === 1
						? ['Region', 'Quarter', 'Revenue'][i]
						: row === 420
							? ['Lisbon', 'Q3', 9100][i]
							: ['Oslo', 'Q1', row][i],
			});
	const view = { sheets: [{ index: 0, name: 'Sales', cells }], sheetCount: 1 };
	const score = scorer('How did Lisbon do?', cells.map(textOf));
	const kept = fitContent('xlsx', { view, unread: 7 }, 2000, (list) => cellRanks(list, score));
	const addresses = kept.sheets[0].cells.map((c) => c.address);
	for (const address of ['A1', 'B1', 'C1', 'A420', 'B420', 'C420'])
		assert.ok(addresses.includes(address), address);
	assert.ok(size(kept) <= 2000);
	assert.equal(
		Number(/left out to fit: (\d+)/u.exec(kept.omitted)[1]),
		cells.length + 7 - addresses.length,
	);
});

test('files share the room by need, and one without a match gets less', () => {
	const total = 10_000;
	const share = shares(
		[
			{ id: 'small', size: 500, matches: false },
			{ id: 'match', size: 90_000, matches: true },
			{ id: 'other', size: 90_000, matches: false },
		],
		total,
	);
	assert.equal(share.get('small'), 500);
	assert.ok(share.get('match') > 3 * share.get('other'));
	assert.ok([...share.values()].reduce((a, b) => a + b) <= total);
	const even = shares(
		[
			{ id: 'a', size: 9000, matches: false },
			{ id: 'b', size: 9000, matches: false },
		],
		total,
	);
	assert.equal(even.get('a'), even.get('b'));
});

test('words are found in other scripts, and common ones weigh less', () => {
	assert.ok(searchTerms('Kosten für das Büro').includes('büro'));
	assert.ok(searchTerms('契約の解除').length > 0);
	const score = scorer('the invoice', ['the plan', 'the invoice', 'the team']);
	assert.ok(score('the invoice') > 2 * score('the plan'));
	assert.equal(scorer('nothing here', ['abc'])('abc'), 0);
});
