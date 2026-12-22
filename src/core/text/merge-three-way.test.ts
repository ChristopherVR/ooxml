import { describe, expect, it } from 'vitest';
import { inventedWords, randomTexts } from '../test-support/random-words';
import { mergeTextThreeWay } from './merge-three-way';

describe('three-way text merge', () => {
	it.each([
		['Hello world', 'Hello brave world', 'Hello world!', 'Hello brave world!'],
		['abc', 'ac', 'abc!', 'ac!'],
		['one two three', 'ONE two three', 'one two THREE', 'ONE two THREE'],
		['a😀z', 'a😀!z', 'A😀z', 'A😀!z'],
		['ab', 'aXb', 'aXb', 'aXb'],
		['Total 120 euro', 'Total 150 euro', 'Total 120 euro net', 'Total 150 euro net'],
		// The same words put in by both are there once.
		['Meet Ann', 'Meet Ann and Bob', 'Meet Ann and Bob today', 'Meet Ann and Bob today'],
		['Meet Ann', 'Meet Ann and Bob', 'Meet Ann and Bob', 'Meet Ann and Bob'],
		['one two three four', 'ONE two 3 four', 'one two 3 four', 'ONE two 3 four'],
		// Half of the words are still there: the change of one person and that of both are two things.
		[
			'We meet on Monday in Paris',
			'They met on Tuesday in Paris',
			'We meet on Tuesday in Paris',
			'They met on Tuesday in Paris',
		],
		['one two three four', 'one three four', 'one two four', 'one four'],
		['one two three four', 'one four', 'one two four', 'one four'],
		['今日は良い天気です', '昨日は良い天気です', '今日は良い天気でした', '昨日は良い天気でした'],
	])('retains independent edits to %s', (base, local, remote, result) => {
		expect(mergeTextThreeWay(base, local, remote)).toEqual({ status: 'merged', text: result });
		expect(mergeTextThreeWay(base, remote, local)).toEqual({ status: 'merged', text: result });
	});
	it.each([
		['cat', 'dog', 'fox'],
		['abc', 'aBc', 'aXbc'],
		['ab', 'aXb', 'aYb'],
		['Total 120 euro', 'Total 150 euro', 'Total 125 euro'],
		['Due 12 March', 'Due 14 March', 'Due 22 March'],
		['The price is 16 17', 'The price is 17', 'The price is 66 17'],
		['1,250.50', '1,350.50', '1,250.75'],
		['from 1 500 up', 'from 2 500 up', 'from 1 600 up'],
		['5 %', '-5 %', '7 %'],
		['$ 12', '€ 12', '$ 13'],
		['12/03/2026', '14/03/2026', '12/04/2026'],
		["don't", "won't", 'do'],
		['Meet Ann', 'Meet Ann and Bob', 'Meet Ann and Carol'],
		// Two versions of all of it, of which one kept a word: the words they share do not decide.
		['Remote note: a plan', 'Local version kept', 'Remote version kept'],
		['Hello world', 'Hi earth', 'Hello earth'],
		// The same with a word that all of them kept in between.
		['Remote big plan', 'Local big version', 'Remote big version'],
		['Budget of 2025 draft', 'Estimate of 2026 final', 'Budget of 2026 final'],
		['Remote the plan', 'Local the version kept', 'Remote the version kept'],
		['Very old plan here', 'plan B now', 'Very old plan B now'],
		['note', '', 'note more'],
		['', 'mine', 'theirs'],
		// Without spaces, characters next to each other may be one word.
		['東京に行く', '京都に行く', '東北に行く'],
		['今日は良い天気', '今日は悪い天気', '今日は良い日'],
		['三十二', '四十二', '三十五'],
		['コーヒー', 'コーラ', 'ヒーター'],
		['本天', '気本天', '画本'],
	])('asks when both changed one word: %s as %s and %s', (base, local, remote) => {
		expect(mergeTextThreeWay(base, local, remote)).toEqual({ status: 'unresolved' });
		expect(mergeTextThreeWay(base, remote, local)).toEqual({ status: 'unresolved' });
	});

	it('gives one answer whoever is local: scripts without spaces and line ends', () => {
		expect(mergeTextThreeWay('b', 'a.\nb d', 'a. b')).toEqual(
			mergeTextThreeWay('b', 'a. b', 'a.\nb d'),
		);
		const { below } = randomTexts(29);
		const [units, gaps] = [
			['天', '本', '画', '気', 'ツ', 'a', 'b'],
			['', '', '', ' ', '. ', '.\n'],
		];
		const text = () =>
			Array.from({ length: 1 + below(5) }, () => units[below(7)]! + gaps[below(6)]!).join('');
		const wrong: string[][] = [];
		for (let round = 0; round < 20_000; round++) {
			const [base, local, remote] = [text(), text(), text()];
			const results = [
				mergeTextThreeWay(base, local, remote),
				mergeTextThreeWay(base, remote, local),
			].map((result) => JSON.stringify(result));
			if (results[0] !== results[1]) {
				wrong.push([base, local, remote, ...results]);
			}
		}
		expect(wrong).toEqual([]);
	});

	it('never makes a word that is in none of the versions', () => {
		const { below, change, sentence } = randomTexts(17);
		let merges = 0;
		for (let round = 0; round < 20_000; round++) {
			const base = sentence(1 + below(6));
			const [local, remote] = [change(base), change(base)];
			const result = mergeTextThreeWay(base, local, remote);
			const other = mergeTextThreeWay(base, remote, local);
			expect(other).toEqual(result);
			if (result.status === 'merged') {
				merges += Number(local !== base && remote !== base);
				expect(inventedWords(result.text, [base, local, remote])).toEqual([]);
			}
		}
		// The rule is not kept by asking every time.
		expect(merges).toBeGreaterThan(5000);
	});
});
