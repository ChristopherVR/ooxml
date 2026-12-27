/** What counts as one word: numbers with their signs, emoji, and scripts without spaces. */
import { afterEach, describe, expect, it } from 'vitest';

import { leaveAll, meet, type Person, room } from './test-support/shared-people';

afterEach(leaveAll);

/** What to type, from a place on and instead of some letters. */
type Edit = readonly [at: number, letters: string, gone: number];

/** Two people do that at the same moment, in a text of somebody else. */
function typeBoth(text: string, first: Edit, second: Edit): { text: string; isTold: boolean } {
	const [, ann, bob] = room(text, 3) as [Person, Person, Person];
	ann.type(...first);
	bob.type(...second);
	meet(ann, bob);
	ann.finish();
	bob.finish();
	meet(ann, bob);
	expect(ann.text).toBe(bob.text);
	return { text: ann.text, isTold: ann.isTold || bob.isTold };
}

describe('one word that two people type at once', () => {
	it.each<[string, string, Edit, Edit, string]>([
		['separators', 'Sum 1,250.50 EUR', [4, '1,300.00', 8], [4, '999.95', 8], 'Sum 1,300.00 EUR'],
		['parts of it', 'Sum 1,250.50 EUR', [6, '300', 3], [10, '75', 2], 'Sum 1,300.50 EUR'],
		['a minus', 'Sum 120 EUR', [4, '150', 3], [4, '-5', 3], 'Sum 150 EUR'],
		['a currency', 'Sum $120 now', [4, '$5', 4], [4, '$150', 4], 'Sum $5 now'],
		['a percent sign', 'Up 12% now', [3, '15%', 3], [3, '9%', 3], 'Up 15% now'],
		['an apostrophe', "we don't go", [3, "won't", 5], [3, "can't", 5], "we won't go"],
		['quotation marks', 'say yes now', [4, '"no"', 3], [4, 'maybe', 3], 'say "no" now'],
		['an address', 'to a@b.org now', [3, 'c@d.org', 7], [3, 'e@f.net', 7], 'to c@d.org now'],
	])('stays one with %s', (_name, text, first, second, expected) => {
		expect(typeBoth(text, first, second)).toStrictEqual({ text: expected, isTold: true });
	});
});

describe('what is no word', () => {
	it.each<[string, string, Edit, Edit, string]>([
		[
			'an emoji beside a word',
			'go\u{1F44D} now',
			[2, '\u2764\ufe0f', 2],
			[0, 'run', 2],
			'run\u2764\ufe0f now',
		],
		['a sentence in Thai', 'ฉันไปโรงเรียนวันนี้', [5, 'ตลาด', 8], [13, 'พรุ่งนี้', 6], 'ฉันไปตลาดพรุ่งนี้'],
		[
			'two words in Chinese',
			'我们今天去北京开会',
			[2, '明天', 2],
			[7, '旅游', 2],
			'我们明天去北京旅游',
		],
		[
			'one in Japanese, without a space',
			'私は東京に',
			[2, '大阪', 2],
			[2, '京都', 2],
			'私は大阪京都に',
		],
	])('keeps what both wrote: %s', (_name, text, first, second, expected) => {
		expect(typeBoth(text, first, second)).toStrictEqual({ text: expected, isTold: false });
	});
});
