import { describe, expect, it } from 'vitest';
import { svgTextLines } from './svg-text-lines';

// A font name read from `a:latin/@typeface` is looked up in a table of real
// font metrics; a name that is only a member of Object.prototype is an unknown font.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

const lines = (family: string) =>
	svgTextLines(
		[{ text: 'Alpha beta gamma delta epsilon', style: { fontFamily: family } }],
		120,
		20,
		'Arial',
	).map((line) => line.map((run) => run.text).join(''));

describe('svg text lines with a font name that is a member of Object.prototype', () => {
	for (const name of NAMES) {
		it(`measures ${JSON.stringify(name)} like an unknown font`, () => {
			expect(lines(name)).toEqual(lines('notAName'));
		});
	}
});
