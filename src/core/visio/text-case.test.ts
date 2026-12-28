import { expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { parseVsdx } from './parser';
import type { VisioTextField, VisioTextRun } from './model';
import { visioDisplayText, withInitialCaps } from './text-case';

const run = (text: string, textCase?: VisioTextRun['textCase']): VisioTextRun => ({
	text,
	fontFamily: 'Arial',
	fontSize: 0.2,
	color: '#000',
	bold: false,
	italic: false,
	underline: false,
	...(textCase && { textCase }),
});
const caps = (text: string) => run(text, 'initial-caps');
const drawn = (runs: VisioTextRun[], fields?: VisioTextField[]) =>
	withInitialCaps(runs, fields).map(({ text }) => text);

// Each expected text is what Visio 16 draws (`record-visio-text-lines.ps1`, 2026-12-27).
it('looks for the words of initial capitals in the whole text, not in each run', () => {
	expect(drawn([caps('a'), caps('bc'), caps(' def')])).toEqual(['A', 'bc', ' Def']);
	expect(drawn([caps('on'), caps('e'), caps(' two')])).toEqual(['On', 'e', ' Two']);
	expect(drawn([caps('\u6f22'), caps('abc')])).toEqual(['\u6f22', 'abc']);
	expect(drawn([caps('\u{20000}'), caps(''), caps('abc')])).toEqual(['\u{20000}', '', 'abc']);
});

it('sets no capital in letters that do not have the setting', () => {
	expect(drawn([run('ab'), caps('cd'), run('ef gh')])).toEqual(['ab', 'cd', 'ef gh']);
	expect(drawn([run('a'), caps('bc def')])).toEqual(['a', 'bc Def']);
	const runs = [run('abc'), run('def', 'all-caps')];
	expect(withInitialCaps(runs)).toBe(runs);
	expect(withInitialCaps([caps('a')])[0]).not.toHaveProperty('textCase');
});

it('takes the text after a field for the start of a word, but not a field', () => {
	const field = { start: 3, end: 6, cached: 'def' };
	expect(drawn([caps('abcdefghi')], [field])).toEqual(['AbcdefGhi']);
	expect(drawn([caps('abc'), caps('def'), caps('ghi')], [field])).toEqual(['Abc', 'def', 'Ghi']);
});

it('keeps a letter that has no capital of one letter, and so the length of the text', () => {
	expect(drawn([caps('\u00dfc a\u00df \u0149b')])).toEqual(['\u00dfc A\u00df \u0149b']);
	expect(visioDisplayText("it's \u00df", { textCase: 'initial-caps' })).toBe("It's \u00df");
});

it('starts a word after the characters Visio 16 does', async () => {
	const fixture = new URL('./__fixtures__/initial-capitals-native', import.meta.url);
	const native = JSON.parse(readFileSync(new URL(`${fixture.href}.json`), 'utf8')) as string[];
	const { pages } = await parseVsdx(readFileSync(new URL(`${fixture.href}.vsdx`)));
	const texts = pages.map(({ shapes }) => shapes[0]!.text);
	expect(texts.map((text) => drawn(text.runs, text.fields).join(''))).toEqual(native);
});
