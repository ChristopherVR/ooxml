// Holds the Japanese and Korean strings to `japanese-korean-terms.json`: the terms Microsoft
// publishes, with their pages, and the wording chosen where no page gives one. The method and the
// open terms are in docs/shared/japanese-korean-terms.md.
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../../', import.meta.url));
const table = JSON.parse(
	readFileSync(new URL('./japanese-korean-terms.json', import.meta.url), 'utf8'),
);
const FOLDERS = ['src/core', 'src/ui/src', 'viewers/pptx/packages/locales/src'];
/** Not interface strings: tables of characters, fonts and numbering. */
const SKIP = /\.test\.ts$|vba-browser|numbering|kinsoku|text-east-asian|script-fonts|test-support/;

const files = FOLDERS.flatMap((folder) =>
	readdirSync(join(root, folder), { recursive: true, withFileTypes: true })
		.filter((entry) => entry.isFile() && entry.name.endsWith('.ts'))
		.map((entry) => join(entry.parentPath, entry.name).replaceAll('\\', '/'))
		.filter((path) => !/node_modules|\/dist\//.test(path) && !SKIP.test(path)),
)
	.map((path) => ({ path, text: readFileSync(path, 'utf8') }))
	.filter(({ text }) => /[\u3040-\u30ff\uac00-\ud7a3]/.test(text));

const STRING = /'((?:[^'\\\n]|\\.)*)'|"((?:[^"\\\n]|\\.)*)"/;
const strings = (text) =>
	[...text.matchAll(new RegExp(STRING, 'g'))].map((match) => match[1] ?? match[2]);
/** The locale a dictionary file holds, from its path: `ja.ts`, `ja/charts.ts`, `ja-app.ts`. */
const localeOf = (path) => /\/(ja|ko)(?=[/.-])(?!-ko)/.exec(path)?.[1];

/** Every `[ja, ko]` value the sources give `key`: one of them is undefined in a one-locale file. */
function valuesOf(key) {
	const name = key.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
	const entry = new RegExp(
		`(?:'${name}'|"${name}"|(?<![\\w'"-])${name}):\\s*(\\[[^\\]]*\\]|.*)`,
		'g',
	);
	const found = [];
	for (const { path, text } of files) {
		for (const [, value] of text.matchAll(entry)) {
			const locale = localeOf(path);
			// A row of all the languages ends with Japanese and Korean.
			if (value.startsWith('[')) {
				const row = strings(value);
				if (row.length >= 5) found.push({ path, ja: row.at(-2), ko: row.at(-1) });
			} else if (locale) {
				const literal = STRING.exec(value);
				if (literal?.index === 0) found.push({ path, [locale]: literal[1] ?? literal[2] });
			}
		}
	}
	return found;
}

const labels = new Set(files.flatMap(({ text }) => strings(text)));

function checkTerms(terms, labelled = false) {
	const wrong = [];
	for (const [key, [ja, ko]] of Object.entries(terms)) {
		const found = valuesOf(key);
		for (const [locale, term] of Object.entries({ ja, ko })) {
			if (!term) continue;
			const values = found.filter((value) => value[locale] !== undefined);
			// PowerPoint and Teams key their strings by id, so there the word only has to be in use.
			if (!values.length && labelled ? !labels.has(term) : !values.length)
				wrong.push(`${key} (${locale}) is in no dictionary`);
			for (const value of values)
				if (value[locale] !== term)
					wrong.push(`${value.path}: ${key} is ${value[locale]}, not ${term}`);
		}
	}
	return wrong;
}

for (const group of table.groups) {
	test(`${group.id} follow the names Microsoft publishes`, () => {
		assert.ok(
			Object.values(group.source).every((url) => /^https:\/\/\w+\.microsoft\.com\//.test(url)),
		);
		assert.deepEqual(checkTerms(group.published), []);
	});
	test(`${group.id} without a published name keep the documented wording`, () => {
		assert.deepEqual(checkTerms(group.chosen), []);
	});
}

test('interface terms follow the names Microsoft publishes', () => {
	const sourced = new Set(Object.values(table.interface.sources).flat());
	assert.deepEqual(
		Object.keys(table.interface.terms).filter((term) => !sourced.has(term)),
		[],
	);
	assert.deepEqual(checkTerms(table.interface.terms, true), []);
});

test('one spelling is used for a recurring word', () => {
	const wrong = [];
	for (const { path, text } of files)
		for (const value of strings(text)) {
			if (!/[\u3040-\u30ff\u4e00-\u9fff\uac00-\ud7a3]/.test(value)) continue;
			for (const [pattern, use] of Object.values(table.avoid))
				if (
					new RegExp(pattern).test(value) &&
					(!/[（）]/.test(pattern) || /[\u3040-\u30ff]/.test(value))
				)
					wrong.push(`${path}: ${value} (use ${use})`);
		}
	assert.deepEqual(wrong, []);
});
