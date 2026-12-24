import assert from 'node:assert/strict';
import { test } from 'node:test';
import { OVERLAP_STRINGS, overlapTranslator, placeText } from './onedrive-overlap-strings.js';
import { keptChoices, overlapsHtml } from './onedrive-overlaps.js';
import { LOCALES } from './settings.js';

const t = overlapTranslator('en', 'OneDrive');
const overlap = (changes) => ({
	id: 'one',
	part: 'word/document.xml',
	kind: 'edited',
	where: 'Paragraph 12',
	place: [{ kind: 'paragraph', number: 12 }],
	base: { text: 'before' },
	mine: { text: 'my text' },
	theirs: { text: 'their text' },
	...changes,
});

test('every display language has every text with the same placeholders', () => {
	const holes = (text) => [...new Set(text.match(/\{\w+\}/gu))].toSorted();
	for (const [locale] of LOCALES) {
		const strings = OVERLAP_STRINGS[locale];
		assert.ok(strings, locale);
		assert.deepEqual(Object.keys(strings), Object.keys(OVERLAP_STRINGS.en), locale);
		for (const [key, text] of Object.entries(strings))
			assert.deepEqual(holes(text), holes(OVERLAP_STRINGS.en[key]), `${locale}/${key}`);
	}
});

test('a place reads from the outside in, in the display language', () => {
	const place = [
		{ kind: 'slide', number: 3 },
		{ kind: 'shape', name: 'Title 1' },
		{ kind: 'text' },
	];
	assert.equal(placeText(place, t), 'Slide 3, Title 1, Text');
	assert.equal(placeText(place, overlapTranslator('de', 'OneDrive')), 'Folie 3, Title 1, Text');
	assert.equal(placeText([{ kind: 'cell', name: 'Sheet1!B4' }], t), 'Sheet1!B4');
	assert.equal(placeText([{ kind: 'note', name: '$1!B4' }], t), 'Note $1!B4');
});

test('each overlap is a named group with two labelled options, none chosen, and Apply is off', () => {
	const html = overlapsHtml([overlap(), overlap({ id: 'two' })], t);
	assert.equal(html.match(/<fieldset/gu).length, 2);
	assert.match(html, /<legend>Paragraph 12<\/legend>/u);
	assert.equal(html.match(/<label[^>]*><input type="radio" name="overlap-1"/gu).length, 2);
	assert.doesNotMatch(html, /\bchecked\b/u);
	assert.match(html, /data-overlap-apply disabled/u);
	assert.match(html, /role="status"/u);
});

test('document content is escaped, and what cannot be shown is said', () => {
	const html = overlapsHtml(
		[
			overlap({
				place: [{ kind: 'shape', name: '<img src=x>' }],
				mine: { text: '<SCRIPT>1</SCRIPT>\uFFFC', details: ['a: "<b>"'], truncated: true },
				theirs: null,
				kind: 'removed',
			}),
		],
		t,
	);
	assert.doesNotMatch(html, /<(?:script|img|b)\b/iu);
	assert.match(html, /&#60;SCRIPT&#62;1&#60;\/SCRIPT&#62;/u);
	assert.match(html, /\[object\]/u);
	assert.match(html, /Not everything is shown/u);
	assert.match(html, /Not there/u);
	assert.match(html, /The version in OneDrive removed this; you changed it/u);
});

test('only valid choices for overlaps that are still there are kept', () => {
	const overlaps = [overlap(), overlap({ id: 'two' })];
	assert.deepEqual(keptChoices(overlaps, { one: 'mine', two: 'both', gone: 'theirs' }), {
		one: 'mine',
	});
	assert.deepEqual(keptChoices(overlaps), {});
});
