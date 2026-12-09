import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { verifyFindDeck, verifyMatches } from './bench-pptx-find-replace.mjs';

function fixture(replaced = false) {
	return Array.from({ length: 3 }, (_, slide) => ({
		notes: 'Slide ' + (slide + 1) + ' reviewer reminder: Release [draft]',
		elements: Array.from({ length: 12 }, (_, shape) => {
			const id = 'shape-' + shape;
			const pieces = [{ text: 'Workstream ' + (slide + 1) + '.' + (shape + 1) + ': ', style: {} }];
			if (slide < 2 && shape % 4 === 0) {
				pieces.push({ text: replaced ? 'Release [approved]' : 'Release ', style: { bold: true } });
				pieces.push({ text: replaced ? '' : '[draft]', style: { italic: true } });
			} else {
				pieces.push({ text: 'Release (draft)', style: { bold: true } });
			}
			pieces.push({ text: ' window', style: {} });
			return { id, textSegments: pieces };
		}),
	}));
}

test('verifies the original and replacement styles and refuses modified notes or nearby text', () => {
	const original = verifyFindDeck(fixture(), 3);
	const output = verifyFindDeck(fixture(true), 3, true);
	assert.notEqual(output, original);
	const changed = fixture(true);
	changed[0].elements[0].textSegments[1].style.bold = false;
	assert.throws(() => verifyFindDeck(changed, 3, true), /Text or style changed/u);
	const notesChanged = fixture(true);
	notesChanged[0].notes = 'Rewritten accidentally';
	assert.throws(() => verifyFindDeck(notesChanged, 3, true), /Speaker notes/u);
	const controlChanged = fixture(true);
	controlChanged[0].elements[1].textSegments[1].text = 'Release [approved]';
	assert.throws(() => verifyFindDeck(controlChanged, 3, true), /Text or style changed/u);
	assert.throws(() => verifyFindDeck(fixture(), 3, true), /Text or style changed/u);
});

test('proves each intended match landed and rejects a duplicate, a miss or a note', () => {
	const slides = fixture();
	const hits = [0, 1].flatMap((slideIndex) =>
		[0, 4, 8].map((id) => ({
			slideIndex,
			elementId: 'shape-' + id,
			segmentIndex: 1,
			startOffset: 0,
			length: 15,
			textOffset: 16,
		})),
	);
	assert.equal(verifyMatches(hits, slides), 6);
	assert.throws(() => verifyMatches(hits.slice(1), slides), /intended literal/u);
	assert.throws(() => verifyMatches([hits[0], ...hits], slides), /intended literal/u);
	assert.throws(
		() => verifyMatches([{ ...hits[0], notes: true }, ...hits.slice(1)], slides),
		/outside|left the editable/u,
	);
});

test('bounds the deck and sample count before importing packaged engines', () => {
	const file = fileURLToPath(new URL('./bench-pptx-find-replace.mjs', import.meta.url));
	for (const [arg, explanation] of [
		['--slides=2', '--slides must be'],
		['--runs=31', '--runs must be'],
	]) {
		const result = spawnSync(process.execPath, [file, arg], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.ok(result.stderr.includes(explanation), result.stderr);
	}
});
