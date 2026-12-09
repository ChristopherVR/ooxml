import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import {
	verifyPreviews,
	verifySavedParts,
	verifySlideContents,
} from './bench-pptx-open-edit-save.mjs';

const file = fileURLToPath(new URL('./bench-pptx-open-edit-save.mjs', import.meta.url));

function fixture() {
	return Array.from({ length: 2 }, (_, slide) => ({
		elements: Array.from({ length: 12 }, (_, shape) => ({
			type: 'shape',
			shapeType: 'rect',
			text: `Deck slide ${slide + 1} shape ${shape + 1}`,
			x: 40 + (shape % 3) * 305,
			y: 56 + Math.floor(shape / 3) * 112,
			width: 265,
			height: 77,
		})),
	}));
}

test('verifies every shape and rejects a lost or unrelated persisted move', () => {
	const slides = fixture();
	const before = verifySlideContents(slides, 2);
	assert.equal(verifySlideContents(fixture(), 2), before);
	assert.throws(() => verifySlideContents(slides, 2, true), /Slide 2, shape 1/u);
	slides[1].elements[0].x += 12;
	assert.notEqual(verifySlideContents(slides, 2, true), before);
	slides[0].elements[1].text = 'Wrong slide';
	assert.throws(() => verifySlideContents(slides, 2, true), /Slide 1, shape 2/u);
});

test('requires every slide preview in deck order with all shapes', () => {
	assert.doesNotThrow(() =>
		verifyPreviews(
			[
				[0, 2, 12],
				[1, 2, 12],
			],
			2,
		),
	);
	assert.throws(() => verifyPreviews([[0, 2, 12]], 2), /Preview count/u);
	assert.throws(
		() =>
			verifyPreviews(
				[
					[1, 2, 12],
					[0, 2, 12],
				],
				2,
			),
		/Slide 1: preview order/u,
	);
	assert.throws(
		() =>
			verifyPreviews(
				[
					[0, 2, 12],
					[1, 2, 11],
				],
				2,
			),
		/Slide 2: preview order/u,
	);
});

test('rejects package parts added or changed outside the edited slide and save metadata', () => {
	const properties = 'docProps/core.xml';
	const preserved = 'ppt/slides/slide1.xml';
	const edited = 'ppt/slides/slide2.xml';
	const before = new Map([
		[properties, 'old time'],
		[preserved, 'one'],
		[edited, 'two'],
	]);
	const saved = new Map(before).set(properties, 'new time').set(edited, 'moved');
	const result = verifySavedParts(before, saved, 2);
	assert.equal(result.edited, edited);
	assert.equal(
		verifySavedParts(before, new Map(saved).set(properties, 'different save time'), 2)
			.contentSha256,
		result.contentSha256,
	);
	assert.throws(() => verifySavedParts(before, before, 2), /Wrong slide/u);
	assert.throws(
		() => verifySavedParts(before, new Map(saved).set(preserved, 'wrong'), 2),
		/Wrong slide/u,
	);
	assert.throws(
		() => verifySavedParts(before, new Map(saved).set('unexpected.xml', 'added'), 2),
		/inventory/u,
	);
});

test('rejects invalid workload options before importing built bundles', () => {
	for (const [args, error] of [
		[['--deck', 'empty'], '--deck must be small or large'],
		[['--runs', '0'], '--runs must be an integer between 1 and 30'],
	]) {
		const result = spawnSync(process.execPath, [file, ...args], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.ok(result.stderr.includes(error), result.stderr);
	}
});
