import assert from 'node:assert/strict';
import { test } from 'node:test';

import { presentationLoads } from './presentation-loads.js';

function setup() {
	const seen = [];
	const loads = presentationLoads({
		editable: () => seen.push('editable'),
		loaded: () => seen.push('loaded'),
		report: (error) => seen.push(error),
	});
	return { loads, seen, ...loads.callbacks };
}

test('a short presentation loads whole or not at all', async () => {
	const { loads, seen, onLoad, onError } = setup();
	assert.equal(await loads.run(async () => onLoad()), true);
	assert.equal(await loads.run(async () => onError('', 'broken')), false);
	assert.equal(loads.incomplete(), false);
	// The caller says that the load failed.
	assert.deepEqual(seen, ['loaded']);
});

test('a long presentation can be edited before all of it is there', async () => {
	const { loads, seen, onLoad, onError, onPartialLoad } = setup();
	const whole = loads.run(async () => {
		onPartialLoad('editable');
		assert.deepEqual(seen, ['editable']);
		onError('', 'a picture could not be inserted');
		onLoad();
	});
	assert.equal(await whole, true);
	assert.deepEqual(seen, ['editable', 'loaded', 'a picture could not be inserted']);
});

test('an edited presentation stays open, incomplete, until another one loads', async () => {
	const { loads, seen, onLoad, onError, onPartialLoad } = setup();
	const whole = await loads.run(async () => {
		onPartialLoad('editable');
		onPartialLoad('incomplete');
		onError('', 'broken');
	});
	assert.equal(whole, false);
	assert.equal(loads.incomplete(), true);
	assert.deepEqual(seen, ['editable']);
	assert.equal(await loads.run(async () => onLoad()), true);
	assert.equal(loads.incomplete(), false);
});

test('a presentation that failed before any edit, or was closed, is not whole', async () => {
	const { loads, onError, onPartialLoad } = setup();
	const failed = loads.run(async () => {
		onPartialLoad('editable');
		onError('', 'broken');
	});
	assert.equal(await failed, false);
	assert.equal(await loads.run(async () => onPartialLoad('editable')), false);
	assert.equal(loads.incomplete(), false);
});

test('errors after the load are reported at once', async () => {
	const { loads, seen, onLoad, onError } = setup();
	await loads.run(async () => onLoad());
	onError('', 'later');
	assert.deepEqual(seen, ['loaded', 'later']);
});
