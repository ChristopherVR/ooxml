import assert from 'node:assert/strict';
import { test } from 'node:test';
import { firstObservedPhase, readFixtureTiming } from './bench-pptx-browser-animation.mjs';

const INPUT = [
	'<p:sld><a:t>ANIMATE ME TOO</a:t><p:timing>',
	'<p:cTn dur="500" presetClass="entr" presetID="10">',
	'<p:animEffect filter="fade" transition="in"><p:spTgt spid="2" /></p:animEffect>',
	'</p:cTn></p:timing></p:sld>',
].join('');

test('fingerprints authored timing without hashing unrelated presentation metadata', () => {
	const timing = readFixtureTiming(INPUT);
	assert.match(timing, /^[a-f\d]{64}$/u);
	assert.equal(readFixtureTiming(INPUT.replace('<p:sld>', '<p:sld name="Updated">')), timing);
	assert.notEqual(readFixtureTiming(INPUT.replace('dur="500"', 'id="8" dur="500"')), timing);
});

test('refuses absent timing, wrong preset or duration, or playback with no matching target', () => {
	assert.throws(() => readFixtureTiming(INPUT.replace('<p:timing>', '')), /lost its timing tree/u);
	assert.throws(
		() => readFixtureTiming(INPUT.replace('ANIMATE ME TOO', 'Different shape')),
		/lost the target shape/u,
	);
	assert.throws(() => readFixtureTiming(INPUT.replace('dur="500"', 'dur="100"')), /500 ms Fade/u);
	assert.throws(
		() => readFixtureTiming(INPUT.replace('presetID="10"', 'presetID="2"')),
		/500 ms Fade/u,
	);
	assert.throws(() => readFixtureTiming(INPUT.replace('spid="2"', 'spid="3"')), /targets shape 2/u);
	assert.throws(
		() =>
			readFixtureTiming(
				INPUT.replace(
					'spid="2" /></p:animEffect>',
					'spid="3" /></p:animEffect><p:spTgt spid="2" />',
				),
			),
		/targets shape 2/u,
	);
});

test('a downloaded unedited fixture cannot pass the edited output check', () => {
	assert.throws(() => readFixtureTiming(INPUT, 750), /750 ms Fade/u);
	assert.match(readFixtureTiming(INPUT.replace('dur="500"', 'dur="750"'), 750), /^[a-f0-9]{64}$/u);
});

test('reports the earliest request window once and leaves absent chunks explicit', () => {
	const phases = {
		landing: new Set(['boot.js']),
		open: new Set(['capture.js']),
		setup: new Set(),
		preview: new Set(['capture.js', 'another.js']),
	};
	assert.equal(firstObservedPhase('capture.js', phases), 'open');
	assert.equal(firstObservedPhase('another.js', phases), 'preview');
	assert.equal(firstObservedPhase('never.js', phases), null);
});
