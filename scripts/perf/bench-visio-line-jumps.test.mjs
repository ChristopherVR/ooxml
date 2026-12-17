import assert from 'node:assert/strict';
import { test } from 'node:test';
import { checkPaths, drawing, xOverlaps } from './bench-visio-line-jumps.mjs';

test('stacking changes X overlap without changing local drawing geometry', () => {
	const stacked = drawing(800, true);
	const spaced = drawing(800, false);
	assert.equal(xOverlaps(stacked), 640000);
	assert.equal(xOverlaps(spaced), 800);
	assert.deepEqual(
		stacked.shapes.map((s) => s.geometry),
		spaced.shapes.map((s) => s.geometry),
	);
	for (const layout of [true, false]) {
		const control = drawing(3, layout, true);
		const [horizontal, vertical] = control.shapes.slice(-2);
		assert.equal(vertical.transform[5], horizontal.transform[5]);
		assert.equal(vertical.transform[4], horizontal.transform[4] + 2);
	}
});

test('equal arc counts cannot hide jumps on the wrong connector or at the wrong position', () => {
	const page = drawing(2, true, true);
	const [horizontal, vertical, endpoint] = page.shapes;
	const arc = ['M 0 0 L 1.875 0 A 0.125 0.125 0 0 0 2.125 0 L 4 0'];
	checkPaths(page, new Map([[horizontal, arc]]), 1);
	for (const wrong of [vertical, endpoint]) {
		assert.throws(() => checkPaths(page, new Map([[wrong, arc]]), 1), /h0/);
	}
	const shifted = [arc[0].replace('1.875', '1.75')];
	assert.throws(() => checkPaths(page, new Map([[horizontal, shifted]]), 1), /h0/);
});
