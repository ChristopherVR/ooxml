import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { dispatchFixture, verifyDispatchPdf } from './bench-email.mjs';

const script = fileURLToPath(new URL('./bench-email.mjs', import.meta.url));

test('builds a deterministic multipart message with distinct visible rows and attachments', () => {
	const fixture = dispatchFixture(4);
	assert.deepEqual(fixture.input, dispatchFixture(4).input);
	assert.equal(fixture.rows.length, 4);
	assert.deepEqual(fixture.rows[3], { id: 'JOB0004', depot: 'North', state: 'Packed' });
	assert.match(fixture.input.toString(), /multipart\/mixed/u);
	assert.match(fixture.input.toString(), /multipart\/alternative/u);
	assert.match(fixture.input.toString(), /multipart\/related/u);
	assert.match(fixture.attachments[0].bytes.toString(), /JOB0004,North,Packed/u);
	assert.notDeepEqual(dispatchFixture(3).input, fixture.input);
});

test('attributes visible rows across PDF pages and rejects missing or reordered work', () => {
	const { rows } = dispatchFixture(2);
	const cover = {
		images: [{}],
		spans: [{ text: 'Weekly dispatch review' }, { text: 'JOB0001 North Pending' }],
	};
	const end = {
		images: [],
		spans: [{ text: 'JOB0002 South Packed' }, { text: 'End of dispatch review.' }],
	};
	assert.deepEqual(verifyDispatchPdf([cover, end], 2, rows), {
		pages: 2,
		rows: 2,
		visibleImages: 1,
	});
	assert.throws(() => verifyDispatchPdf([cover, end], 3, rows), /page count/u);
	assert.throws(() => verifyDispatchPdf([cover, end], 2, rows.toReversed()), /reordered/u);
	assert.throws(
		() => verifyDispatchPdf([{ ...cover, images: [] }, end], 2, rows),
		/inline picture/u,
	);
	assert.throws(
		() => verifyDispatchPdf([cover, { ...end, spans: [end.spans[1]] }], 2, rows),
		/lost/u,
	);
});

test('rejects invalid workload sizes before loading the built packages', () => {
	for (const args of [
		['--rows', '0'],
		['--rows', '451'],
		['--runs', '1e1'],
		['--runs', '51'],
	]) {
		const result = spawnSync(process.execPath, [script, ...args], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /must be an integer/u);
	}
});
