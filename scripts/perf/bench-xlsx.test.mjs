import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { assertWorkbook } from './bench-xlsx.mjs';
import { summarize } from './benchmark-timing.mjs';

const script = fileURLToPath(new URL('./bench-xlsx.mjs', import.meta.url));
const cells = (values) => new Map(values.map((value, col) => [col, { value }]));

test('summaries preserve the median and range of unsorted samples', () => {
	assert.deepEqual(summarize([12, 5, 9, 2]), { median: 7, min: 2, max: 12 });
	assert.deepEqual(summarize([2, 5, 1]), { median: 2, min: 1, max: 5 });
	assert.throws(() => summarize([]), /at least one/);
});

test('benchmark checks reopened values and rejects a missing or unedited result', () => {
	const workbook = {
		sheets: [
			{
				name: 'Orders',
				rows: new Map([
					[
						0,
						cells([
							'Order',
							'Product',
							'Region',
							'Customer',
							'Channel',
							'Quantity',
							'Unit price',
							'Discount',
							'Tax',
							'Freight',
							'Paid',
							'Quarter',
						]),
					],
					[
						1,
						cells([
							100001,
							'SKU-1',
							'South',
							'Customer 1 & Co.',
							'Partner',
							2,
							14.25,
							0.125,
							0.5,
							3.25,
							true,
							'Q2',
						]),
					],
				]),
			},
			{ name: 'Review', rows: new Map([[0, cells(['Review status', 'Approved'])]]) },
		],
		warnings: [],
	};
	assert.doesNotThrow(() => assertWorkbook(workbook, 1, 2));
	assert.throws(() => assertWorkbook(workbook, 1, 1), /Review row 1 column 2/);
	workbook.sheets[0].rows.get(1).delete(11);
	assert.throws(() => assertWorkbook(workbook, 1, 2), assert.AssertionError);
});

test('invalid CLI sizes fail before trying to import the built engine', () => {
	for (const [option, value] of [
		['--rows', '8001'],
		['--runs', '0'],
		['--runs', '1.5'],
	]) {
		const result = spawnSync(process.execPath, [script, option, value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.ok(result.stderr.includes(`${option} must be an integer`));
	}
});
