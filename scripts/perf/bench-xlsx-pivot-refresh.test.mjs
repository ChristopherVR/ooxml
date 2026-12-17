import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { expectedGrid, shipmentRows, verifyPivot } from './bench-xlsx-pivot-refresh.mjs';

test('the fixture covers all 32 region-quarter buckets and an edit transfers units', () => {
	const records = shipmentRows(96);
	assert.equal(new Set(records.map(([region, quarter]) => region + quarter)).size, 32);
	assert.equal(new Set(records.map((record) => record[3])).size, 96);
	const moved = [['Region 3', 'Q2', 41, 100001], ...records.slice(1)];
	const baseline = expectedGrid(records);
	const refreshed = expectedGrid(moved);
	assert.equal(baseline[2][1] - refreshed[2][1], 1);
	assert.equal(refreshed[4][2] - baseline[4][2], 41);
	assert.equal(refreshed.at(-1).at(-1) - baseline.at(-1).at(-1), 40);
});

test('verification fails for stale source, stale cache or incorrect worksheet aggregates', () => {
	const records = shipmentRows(96);
	const headers = ['Region', 'Quarter', 'Units', 'Shipment'];
	const data = [headers, ...structuredClone(records)];
	const report = expectedGrid(records);
	const pivot = {
		name: 'ShipmentsPivot',
		source: 'Data!A1:D97',
		fields: headers,
		records: structuredClone(records),
		location: { start: { row: 0, col: 0 }, end: { row: 10, col: 5 } },
	};
	const book = {
		warnings: [],
		sheets: [
			{ name: 'Data', rows: { size: data.length }, cells: data },
			{ name: 'Sales', pivotTables: [pivot], cells: report },
			{ name: 'Readme', cells: [['Quarterly shipment report']] },
		],
	};
	const engine = { getCell: (sheet, row, col) => ({ value: sheet.cells[row]?.[col] }) };
	assert.equal(verifyPivot(engine, book, records).reportCells, 66);
	data[1][2] = 77;
	assert.throws(() => verifyPivot(engine, book, records), /worksheet source row 2/);
	data[1][2] = records[0][2];
	pivot.records[0][2] = 99;
	assert.throws(() => verifyPivot(engine, book, records), /Pivot cache/);
	pivot.records[0][2] = records[0][2];
	report[3][5] = 9999;
	assert.throws(() => verifyPivot(engine, book, records), /worksheet cells/);
});

test('the CLI rejects invalid fixtures and run counts before importing built XLSX', () => {
	const script = fileURLToPath(new URL('./bench-xlsx-pivot-refresh.mjs', import.meta.url));
	for (const [flag, value] of [
		['--fixture', 'medium'],
		['--runs', '0'],
		['--runs', '21'],
	]) {
		const child = spawnSync(process.execPath, [script, flag, value], { encoding: 'utf8' });
		assert.equal(child.status, 1);
		assert.ok(child.stderr.includes(flag + ' must be'));
	}
});
