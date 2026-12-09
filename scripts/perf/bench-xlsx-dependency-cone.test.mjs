import assert from 'node:assert/strict';
import { test } from 'node:test';
import { count, verifyDependencyModel } from './bench-xlsx-dependency-cone.mjs';

const layout = { groups: 2, rowsPerGroup: 2 };
const verbatim = [
	[7, 8],
	[
		[1, 7, 5, 11],
		[2, 14, 10, 12],
		[3, 24, 18, 13],
		[4, 32, 24, 14],
	],
	[15, 42, 57],
];

function workbook(rows = verbatim) {
	return {
		warnings: [],
		sheets: ['Inputs', 'Orders', 'Summary'].map((name, sheet) => ({
			name,
			rows: new Map(
				rows[sheet].map((row, index) => [
					index,
					new Map(
						[row].flat().map((value, column) => [
							column,
							{
								value,
								...(sheet === 2 || (sheet === 1 && column > 0)
									? { formula: 'observed formula' }
									: {}),
							},
						]),
					),
				]),
			),
		})),
	};
}

test('reports independently checked baseline values and all observed caches', () => {
	const checked = verifyDependencyModel(workbook(), layout);
	assert.equal(checked.grand, 57);
	assert.equal(checked.checkedCells, 21);
	assert.match(checked.modelSha256, /^[a-f0-9]{64}$/u);
});

test('requires the single edited group and the total to refresh without changing independent values', () => {
	const changed = [
		[7, 31],
		[
			[1, 7, 5, 11],
			[2, 14, 10, 12],
			[3, 93, 87, 13],
			[4, 124, 116, 14],
		],
		[15, 203, 218],
	];
	const checked = verifyDependencyModel(workbook(changed), layout, 31);
	assert.equal(checked.grand, 218);
	assert.equal(checked.formulasSha256, verifyDependencyModel(workbook(), layout).formulasSha256);
	changed[2][2] = 57;
	assert.throws(() => verifyDependencyModel(workbook(changed), layout, 31), /Summary row 3/u);
	changed[2][2] = 218;
	changed[1][0][2] = 500;
	assert.throws(
		() => verifyDependencyModel(workbook(changed), layout, 31),
		/Orders row 1 column 3/u,
	);
});

test('rejects a missing formula even if the stored value is right', () => {
	const model = workbook();
	delete model.sheets[1].rows.get(0).get(1).formula;
	assert.throws(() => verifyDependencyModel(model, layout), /formula shape/u);
});

test('bounds workload sizes with positive whole numbers', () => {
	assert.equal(count('64', '--groups', 2, 128), 64);
	for (const invalid of ['1', '129', '2.5', 'e2', 'Infinity', '0', '']) {
		assert.throws(() => count(invalid, '--groups', 2, 128), RangeError);
	}
});
