import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { verifyScenario } from './bench-xlsx-financial-scenarios.mjs';

const script = fileURLToPath(new URL('./bench-xlsx-financial-scenarios.mjs', import.meta.url));
const base = new Map();
function row(sheet, addresses, values) {
	for (let i = 0; i < addresses.length; i++)
		base.set(`${sheet}!${addresses[i]}`, { formula: 'fixture', value: values[i] });
}
row('Assumptions', ['E18', 'F18', 'G18', 'H18', 'I18'], [1, 2, 2, 2, 2]);
row(
	'Revenue',
	['G25', 'J25', 'M25', 'P25', 'S25'],
	[28118647.542, 32651426.535366792, 38185670.893884495, 44144190.39252145, 50549607.16325602],
);
row(
	'Costs',
	['E10', 'F10', 'G10', 'H10', 'I10'],
	[956034.0164280001, 1110148.502202471, 1298312.810392073, 1500902.4733457293, 1718686.6435507047],
);
row(
	'Income statement',
	['E31', 'F31', 'G31', 'H31', 'I31'],
	[2883848.4825241803, 3569997.622154729, 4563196.877115756, 5768174.456789263, 7059371.783282682],
);
row(
	'Balance sheet',
	['E14', 'F14', 'G14', 'H14', 'I14'],
	[
		12895024.609579371, 15891509.778980833, 17908571.461618222, 20540729.26928725,
		23828784.394424148,
	],
);
row('Balance sheet', ['E27', 'F27', 'G27', 'H27', 'I27'], [0, 0, 0, 0, 0]);
row(
	'Cash flow',
	['E30', 'F30', 'G30', 'H30', 'I30'],
	[3465387.2876695646, 4548618.532613435, 6615699.1296132235, 9992712.40735085, 14126065.922499591],
);
row(
	'Dashboard',
	['E17', 'F17', 'G17', 'H17', 'I17'],
	[5335445.110204, 6678012.921944246, 8293278.970957264, 10038628.119504053, 11908633.782688987],
);
base.set('Assumptions!D8', { value: 'Base' });

const read = (cells) => (sheet, address) => cells.get(`${sheet}!${address}`);
const override = (key, value) => read(new Map(base).set(key, value));

test('requires the observed spreadsheet results at native Excel cent precision', () => {
	const result = verifyScenario(read(base), 'Base');
	assert.equal(result.cells, 40);
	assert.match(result.sha256, /^[0-9a-f]{64}$/u);
	assert.equal(
		verifyScenario(
			override('Revenue!G25', { formula: 'fixture', value: 28118647.54200001 }),
			'Base',
		).sha256,
		result.sha256,
	);
	assert.throws(
		() =>
			verifyScenario(override('Revenue!G25', { formula: 'fixture', value: 28118647.532 }), 'Base'),
		/Excel reference mismatch at Base: Revenue!G25/u,
	);
	assert.throws(
		() => verifyScenario(override('Assumptions!E18', { formula: 'fixture', value: 1.2 }), 'Base'),
		/Excel reference mismatch at Base: Assumptions!E18/u,
	);
	assert.throws(() => verifyScenario(read(base), 'Expansion'), /scenario input changed/u);
});

test('fails when reopening loses a formula or its cached result', () => {
	assert.throws(
		() => verifyScenario(override('Dashboard!I17', { value: 11908633.782688987 }), 'Base'),
		/Missing formula at Base: Dashboard!I17/u,
	);
	assert.throws(
		() => verifyScenario(override('Dashboard!I17', { formula: 'fixture', value: null }), 'Base'),
		/Missing numeric result at Base: Dashboard!I17/u,
	);
});

test('rejects invalid sample counts before loading built packages', () => {
	for (const value of ['0', '31', '1e1']) {
		const result = spawnSync(process.execPath, [script, '--runs', value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /--runs must be an integer/u);
	}
});
