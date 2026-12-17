import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const VISIO = new URL('src/core/dist/visio/index.mjs', ROOT);
const LANES = 800;
const WARM_RUNS = 10;
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

function connector(id, x, y, path) {
	return {
		id,
		name: id,
		kind: 'connector',
		connectorRoute: 'right-angle',
		transform: [1, 0, 0, 1, x, y],
		geometry: [{ path, fill: false, stroke: true }],
		children: [],
		hidden: false,
	};
}

// Each lane has one crossing at the midpoint of both connectors. Only X placement
// changes between drawings, so every local path must be identical.
export function drawing(lanes, stacked, touchLast = false) {
	const shapes = [];
	for (let i = 0; i < lanes; i++) {
		const x = stacked ? 0 : 6 * i;
		const y = 4 * i + 2;
		shapes.push(connector('h' + i, x, y, 'M 0 0 L 4 0'));
		const touch = touchLast && i === lanes - 1;
		shapes.push(connector('v' + i, x + 2, touch ? y : y - 1, 'M 0 0 L 0 2'));
	}
	return {
		id: '0',
		name: 'Lanes',
		width: 6 * lanes,
		height: 4 * lanes,
		isBackground: false,
		layout: { lineJumpCode: 1, lineJumpStyle: 1, lineJumpFactorX: 1, lineToLineX: 0.25 },
		shapes,
		connectors: [],
	};
}

// Geometric property of the input, NOT an instrumented count of engine iterations.
export function xOverlaps(page) {
	const xs = page.shapes.filter((s) => s.id.startsWith('v')).map((s) => s.transform[4]);
	let count = 0;
	for (const shape of page.shapes) {
		if (!shape.id.startsWith('h')) continue;
		const left = shape.transform[4];
		for (const x of xs) if (left <= x && x <= left + 4) count++;
	}
	return count;
}

export function checkPaths(page, paths, arcs) {
	assert.equal(paths.size, arcs, 'Unexpected number of jumping connectors');
	for (let i = 0; i < arcs; i++) {
		const horizontal = page.shapes[2 * i];
		assert.deepEqual(
			paths.get(horizontal),
			['M 0 0 L 1.875 0 A 0.125 0.125 0 0 0 2.125 0 L 4 0'],
			horizontal.id,
		);
	}
}

async function main() {
	const { visioLineJumpPaths } = await import(VISIO.href);
	const cases = ['stacked', 'spaced'].map((name) => {
		const stacked = name === 'stacked';
		const page = drawing(LANES, stacked);
		const pairs = xOverlaps(page);
		assert.equal(pairs, stacked ? LANES * LANES : LANES);
		return { name, page, pairs, first: [], warm: [] };
	});
	for (let pass = 0; pass <= WARM_RUNS; pass++) {
		for (const item of pass % 2 ? [...cases].reverse() : cases) {
			const paths = await time(() => visioLineJumpPaths(item.page), pass ? item.warm : item.first);
			checkPaths(item.page, paths, LANES);
		}
	}
	const evidence = {};
	const first = {};
	const warm = {};
	for (const { name, page, pairs, first: initial, warm: samples } of cases) {
		const control = drawing(LANES, name === 'stacked', true);
		const paths = visioLineJumpPaths(control);
		checkPaths(control, paths, LANES - 1);
		evidence[name] = {
			inputSha256: sha256(JSON.stringify(page)),
			connectors: page.shapes.length,
			xOverlapPairs: pairs,
			arcs: LANES,
			endpointControlArcs: paths.size,
		};
		first[name] = initial;
		warm[name] = samples;
	}
	console.log(
		JSON.stringify(
			{
				benchmark: 'visio-line-jump-lanes-v1',
				revision: execFileSync('git', ['rev-parse', 'HEAD'], {
					cwd: ROOT,
					encoding: 'utf8',
				}).trim(),
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					visioEntrySha256: sha256(readFileSync(VISIO)),
				},
				lanes: LANES,
				warmRuns: WARM_RUNS,
				evidence,
				timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
