import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import JSZip from 'jszip';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const VISIO = new URL('src/core/dist/visio/index.mjs', ROOT);
const PAGE = '0';
const SET = '1';
const KEY = 'Asset';
const NOW = new Date('2000-01-01T12:00:00Z');
const COLUMNS = [
	{ name: KEY, label: 'Asset code', type: 'string' },
	{ name: 'Power', label: 'Power (W)', type: 'number' },
	{ name: 'State', label: 'Monitoring state', type: 'string' },
];
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export function inventory(rowCount, linkCount) {
	const rows = Array.from({ length: rowCount }, (_, index) => [
		'Device-' + String(index + 1).padStart(4, '0'),
		String(25 + (index % 100)),
		'Installed',
	]);
	const links = rows.slice(0, linkCount).map((_, index) => ({
		shapeId: String(index + 1),
		rowId: String(index + 1),
	}));
	const removed = new Set(links.filter((_, index) => index % 11 === 0).map(({ rowId }) => rowId));
	const remaining = rows
		.filter((_, index) => !removed.has(String(index + 1)))
		.reverse()
		.map(([key, power]) => [key, String(Number(power) + 7), 'Verified & active']);
	const added = Array.from({ length: removed.size }, (_, index) => [
		'New-' + String(index + 1).padStart(4, '0'),
		'50',
		'À installer',
	]);
	return { rows, links, removed, refreshed: [...remaining, ...added] };
}

async function makeDrawing(visio, fixture) {
	const blank = await visio.createVsdx({ width: 40, height: 20 });
	const shapes = fixture.links.map(({ shapeId }, index) => ({
		type: 'create-rectangle',
		pageId: PAGE,
		shapeId,
		x: 1 + (index % 20) * 1.8,
		y: 1 + Math.floor(index / 20) * 1.1,
		width: 1.4,
		height: 0.6,
	}));
	const drawing = await visio.editVsdx(blank, shapes, { now: NOW });
	const linked = await visio.editVsdx(
		drawing.bytes,
		[
			{
				type: 'import-data-recordset',
				pageId: PAGE,
				name: 'Device inventory',
				columns: COLUMNS,
				rows: fixture.rows,
				primaryKey: KEY,
			},
			{ type: 'link-data-rows', pageId: PAGE, recordsetId: SET, links: fixture.links },
		],
		{ now: NOW },
	);
	return linked.bytes;
}

export function verifyRefreshedDrawing(drawing, fixture) {
	assert.equal(drawing.pages.length, 1, 'Unexpected drawing pages');
	const page = drawing.pages[0];
	assert.equal(page.id, PAGE);
	assert.equal(page.shapes.length, fixture.links.length, 'Shape inventory changed');
	assert.equal(drawing.dataRecordsets.length, 1, 'Unexpected recordsets');
	const set = drawing.dataRecordsets[0];
	assert.equal(set.id, SET);
	assert.equal(set.primaryKey, KEY);
	assert.deepEqual(set.columns, COLUMNS);
	assert.deepEqual(
		set.rows.map((row) => row.values),
		fixture.refreshed,
		'Wrong row order or saved values',
	);
	const locations = new Map(fixture.refreshed.map((row, index) => [row[0], index]));
	const shapes = new Map(page.shapes.map((shape) => [shape.id, shape]));
	const expectedLinks = [];
	for (const { shapeId, rowId } of fixture.links) {
		const old = fixture.rows[Number(rowId) - 1];
		const offset = locations.get(old[0]);
		const values = offset === undefined ? old : fixture.refreshed[offset];
		const linked = offset !== undefined;
		if (linked) expectedLinks.push({ shapeId, pageId: PAGE, rowId: String(offset + 1) });
		assert.deepEqual(
			shapes.get(shapeId)?.shapeData?.map(({ value, dataLinked }) => [value, Boolean(dataLinked)]),
			[
				[values[0], linked],
				[Number(values[1]), linked],
				[values[2], linked],
			],
			'Wrong linked or retained values on shape ' + shapeId,
		);
	}
	assert.deepEqual(set.links, expectedLinks, 'Saved links no longer follow the asset key');
	return { linked: set.links.length, unlinked: fixture.links.length - set.links.length };
}

export async function verifiedZipChanges(input, saved, changedParts) {
	const output = await JSZip.loadAsync(saved, { checkCRC32: true });
	assert.deepEqual(Object.keys(input.files).sort(), Object.keys(output.files).sort());
	const changed = new Set(changedParts);
	let retainedParts = 0;
	for (const [name, previous] of Object.entries(input.files)) {
		if (previous.dir) continue;
		const before = await previous.async('nodebuffer');
		const after = await output.files[name].async('nodebuffer');
		assert.equal(!before.equals(after), changed.has(name), 'Wrong ZIP member change: ' + name);
		if (!changed.has(name)) retainedParts++;
	}
	return retainedParts;
}

const timingSet = () => ({ preview: [], refreshAndSave: [], reopen: [] });

async function benchmark(visio, fixture, runs) {
	const seed = await makeDrawing(visio, fixture);
	const initial = await visio.parseVsdx(seed);
	const originalArchive = await JSZip.loadAsync(seed, { checkCRC32: true });
	const set = initial.dataRecordsets?.[0];
	assert.equal(set?.id, SET);
	assert.equal(set?.primaryKey, KEY);
	assert.equal(set?.links.length, fixture.links.length);
	assert.deepEqual(
		set.rows.map((row) => row.values),
		fixture.rows,
	);
	const first = timingSet();
	const warm = timingSet();
	let evidence;
	for (let index = 0; index <= runs; index++) {
		const timing = index ? warm : first;
		const preview = await time(
			() => visio.visioRefreshReport(set, COLUMNS, fixture.refreshed),
			timing.preview,
		);
		assert.equal(preview.key, KEY);
		assert.equal(preview.keyMissing, false);
		assert.equal(preview.matched, fixture.links.length - fixture.removed.size);
		assert.equal(preview.added, fixture.removed.size);
		assert.deepEqual(
			preview.unmatched,
			fixture.links
				.filter(({ rowId }) => fixture.removed.has(rowId))
				.map((link) => ({ ...link, pageId: PAGE })),
		);
		const saved = await time(
			() =>
				visio.editVsdx(
					seed,
					[
						{
							type: 'refresh-data-recordset',
							pageId: PAGE,
							recordsetId: SET,
							columns: COLUMNS,
							rows: fixture.refreshed,
						},
					],
					{ now: NOW },
				),
			timing.refreshAndSave,
		);
		const changedParts = [...saved.changedParts].sort();
		assert.deepEqual(changedParts, [
			'visio/data/data1.xml',
			'visio/data/recordsets.xml',
			'visio/pages/page1.xml',
		]);
		const reopened = await time(() => visio.parseVsdx(saved.bytes), timing.reopen);
		const proof = {
			rows: fixture.refreshed.length,
			...verifyRefreshedDrawing(reopened, fixture),
			added: preview.added,
			changedParts,
			retainedParts: await verifiedZipChanges(originalArchive, saved.bytes, changedParts),
			savedBytes: saved.bytes.length,
			savedSha256: sha256(saved.bytes),
		};
		if (evidence) assert.deepEqual(proof, evidence, 'Simulated refresh was not repeatable');
		evidence = proof;
	}
	return {
		seedSha256: sha256(seed),
		firstPasses: 1,
		warmRuns: runs,
		evidence,
		timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
	};
}

async function main() {
	const { values } = parseArgs({
		options: {
			fixture: { type: 'string', default: 'large' },
			runs: { type: 'string', default: '5' },
		},
	});
	const profile = { small: [48, 12], large: [480, 120] }[values.fixture];
	if (!Array.isArray(profile)) throw new RangeError('--fixture must be small or large');
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 20)
		throw new RangeError('--runs must be an integer between 1 and 20');
	const visio = await import(VISIO.href);
	const report = {
		benchmark: 'visio-keyed-inventory-refresh-v1',
		revision: execFileSync('git', ['rev-parse', 'HEAD'], { cwd: ROOT, encoding: 'utf8' }).trim(),
		metadata: {
			node: process.version,
			zlib: process.versions.zlib,
			platform: process.platform,
			osRelease: release(),
			arch: process.arch,
			cpu: cpus()[0]?.model.trim(),
			logicalCpus: availableParallelism(),
			lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
			visioEntrySha256: sha256(readFileSync(VISIO)),
		},
		...(await benchmark(visio, inventory(...profile), runs)),
	};
	console.log(JSON.stringify(report, null, 2));
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
