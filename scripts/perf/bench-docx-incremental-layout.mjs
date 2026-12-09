import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';
import {
	editDispatchStatus,
	makeDispatchDocument,
	verifyDispatchDocument,
} from './bench-docx-open-edit-save.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRIES = {
	docx: new URL('src/core/dist/docx/index.mjs', ROOT),
	layout: new URL('src/core/dist/docx/layout/index.mjs', ROOT),
	opc: new URL('src/core/dist/opc/index.mjs', ROOT),
};
const FIXTURES = { small: 120, large: 2_400 };
const sha256 = (data) => createHash('sha256').update(data).digest('hex');

function paragraphText(layout) {
	return layout.pages.flatMap((page) =>
		page.columns.flatMap((column) =>
			column.blocks
				.filter((block) => block.kind === 'paragraph')
				.map((block) =>
					block.lines.map((line) => line.fragments.map((run) => run.text).join('')).join(''),
				),
		),
	);
}

/** Verify actual paginator output, edit propagation, and the public session's work counters. */
export function verifyPagination({
	count,
	before,
	fullBefore,
	edited,
	fullEdited,
	repeated,
	initial,
	edit,
	idle,
}) {
	assert.deepEqual(before, fullBefore, 'Initial pagination differs from a full pass');
	assert.deepEqual(edited, fullEdited, 'Edited pagination differs from a full pass');
	assert.deepEqual(repeated, edited, 'An unchanged pass produced different layout');
	assert.ok(edited.pages.length > 1, 'The fixture did not paginate across multiple pages');
	const prior = paragraphText(before);
	const updated = paragraphText(edited);
	assert.equal(prior.length, count, 'Initial body paragraph count changed');
	assert.equal(updated.length, count, 'Edited body paragraph count changed');
	const at = Math.floor(count / 2);
	const prefix = 'Dispatch record ' + (at + 1) + ': Customer window ';
	assert.equal(prior[at], prefix + 'pending.', 'Initial line text was not the expected fixture');
	assert.equal(updated[at], prefix + 'confirmed.', 'The edited text did not reach the layout');
	assert.deepEqual(
		updated.filter((_, index) => index !== at),
		prior.filter((_, index) => index !== at),
		'Unedited paragraphs changed',
	);
	assert.equal(initial?.mode, 'full');
	assert.equal(initial.placed, count + 1, 'Initial placement missed body blocks or the table');
	assert.equal(edit?.mode, 'incremental', 'The fixture did not take the incremental path');
	assert.ok(edit.placed > 0 && edit.placed < initial.placed, 'The edit did not reuse layout work');
	assert.ok(edit.fromPage > 0 && edit.fromPage < edited.pages.length, 'No untouched prefix page');
	assert.equal(idle?.mode, 'unchanged');
	assert.equal(idle.placed, 0, 'An unchanged pass replaced blocks');
	const sharedPages = edited.pages.filter((page, index) => page === before.pages[index]).length;
	assert.ok(sharedPages > 0 && sharedPages < edited.pages.length, 'No real edited-page reuse');
	assert.ok(
		repeated.pages.every((page, index) => page === edited.pages[index]),
		'Idle page reuse',
	);
	return {
		initial,
		edit,
		idle,
		sharedPages,
		pages: edited.pages.length,
		initialLayoutSha256: sha256(JSON.stringify(before)),
		editedLayoutSha256: sha256(JSON.stringify(edited)),
	};
}

const samples = () => ({ fullEdit: [], incrementalEdit: [], unchanged: [] });

async function benchmark(docx, opc, layout, count, runs) {
	const bytes = makeDispatchDocument(opc.writeZipIncrementalSync, count);
	const { model } = await docx.loadDocx(bytes);
	const editedModel = editDispatchStatus(model, count);
	const initialModelSha256 = verifyDispatchDocument(model, count);
	const editedModelSha256 = verifyDispatchDocument(editedModel, count, true);
	const fixedReviewTime = { now: new Date('2026-01-01T00:00:00Z') };
	const first = samples();
	const repeated = samples();
	let verification;

	for (let index = 0; index <= runs; index++) {
		const timing = index === 0 ? first : repeated;
		const full = layout.createLayoutSession(layout.createFakeMeasurer());
		const incremental = layout.createLayoutSession(layout.createFakeMeasurer(), {
			incremental: true,
		});
		const fullBefore = full.layoutDocumentModel(model, fixedReviewTime);
		const before = incremental.layoutDocumentModel(model, fixedReviewTime);
		const initial = incremental.lastPass();
		const takeFull = () =>
			time(() => full.layoutDocumentModel(editedModel, fixedReviewTime), timing.fullEdit);
		const takeIncremental = () =>
			time(
				() => incremental.layoutDocumentModel(editedModel, fixedReviewTime),
				timing.incrementalEdit,
			);
		// Alternate measurement order so the same variant is not always first.
		let edited;
		let fullEdited;
		if (index % 2 === 0) {
			fullEdited = await takeFull();
			edited = await takeIncremental();
		} else {
			edited = await takeIncremental();
			fullEdited = await takeFull();
		}
		const edit = incremental.lastPass();
		const same = await time(
			() => incremental.layoutDocumentModel(editedModel, fixedReviewTime),
			timing.unchanged,
		);
		const observed = verifyPagination({
			count,
			before,
			fullBefore,
			edited,
			fullEdited,
			repeated: same,
			initial,
			edit,
			idle: incremental.lastPass(),
		});
		if (verification)
			assert.deepEqual(observed, verification, 'Pagination changed between samples');
		verification = observed;
	}
	return {
		paragraphs: count,
		inputBytes: bytes.byteLength,
		inputSha256: sha256(bytes),
		initialModelSha256,
		editedModelSha256,
		verification,
		timing: { firstMeasured: summarizeTimings(first), repeated: summarizeTimings(repeated) },
	};
}

async function main() {
	const { values } = parseArgs({
		options: {
			fixture: { type: 'string', default: 'both' },
			runs: { type: 'string', default: '5' },
		},
	});
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	if (values.fixture !== 'both' && !Object.hasOwn(FIXTURES, values.fixture))
		throw new RangeError('--fixture must be small, large, or both');
	const { docx, layout, opc } = Object.fromEntries(
		await Promise.all(
			Object.entries(ENTRIES).map(async ([name, entry]) => [name, await import(entry.href)]),
		),
	);
	const checks = values.fixture === 'both' ? Object.values(FIXTURES) : [FIXTURES[values.fixture]];
	const observations = [];
	for (const count of checks) observations.push(await benchmark(docx, opc, layout, count, runs));
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const metadata = {
		node: process.version,
		platform: process.platform,
		osRelease: release(),
		arch: process.arch,
		cpu: cpus()[0]?.model.trim(),
		logicalCpus: availableParallelism(),
		lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
		entriesSha256: Object.fromEntries(
			Object.entries(ENTRIES).map(([name, entry]) => [name, sha256(readFileSync(entry))]),
		),
	};
	console.log(
		JSON.stringify(
			{ benchmark: 'docx-incremental-layout-v1', revision, metadata, runs, observations },
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
