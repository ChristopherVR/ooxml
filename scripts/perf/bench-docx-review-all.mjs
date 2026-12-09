import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';

import { summarizeTimings, time } from './benchmark-timing.mjs';
import { normalizeBodyRuns } from './bench-docx-compare.mjs';
import { makeDispatchDocument } from './bench-docx-open-edit-save.mjs';

const ROOT = new URL('../../', import.meta.url);
const DOCX = new URL('src/core/dist/docx/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const MAIN = 'word/document.xml';
const PENDING = 'Customer window pending.';
const CONFIRMED = 'Customer window confirmed.';
const STATUS = '<w:r><w:rPr><w:b/></w:rPr><w:t>' + PENDING + '</w:t></w:r>';
const AUTHOR = 'Dispatch reviewer';
const DATE = '2000-01-01T12:00:00Z';
const edits = (index) => index % 2 === 0;
const sha256 = (value) => createHash('sha256').update(value).digest('hex');

export function makeDenseReviewFixture(writeZip, paragraphs) {
	return makeDispatchDocument((base, updates) => {
		let matches = 0;
		const main = updates.get(MAIN).replaceAll(STATUS, () => {
			const index = matches++;
			if (!edits(index)) return STATUS;
			const attrs = ' w:author="' + AUTHOR + '" w:date="' + DATE + '"';
			return (
				'<w:del w:id="' +
				(index + 1) +
				'"' +
				attrs +
				'><w:r><w:rPr><w:b/></w:rPr><w:delText>' +
				PENDING +
				'</w:delText></w:r></w:del>' +
				'<w:ins w:id="' +
				(index + 2) +
				'"' +
				attrs +
				'><w:r><w:rPr><w:b/></w:rPr><w:t>' +
				CONFIRMED +
				'</w:t></w:r></w:ins>'
			);
		});
		assert.equal(matches, paragraphs, 'The fixture did not author every dispatch row');
		updates.set(MAIN, main);
		return writeZip(base, updates);
	}, paragraphs);
}

export function verifyReviewInput(docx, model, paragraphs) {
	const revisions = docx.listRevisions(model);
	assert.equal(revisions.length, 2 * Math.ceil(paragraphs / 2), 'Tracked pair count changed');
	assert.equal(new Set(revisions.map((revision) => revision.id)).size, revisions.length);
	assert.ok(
		revisions.every((revision) => revision.author === AUTHOR && revision.date === DATE),
		'Tracked author or date changed',
	);
	return revisions.length;
}

export function verifyReviewedBody(model, paragraphs, decision) {
	const { blocks } = normalizeBodyRuns(model);
	assert.equal(blocks.length, paragraphs + 1);
	const table = blocks.at(-1);
	assert.equal(table?.type, 'table');
	assert.equal(table.rows.length, 4);
	const summary = table.rows.map((row, rowIndex) => {
		assert.equal(row.length, 3);
		return row.map((cell, columnIndex) => {
			assert.equal(cell.paragraphs.length, 1);
			const value = cell.paragraphs[0].runs.map((run) => run.text).join('');
			assert.equal(value, 'Summary ' + (rowIndex + 1) + '.' + (columnIndex + 1));
			return value;
		});
	});
	const expectedStatus = (index) => (decision === 'accept' && edits(index) ? CONFIRMED : PENDING);
	for (const [index, block] of blocks.slice(0, paragraphs).entries()) {
		assert.equal(block.type, 'paragraph');
		assert.deepEqual(
			block.runs,
			[
				{ text: 'Dispatch record ' + (index + 1) + ': ', bold: false },
				{ text: expectedStatus(index), bold: true },
			],
			`${decision} changed text or formatting in dispatch record ${index + 1}`,
		);
	}
	const body = blocks.slice(0, paragraphs).map((block) => block.runs);
	return sha256(JSON.stringify({ body, summary }));
}

function packageParts(opc, bytes) {
	const archive = opc.indexZipArchive(bytes);
	assert.ok(archive, 'DOCX could not be opened');
	return Object.fromEntries(
		[...archive.entries]
			.sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
			.map(([name, entry]) => [name, sha256(opc.inflateZipEntry(entry, { verifyCrc: true }))]),
	);
}

export function verifyPackageParts(before, after) {
	assert.deepEqual(Object.keys(after), Object.keys(before), 'DOCX package part list changed');
	assert.notEqual(after[MAIN], before[MAIN], 'The review did not persist any main-part change');
	for (const [name, digest] of Object.entries(before)) {
		if (name !== MAIN) assert.equal(after[name], digest, 'Unrelated part changed: ' + name);
	}
	return after[MAIN];
}

const stages = () => ({ accept: [], acceptSave: [], reject: [], rejectSave: [] });

export async function benchmarkReview(docx, opc, paragraphs, runs) {
	const fixture = makeDenseReviewFixture(opc.writeZipIncrementalSync, paragraphs);
	const before = packageParts(opc, fixture);
	const first = stages();
	const repeated = stages();
	const decisions = { accept: docx.acceptAllRevisions, reject: docx.rejectAllRevisions };
	let proof;
	for (let run = 0; run <= runs; run++) {
		const loaded = await docx.loadDocx(fixture);
		const revisions = verifyReviewInput(docx, loaded.model, paragraphs);
		const measured = run === 0 ? first : repeated;
		const order = run % 2 === 0 ? ['accept', 'reject'] : ['reject', 'accept'];
		const output = { inputRevisions: revisions };
		for (const decision of order) {
			const outcome = await time(() => decisions[decision](loaded.model), measured[decision]);
			const saved = await time(() => loaded.save(outcome), measured[decision + 'Save']);
			const reopened = (await docx.loadDocx(saved)).model;
			assert.deepEqual(docx.listRevisions(reopened), [], 'Persisted review still has revisions');
			const modelSha256 = verifyReviewedBody(reopened, paragraphs, decision);
			assert.equal(verifyReviewedBody(outcome, paragraphs, decision), modelSha256);
			output[decision] = {
				outputBytes: saved.byteLength,
				modelSha256,
				mainPartSha256: verifyPackageParts(before, packageParts(opc, saved)),
			};
		}
		verifyReviewInput(docx, loaded.model, paragraphs);
		assert.notEqual(output.accept.modelSha256, output.reject.modelSha256);
		if (proof) assert.deepEqual(output, proof, 'Review evidence changed on repeated runs');
		proof = output;
	}
	return {
		paragraphs,
		inputBytes: fixture.byteLength,
		inputSha256: sha256(fixture),
		untouchedParts: Object.keys(before).length - 1,
		proof,
		timing: { firstAfterOpen: summarizeTimings(first), repeated: summarizeTimings(repeated) },
	};
}

async function main() {
	const { values } = parseArgs({
		options: { runs: { type: 'string', default: '5' }, paragraphs: { type: 'string' } },
	});
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const requested = values.paragraphs;
	const counts = requested === undefined ? [120, 600] : requested.split(',').map(Number);
	if (
		(requested !== undefined && !/^[1-9]\d*(?:,[1-9]\d*)*$/u.test(requested)) ||
		counts.length > 4 ||
		counts.some((count) => count > 2400)
	)
		throw new RangeError('--paragraphs takes up to four integer sizes from 1 to 2400');
	const docx = await import(DOCX.href);
	const opc = await import(OPC.href);
	const workloads = [];
	for (const paragraphs of counts) {
		workloads.push(await benchmarkReview(docx, opc, paragraphs, runs));
	}
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	console.log(
		JSON.stringify(
			{
				benchmark: 'docx-review-all-v1',
				revision,
				runs,
				environment: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					architecture: process.arch,
					cpu: cpus()[0]?.model,
					parallelism: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					docxSha256: sha256(readFileSync(DOCX)),
					opcSha256: sha256(readFileSync(OPC)),
				},
				workloads,
			},
			null,
			2,
		),
	);
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) await main();
