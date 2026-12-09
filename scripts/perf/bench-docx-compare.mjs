import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { makeDispatchDocument, verifyDispatchDocument } from './bench-docx-open-edit-save.mjs';
import { summarizeTimings, time } from './benchmark-timing.mjs';

// After bun run build: node scripts/perf/bench-docx-compare.mjs --paragraphs=1200 --runs=9
// Times the public DOCX comparison, including its own package read/write, not UI or desktop Word.
const ROOT = new URL('../../', import.meta.url);
const DOCX = new URL('src/core/dist/docx/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const MAIN = 'word/document.xml';
const AUTHOR = 'Dispatch reviewer';
const DATE = '2000-01-01T12:00:00Z';
const sha256 = (value) => createHash('sha256').update(value).digest('hex');

export function assertComparison(delta, changed) {
	assert.deepEqual(delta.summary, { insertions: 1, deletions: 1, formatChanges: 0 });
	assert.deepEqual(delta.warnings, [], 'Comparison emitted a warning');
	assert.ok(
		delta.notCompared.every((part) => part === 'moves'),
		'The fixture has no unsupported changes',
	);
	assert.deepEqual(changed, [
		{ kind: 'delete', text: 'pending' },
		{ kind: 'insert', text: 'confirmed' },
	]);
}

export function normalizeBodyRuns(model) {
	// Accepted and rejected edits can split runs at change boundaries. Verify rendered text/bold,
	// not how many equally formatted runs the writer happens to use.
	const blocks = model.blocks.map((block) => {
		if (block.type !== 'paragraph') return block;
		const runs = [];
		for (const run of block.runs) {
			if (!run.text) continue;
			const bold = run.bold === true;
			const previous = runs.at(-1);
			if (previous?.bold === bold) previous.text += run.text;
			else runs.push({ text: run.text, bold });
		}
		return { ...block, runs };
	});
	return { ...model, blocks };
}

function reviewEvidence(docx, model) {
	const revisions = docx.listRevisions(model);
	assert.equal(revisions.length, 2, 'Unexpected revisions in the persisted package');
	assert.ok(revisions.every((revision) => revision.author === AUTHOR && revision.date === DATE));
	assert.equal(new Set(revisions.map((revision) => revision.id)).size, 2);
	return docx.revisionSpans(model).filter((span) => span.kind !== 'unchanged');
}

export function makeComparisonFixture(writeZip, paragraphs) {
	const original = makeDispatchDocument(writeZip, paragraphs);
	const revised = makeDispatchDocument((base, updates) => {
		// Use the same fixture parts. Saving an edited model can also normalize section defaults,
		// which would turn this into both a formatting change and a text change.
		const xml = updates.get(MAIN);
		const target = Math.floor(paragraphs / 2) + 1;
		const prefix = 'Dispatch record ' + target + ': </w:t></w:r><w:r><w:rPr><w:b/></w:rPr>';
		const before = prefix + '<w:t>Customer window pending.</w:t>';
		const after = prefix + '<w:t>Customer window confirmed.</w:t>';
		assert.notEqual(xml.indexOf(before), -1, 'Fixture no longer has the expected original text');
		assert.equal(xml.indexOf(before), xml.lastIndexOf(before), 'The fixture target is ambiguous');
		return writeZip(base, new Map(updates).set(MAIN, xml.replace(before, after)));
	}, paragraphs);
	return { original, revised };
}

function partDigest(opc, bytes) {
	const archive = opc.indexZipArchive(bytes);
	const entry = archive?.entries.get(MAIN);
	assert.ok(entry, 'The compared DOCX is missing its main XML part');
	return sha256(opc.inflateZipEntry(entry, { verifyCrc: true }));
}

export async function benchmarkDocxCompare(docx, opc, paragraphs, runs) {
	const { original, revised } = makeComparisonFixture(opc.writeZipIncrementalSync, paragraphs);
	const originalLoaded = await docx.loadDocx(original);
	const originalModel = verifyDispatchDocument(originalLoaded.model, paragraphs);
	const revisedModel = verifyDispatchDocument(
		(await docx.loadDocx(revised)).model,
		paragraphs,
		true,
	);
	assert.notEqual(revisedModel, originalModel);
	const first = { compare: [] };
	const repeated = { compare: [] };
	let verified;
	for (let i = 0; i <= runs; i++) {
		const timings = i === 0 ? first : repeated;
		const result = await time(
			() => docx.compareDocuments(original, revised, { author: AUTHOR, date: DATE }),
			timings.compare,
		);
		// Independently parse the returned bytes, then check both resolution paths and the full
		// document and unchanged stories. None of this verification is included in the timing.
		const tracked = (await docx.loadDocx(result.bytes)).model;
		const changed = reviewEvidence(docx, tracked);
		assertComparison(result, changed);
		assert.deepEqual(reviewEvidence(docx, result.model), changed);
		const accepted = docx.acceptAllRevisions(tracked);
		const rejected = docx.rejectAllRevisions(tracked);
		assert.deepEqual(docx.listRevisions(accepted), []);
		assert.deepEqual(docx.listRevisions(rejected), []);
		const acceptedSha256 = verifyDispatchDocument(normalizeBodyRuns(accepted), paragraphs, true);
		const rejectedSha256 = verifyDispatchDocument(normalizeBodyRuns(rejected), paragraphs);
		assert.equal(acceptedSha256, revisedModel);
		assert.equal(rejectedSha256, originalModel);
		const proof = {
			changes: changed,
			trackedDocumentXmlSha256: partDigest(opc, result.bytes),
			acceptedModelSha256: acceptedSha256,
			rejectedModelSha256: rejectedSha256,
		};
		if (verified) assert.deepEqual(proof, verified, 'The revision evidence changed across samples');
		verified = proof;
	}
	return {
		fixture: {
			paragraphs,
			original: { bytes: original.byteLength, sha256: sha256(original) },
			revised: { bytes: revised.byteLength, sha256: sha256(revised) },
		},
		verified,
		timing: { firstPass: summarizeTimings(first), repeated: summarizeTimings(repeated) },
	};
}

function count(value, name, min, max) {
	const n = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(n) || n < min || n > max)
		throw new RangeError(name + ' must be an integer between ' + min + ' and ' + max);
	return n;
}

async function main() {
	const { values } = parseArgs({
		options: {
			paragraphs: { type: 'string', default: '1200' },
			runs: { type: 'string', default: '9' },
		},
	});
	const paragraphs = count(values.paragraphs, '--paragraphs', 2, 3000);
	const runs = count(values.runs, '--runs', 1, 30);
	const [docx, opc] = await Promise.all([import(DOCX.href), import(OPC.href)]);
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const result = await benchmarkDocxCompare(docx, opc, paragraphs, runs);
	console.log(
		JSON.stringify(
			{
				benchmark: 'docx-compare-single-word-v1',
				revision,
				runs,
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					docxEntrySha256: sha256(readFileSync(DOCX)),
					opcEntrySha256: sha256(readFileSync(OPC)),
				},
				...result,
			},
			null,
			2,
		),
	);
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) await main();
