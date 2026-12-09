import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

// After bun run build: node scripts/perf/bench-docx-open-edit-save.mjs --runs=5
// Models the packaged Word codec, not UI rendering, typing latency, or desktop Word.
const ROOT = new URL('../../', import.meta.url);
const DOCX = new URL('src/core/dist/docx/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const MAIN = 'word/document.xml';
const WORD = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const HEADER = 'Dispatch review';
const sha256 = (data) => createHash('sha256').update(data).digest('hex');

const editAt = (count) => Math.floor(count / 2);
const paragraphParts = (index, updated = false) => [
	'Dispatch record ' + (index + 1) + ': ',
	updated ? 'Customer window confirmed.' : 'Customer window pending.',
];
const cellText = (row, column) => 'Summary ' + (row + 1) + '.' + (column + 1);

function paragraph(text) {
	return '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>';
}

export function makeDispatchDocument(writeZip, count) {
	const body = Array.from({ length: count }, (_, index) => {
		const [prefix, status] = paragraphParts(index);
		return (
			'<w:p><w:r><w:t xml:space="preserve">' +
			prefix +
			'</w:t></w:r>' +
			'<w:r><w:rPr><w:b/></w:rPr><w:t>' +
			status +
			'</w:t></w:r></w:p>'
		);
	}).join('');
	const rows = Array.from(
		{ length: 4 },
		(_, row) =>
			'<w:tr>' +
			Array.from(
				{ length: 3 },
				(_, column) => '<w:tc>' + paragraph(cellText(row, column)) + '</w:tc>',
			).join('') +
			'</w:tr>',
	).join('');
	return writeZip(
		null,
		new Map([
			[
				'[Content_Types].xml',
				'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
					'<Default Extension="xml" ContentType="application/xml"/>' +
					'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
					'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
					'<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
					'</Types>',
			],
			[
				'_rels/.rels',
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
					'<Relationship Id="rId1" Type="' +
					REL +
					'/officeDocument" Target="word/document.xml"/></Relationships>',
			],
			[
				'word/_rels/document.xml.rels',
				'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
					'<Relationship Id="rId1" Type="' +
					REL +
					'/header" Target="header1.xml"/></Relationships>',
			],
			['word/header1.xml', '<w:hdr xmlns:w="' + WORD + '">' + paragraph(HEADER) + '</w:hdr>'],
			[
				MAIN,
				'<w:document xmlns:w="' +
					WORD +
					'" xmlns:r="' +
					REL +
					'"><w:body>' +
					body +
					'<w:tbl><w:tblGrid><w:gridCol w:w="2520"/><w:gridCol w:w="2520"/><w:gridCol w:w="2520"/></w:tblGrid>' +
					rows +
					'</w:tbl>' +
					'<w:sectPr><w:headerReference w:type="default" r:id="rId1"/>' +
					'<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>' +
					'</w:sectPr></w:body></w:document>',
			],
		]),
	);
}

export function editDispatchStatus(model, count) {
	const index = editAt(count);
	const block = model.blocks[index];
	assert.equal(block?.type, 'paragraph', 'Selected an unexpected block');
	assert.equal(block.runs[1]?.text, paragraphParts(index)[1], 'The selected status changed');
	const blocks = model.blocks.slice();
	const runs = block.runs.slice();
	runs[1] = { ...runs[1], text: paragraphParts(index, true)[1] };
	blocks[index] = { ...block, runs };
	return { ...model, blocks };
}

const runProof = (paragraph) => paragraph.runs.map((run) => [run.text, run.bold === true]);

export function verifyDispatchDocument(model, count, edited = false) {
	assert.equal(model.blocks.length, count + 1, 'Body block count changed');
	const body = model.blocks.slice(0, count).map((block, index) => {
		assert.equal(block.type, 'paragraph', 'A body paragraph was lost or reordered');
		const proof = runProof(block);
		const [prefix, status] = paragraphParts(index, edited && index === editAt(count));
		assert.deepEqual(
			proof,
			[
				[prefix, false],
				[status, true],
			],
			'Text or direct formatting changed in paragraph ' + (index + 1),
		);
		return proof;
	});
	const table = model.blocks.at(-1);
	assert.equal(table.type, 'table');
	assert.equal(table.rows.length, 4, 'Summary row count changed');
	const summary = table.rows.map((row, rowIndex) => {
		assert.equal(row.length, 3, 'Summary column count changed');
		return row.map((cell, columnIndex) => {
			assert.equal(cell.paragraphs.length, 1);
			const value = cell.paragraphs[0].runs.map((run) => run.text).join('');
			assert.equal(value, cellText(rowIndex, columnIndex));
			return value;
		});
	});
	assert.equal(model.sections?.length, 1, 'Section count changed');
	const header = model.sections[0].headers?.default?.blocks;
	assert.equal(header?.length, 1, 'Header changed');
	assert.equal(header[0].type, 'paragraph');
	const headerText = header[0].runs.map((run) => run.text).join('');
	assert.equal(headerText, HEADER, 'Header text changed');
	return sha256(JSON.stringify({ body, summary, headerText }));
}

function packageHash(opc, bytes) {
	const packageIndex = opc.indexZipArchive(bytes);
	assert.ok(packageIndex, 'DOCX could not be indexed');
	return Object.fromEntries(
		[...packageIndex.entries.keys()]
			.sort()
			.map((name) => [
				name,
				sha256(opc.inflateZipEntry(packageIndex.entries.get(name), { verifyCrc: true })),
			]),
	);
}

function samples() {
	return { open: [], edit: [], save: [], reopen: [], roundTrip: [] };
}

async function benchmark(loadDocx, opc, count, runs) {
	const input = makeDispatchDocument(opc.writeZipIncrementalSync, count);
	const before = packageHash(opc, input);
	const first = samples();
	const repeated = samples();
	let output;
	for (let index = 0; index <= runs; index++) {
		const timing = index === 0 ? first : repeated;
		const { loaded, saved, reopened } = await time(async () => {
			const loaded = await time(() => loadDocx(input), timing.open);
			const edited = await time(() => editDispatchStatus(loaded.model, count), timing.edit);
			const saved = await time(() => loaded.save(edited), timing.save);
			const reopened = await time(() => loadDocx(saved), timing.reopen);
			return { loaded, saved, reopened };
		}, timing.roundTrip);
		// Correctness and package hashing are deliberately outside the timed operations.
		verifyDispatchDocument(loaded.model, count);
		const modelSha256 = verifyDispatchDocument(reopened.model, count, true);
		const parts = packageHash(opc, saved);
		assert.deepEqual(
			Object.keys(parts),
			Object.keys(before),
			'DOCX package parts were added or lost',
		);
		assert.notEqual(parts[MAIN], before[MAIN], 'Document XML was not edited');
		for (const [name, digest] of Object.entries(before)) {
			if (name !== MAIN)
				assert.equal(parts[name], digest, 'Unrelated package part changed: ' + name);
		}
		const verified = {
			bytes: saved.byteLength,
			mainPartSha256: parts[MAIN],
			modelSha256,
			unchangedParts: Object.keys(before).length - 1,
		};
		if (output) assert.deepEqual(verified, output, 'Saved work changed between samples');
		output = verified;
	}
	return {
		paragraphs: count,
		inputBytes: input.byteLength,
		inputSha256: sha256(input),
		output,
		timing: { firstPass: summarizeTimings(first), repeated: summarizeTimings(repeated) },
	};
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const { loadDocx } = await import(DOCX.href);
	const opc = await import(OPC.href);
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	console.log(
		JSON.stringify(
			{
				benchmark: 'docx-open-edit-save-v1',
				revision,
				firstPassesPerSize: 1,
				repeatedRunsPerSize: runs,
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
				observations: [
					await benchmark(loadDocx, opc, 48, runs),
					await benchmark(loadDocx, opc, 1_200, runs),
				],
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
