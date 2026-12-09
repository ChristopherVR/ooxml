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
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const SS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
const WORKBOOK = 'xl/workbook.xml';
const SHEET = 'xl/worksheets/sheet1.xml';
const PREVIEW = 50;
const DATE = new Date('2000-01-01T12:00:00Z');
const sha256 = (value) => createHash('sha256').update(value).digest('hex');
const END_ROW = '</row>';

function shipmentRow(n) {
	return (
		'<row r="' +
		n +
		'"><c r="A' +
		n +
		'" t="inlineStr"><is><t>Shipment ' +
		n +
		' &amp; notes Zürich</t></is></c><c r="B' +
		n +
		'"><v>' +
		(10 + (n % 47)) +
		'</v></c></row>'
	);
}

export async function shipmentWorkbook(opc, count) {
	const head = '<worksheet xmlns="' + SS + '"><sheetData>';
	const rows = Array.from({ length: count }, (_, i) => shipmentRow(i + 1));
	const worksheet = head + rows.join('') + '</sheetData></worksheet>';
	const zip = new JSZip();
	const file = (name, contents) => zip.file(name, contents, { date: DATE, createFolders: false });
	file(
		'[Content_Types].xml',
		opc.buildContentTypesXml({
			defaults: new Map([
				['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
				['xml', 'application/xml'],
			]),
			overrides: new Map([
				['/' + WORKBOOK, CT + 'sheet.main+xml'],
				['/' + SHEET, CT + 'worksheet+xml'],
			]),
		}),
	);
	const relationship = (id, type, target) =>
		opc.buildRelationshipsXml(
			new Map([[id, { type: REL + '/' + type, target, mode: 'Internal' }]]),
		);
	file('_rels/.rels', relationship('rId1', 'officeDocument', WORKBOOK));
	file(
		WORKBOOK,
		'<workbook xmlns="' +
			SS +
			'" xmlns:r="' +
			REL +
			'">' +
			'<sheets><sheet name="Shipments" sheetId="1" r:id="shipmentSheet"/></sheets></workbook>',
	);
	file(
		opc.relationshipsPartFor(WORKBOOK),
		relationship('shipmentSheet', 'worksheet', 'worksheets/sheet1.xml'),
	);
	file(SHEET, worksheet);
	return {
		input: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }),
		worksheet,
		prefix: head + rows.slice(0, PREVIEW).join(''),
	};
}

// The fixture has no row-like tokens inside string text. This consumer counts its
// generated rows to stop the real protected stream; it is not a worksheet parser.
export async function readPrefix(chunks, limit) {
	const decoder = new TextDecoder('utf-8', { fatal: true });
	let text = '';
	let scan = 0;
	let rows = 0;
	let deliveredBytes = 0;
	let chunkCount = 0;
	for await (const chunk of chunks) {
		deliveredBytes += chunk.byteLength;
		chunkCount++;
		text += decoder.decode(chunk, { stream: true });
		for (let end; (end = text.indexOf(END_ROW, scan)) >= 0;) {
			scan = end + END_ROW.length;
			if (++rows === limit) {
				return { text: text.slice(0, scan), rows, deliveredBytes, chunkCount };
			}
		}
		scan = Math.max(scan, text.length - END_ROW.length + 1);
	}
	throw new Error('The stream ended before the requested row count');
}

async function readAll(chunks) {
	const hash = createHash('sha256');
	let deliveredBytes = 0;
	let chunkCount = 0;
	for await (const chunk of chunks) {
		hash.update(chunk);
		deliveredBytes += chunk.byteLength;
		chunkCount++;
	}
	return { sha256: hash.digest('hex'), deliveredBytes, chunkCount };
}

async function openWorksheet(opc, input) {
	const zip = await opc.openZip(input);
	const workbook = await opc.findOfficeDocumentPart(zip);
	assert.equal(workbook, WORKBOOK);
	const relationships = opc.parseRelationships(
		await zip.file(opc.relationshipsPartFor(workbook)).async('string'),
	);
	const relationship = relationships.get('shipmentSheet');
	assert.equal(relationship?.type, REL + '/worksheet');
	assert.equal(relationship.mode, 'Internal');
	const part = opc.resolvePartPath(workbook, relationship.target);
	assert.equal(part, SHEET);
	const entry = zip.file(part);
	assert.ok(entry, 'Missing the worksheet part');
	return entry;
}

const timingSet = () => ({ packageOpen: [], firstRows: [], fullPart: [] });

async function benchmark(opc, rowCount, repetitions) {
	const fixture = await shipmentWorkbook(opc, rowCount);
	const first = timingSet();
	const warm = timingSet();
	const expectedHash = sha256(fixture.worksheet);
	const expectedSize = Buffer.byteLength(fixture.worksheet);
	let evidence;
	for (let index = 0; index <= repetitions; index++) {
		const samples = index ? warm : first;
		const entry = await time(() => openWorksheet(opc, fixture.input), samples.packageOpen);
		const chunks = () => opc.streamEntryGuarded(entry, 0, opc.DEFAULT_ZIP_LIMITS);
		const handlePrefix = () => time(() => readPrefix(chunks(), PREVIEW), samples.firstRows);
		const handleAll = () => time(() => readAll(chunks()), samples.fullPart);
		let prefix, full;
		if (index % 2 === 0) {
			prefix = await handlePrefix();
			full = await handleAll();
		} else {
			full = await handleAll();
			prefix = await handlePrefix();
		}
		assert.equal(prefix.text, fixture.prefix, 'Worksheet row prefix lost or changed');
		assert.equal(prefix.rows, PREVIEW);
		assert.equal(full.deliveredBytes, expectedSize);
		assert.equal(full.sha256, expectedHash, 'Worksheet bytes changed while streaming');
		assert.ok(prefix.deliveredBytes < full.deliveredBytes, 'Preview read the entire worksheet');
		assert.ok(prefix.chunkCount < full.chunkCount, 'Preview did not stop between chunks');
		const proof = {
			preview: {
				rows: prefix.rows,
				deliveredBytes: prefix.deliveredBytes,
				chunkCount: prefix.chunkCount,
				xmlSha256: sha256(prefix.text),
			},
			full,
		};
		if (evidence) assert.deepEqual(proof, evidence, 'Stream evidence changed between samples');
		evidence = proof;
	}
	return {
		workbook: { rows: rowCount, bytes: fixture.input.byteLength, sha256: sha256(fixture.input) },
		firstPasses: 1,
		warmRuns: repetitions,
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
	const rows = new Map([
		['small', 512],
		['large', 24_000],
	]).get(values.fixture);
	if (!rows) throw new RangeError('--fixture must be small or large');
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 20)
		throw new RangeError('--runs must be an integer between 1 and 20');
	const opc = await import(OPC.href);
	const report = {
		benchmark: 'opc-worksheet-stream-preview-v1',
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
			opcEntrySha256: sha256(readFileSync(OPC)),
		},
		...(await benchmark(opc, rows, runs)),
	};
	console.log(JSON.stringify(report, null, 2));
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
