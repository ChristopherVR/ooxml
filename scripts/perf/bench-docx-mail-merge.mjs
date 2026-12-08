import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const DOCX = new URL('src/core/dist/docx/index.mjs', ROOT);
const MAIL_MERGE = new URL('src/core/dist/docx/mail-merge/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const OFFICE_RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const FIELDS = ['Recipient', 'Reference', 'Depot', 'Window'];
const CHUNK_SIZE = 4_096;
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

const text = (value) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const field = (name) =>
	`<w:fldSimple w:instr="MERGEFIELD ${name}">${text(`[${name}]`)}</w:fldSimple>`;
const paragraph = (...runs) => `<w:p>${runs.join('')}</w:p>`;
const relationship = (type, target) =>
	`<Relationships xmlns="${PACKAGE_RELS}"><Relationship Id="rId1" Type="${OFFICE_RELS}/${type}" Target="${target}"/></Relationships>`;
const quoted = (value) => `"${value.replaceAll('"', '""')}"`;

export function dispatchRecipients(size) {
	const records = Array.from({ length: size }, (_, index) => ({
		Recipient: `Customer ${index + 1}, \u201C\u00C9quipe\u201D`,
		Reference: String(index + 1).padStart(6, '0'),
		Depot: ['North "A"', 'South', 'West'][index % 3],
		Window: index % 2 ? '14:00 to 18:00' : '09:00 to 13:00',
	}));
	const csv = [
		FIELDS.join(','),
		...records.map((record) => FIELDS.map((key) => quoted(record[key])).join(',')),
	].join('\r\n');
	return { records, csv };
}

function docxTemplate(writeZip) {
	const body = [
		paragraph(text('Your delivery is scheduled.')),
		paragraph(text('Hello '), field('Recipient'), text('.')),
		paragraph(text('Order '), field('Reference'), text(' leaves '), field('Depot'), text('.')),
		paragraph(text('Delivery window: '), field('Window'), text('.')),
	].join('');
	return writeZip(
		null,
		new Map([
			[
				'[Content_Types].xml',
				'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
					'<Default Extension="xml" ContentType="application/xml"/>' +
					'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
					'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
					'<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
			],
			['_rels/.rels', relationship('officeDocument', 'word/document.xml')],
			[
				'word/document.xml',
				`<w:document xmlns:w="${WORD_NS}" xmlns:r="${OFFICE_RELS}"><w:body>${body}` +
					'<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body></w:document>',
			],
			['word/_rels/document.xml.rels', relationship('header', 'header1.xml')],
			[
				'word/header1.xml',
				`<w:hdr xmlns:w="${WORD_NS}">${paragraph(text('Dispatch reference: '), field('Reference'))}</w:hdr>`,
			],
		]),
	);
}

function* csvChunks(csv) {
	for (let start = 0; start < csv.length; start += CHUNK_SIZE)
		yield csv.slice(start, start + CHUNK_SIZE);
}

function readParagraphs(blocks) {
	return blocks.map((block) => {
		assert.equal(block.type, 'paragraph', 'The merged output has an unexpected block');
		assert.ok(
			block.runs.every((run) => !run.field && !run.fieldChar && run.fieldCode === undefined),
			'A live merge field was left in the output',
		);
		return block.runs.map((run) => run.text).join('');
	});
}

export function verifyMergedDispatch(model, records) {
	const paragraphs = readParagraphs(model.blocks);
	const expected = records.flatMap((record) => [
		'Your delivery is scheduled.',
		'Hello ' + record.Recipient + '.',
		'Order ' + record.Reference + ' leaves ' + record.Depot + '.',
		'Delivery window: ' + record.Window + '.',
	]);
	assert.deepEqual(
		paragraphs,
		expected,
		'A letter was lost, reordered or personalized incorrectly',
	);
	assert.equal(model.sections?.length, records.length, 'Expected one section for each letter');
	assert.ok(!model.mailMerge, 'The output still has mail merge settings');
	const headers = model.sections.map((section, index) => {
		if (index > 0) assert.equal(section.type, 'nextPage', 'A letter did not begin on a new page');
		assert.equal(
			section.endsAtBlockId,
			model.blocks[index * 4 + 3].id,
			'A section did not end at the end of its letter',
		);
		const header = readParagraphs(section.headers?.default?.blocks ?? []);
		assert.deepEqual(
			header,
			['Dispatch reference: ' + records[index].Reference],
			'A personalized header changed',
		);
		return header[0];
	});
	return {
		verifiedLetters: records.length,
		paragraphs: paragraphs.length,
		personalizedHeaders: headers.length,
		contentSha256: sha256(JSON.stringify({ paragraphs, headers })),
	};
}

function samples() {
	return { openTemplate: [], importCsv: [], finishCombined: [], saveDocx: [], combined: [] };
}

async function benchmark(loadDocx, mail, template, fixture, runs) {
	const first = samples();
	const warm = samples();
	let output;
	for (let run = 0; run <= runs; run++) {
		const timings = run === 0 ? first : warm;
		const { data, merged, saved } = await time(async () => {
			const loaded = await time(() => loadDocx(template), timings.openTemplate);
			const data = await time(
				() =>
					mail.mailMergeDelimitedChunks(() => csvChunks(fixture.csv), { delimiter: ',' }).read(),
				timings.importCsv,
			);
			const merged = await time(
				() => mail.finishMailMerge(loaded.model, data),
				timings.finishCombined,
			);
			const saved =
				merged.document && (await time(() => loaded.save(merged.document), timings.saveDocx));
			return { data, merged, saved };
		}, timings.combined);
		assert.deepEqual(data.fields, FIELDS, 'The CSV headings changed');
		assert.deepEqual(data.records, fixture.records, 'The CSV recipient data changed');
		assert.deepEqual(merged.issues, [], 'Mail merge generated unexpected issues');
		assert.equal(
			merged.mergedCount,
			fixture.records.length,
			'Mail merge did not process all recipients',
		);
		assert.ok(saved, 'Mail merge did not produce a document');
		const { model } = await loadDocx(saved);
		const verified = {
			...verifyMergedDispatch(model, fixture.records),
			bytes: saved.byteLength,
			zipSha256: sha256(saved),
		};
		if (output) assert.deepEqual(verified, output, 'Merged output changed across samples');
		output = verified;
	}
	return {
		firstPasses: 1,
		warmRuns: runs,
		output,
		timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
	};
}

function count(value, flag, maximum) {
	const result = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || result > maximum)
		throw new RangeError(flag + ' must be an integer between 1 and ' + maximum);
	return result;
}

async function main() {
	const { values } = parseArgs({
		options: {
			recipients: { type: 'string', default: '200' },
			runs: { type: 'string', default: '5' },
		},
	});
	const recipients = count(values.recipients, '--recipients', 500);
	const runs = count(values.runs, '--runs', 30);
	const { loadDocx } = await import(DOCX.href);
	const mail = await import(MAIL_MERGE.href);
	const { writeZipIncrementalSync } = await import(OPC.href);
	const template = docxTemplate(writeZipIncrementalSync);
	const fixture = dispatchRecipients(recipients);
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	console.log(
		JSON.stringify(
			{
				benchmark: 'docx-combined-mail-merge-v1',
				revision,
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					docxEntrySha256: sha256(readFileSync(DOCX)),
					mailMergeEntrySha256: sha256(readFileSync(MAIL_MERGE)),
				},
				fixture: {
					recipients,
					templateBytes: template.byteLength,
					templateSha256: sha256(template),
					csvBytes: Buffer.byteLength(fixture.csv),
					csvSha256: sha256(fixture.csv),
					chunkCodeUnits: CHUNK_SIZE,
				},
				...(await benchmark(loadDocx, mail, template, fixture, runs)),
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
