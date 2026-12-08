import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/xml/index.mjs', ROOT);
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML = 'http://www.w3.org/XML/1998/namespace';
const OPTIONS = { label: 'DOCX' };
const sha256 = (text) => createHash('sha256').update(text).digest('hex');

function label(index) {
	return `Case ${index + 1}: `;
}

export function wordBodyFixture(paragraphs) {
	const target = Math.floor(paragraphs / 2);
	const edit = 'Review complete & filed <today> Zürich';
	const originalMarkup = 'Outstanding &amp; scheduled \u2014 Zürich';
	const editedMarkup = 'Review complete &amp; filed &lt;today&gt; Zürich';
	const body = Array.from(
		{ length: paragraphs },
		(_, index) =>
			`<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${label(index)}</w:t></w:r><w:r><w:t>${originalMarkup}</w:t></w:r></w:p>`,
	).join('');
	const source = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`;
	const prefix = `${label(target)}</w:t></w:r><w:r><w:t>`;
	const expectedOutput = source.replace(prefix + originalMarkup, prefix + editedMarkup);
	assert.notEqual(expectedOutput, source, 'Expected one editable case note');
	return { source, target, edit, expectedOutput };
}

function wordParagraphs(xml, document) {
	const body = xml.first(document.documentElement, 'body', W, false);
	assert.ok(body, 'Missing Word body');
	return xml.children(body, 'p', W, false);
}

function runs(xml, paragraph) {
	return xml.children(paragraph, 'r', W, false).map((run) => {
		const text = xml.first(run, 't', W, false);
		assert.ok(text, 'Missing run text');
		return text;
	});
}

export function verifyWordBody(xml, document, expectedCount, edited) {
	const paragraphs = wordParagraphs(xml, document);
	assert.equal(paragraphs.length, expectedCount, 'Paragraph count changed');
	for (const [index, paragraph] of paragraphs.entries()) {
		const actual = runs(xml, paragraph);
		assert.equal(actual.length, 2, `Run count changed at case ${index + 1}`);
		assert.equal(actual[0].textContent, label(index), `Label changed at case ${index + 1}`);
		assert.equal(actual[0].getAttributeNS(XML, 'space'), 'preserve', 'Lost label whitespace');
		assert.equal(
			actual[1].textContent,
			index === edited?.target ? edited.edit : 'Outstanding & scheduled \u2014 Zürich',
			`Note changed at case ${index + 1}`,
		);
	}
}

export async function benchmarkXml(xml, { paragraphs, runs: count }) {
	const fixture = wordBodyFixture(paragraphs);
	const { source, target, edit, expectedOutput } = fixture;
	const measurements = { readOnlyOpen: [], editableOpen: [], editAndSerialize: [], reopen: [] };
	let readOnlyImplementation;
	for (let sample = 0; sample <= count; sample++) {
		const measure = (name, operation) =>
			time(operation, sample === 0 ? undefined : measurements[name]);
		const readOnly = await measure('readOnlyOpen', () => xml.parseReadOnlyXml(source, OPTIONS));
		const implementation = readOnly instanceof xml.LiteDocument ? 'lite' : 'dom';
		readOnlyImplementation ??= implementation;
		assert.equal(implementation, readOnlyImplementation, 'Read-only parser varied across samples');
		verifyWordBody(xml, readOnly, paragraphs);

		const writable = await measure('editableOpen', () => xml.parseXml(source, OPTIONS));
		const output = await measure('editAndSerialize', () => {
			const paragraph = wordParagraphs(xml, writable)[target];
			assert.ok(paragraph, 'Missing editable paragraph');
			const text = runs(xml, paragraph)[1];
			assert.ok(text, 'Missing editable note');
			text.textContent = edit;
			return xml.buildXml(writable);
		});
		assert.ok(output === expectedOutput, 'Serialization changed markup outside the edit');
		const reopened = await measure('reopen', () => xml.parseReadOnlyXml(output, OPTIONS));
		verifyWordBody(xml, reopened, paragraphs, fixture);
	}
	return {
		runs: count,
		warmups: 1,
		readOnlyImplementation,
		fixture: { paragraphs, bytes: Buffer.byteLength(source), sha256: sha256(source) },
		output: { bytes: Buffer.byteLength(expectedOutput), sha256: sha256(expectedOutput) },
		timing: summarizeTimings(measurements),
	};
}

function count(value, maximum, option) {
	const parsed = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(parsed) || parsed > maximum)
		throw new RangeError(`${option} must be an integer between 1 and ${maximum}`);
	return parsed;
}

async function main() {
	const { values } = parseArgs({
		options: {
			paragraphs: { type: 'string', default: '8000' },
			runs: { type: 'string', default: '5' },
		},
	});
	const paragraphs = count(values.paragraphs, 16000, '--paragraphs');
	const runs = count(values.runs, 50, '--runs');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const result = await benchmarkXml(await import(ENTRY.href), { paragraphs, runs });
	console.log(
		JSON.stringify(
			{
				benchmark: 'xml-word-case-notes-v1',
				revision,
				metadata: {
					node: process.version,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model.trim(),
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					entrySha256: sha256(readFileSync(ENTRY)),
				},
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
