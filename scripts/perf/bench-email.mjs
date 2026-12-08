import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const EMAIL = new URL('src/core/dist/email/index.mjs', ROOT);
const PDF = new URL('src/core/dist/pdf/index.mjs', ROOT);
const SUBJECT = 'Weekly dispatch review';
const DEFAULT_ROWS = 180;
const CONTENT_ID = 'overview@dispatch.example';
const PNG = Buffer.from(
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC',
	'base64',
);
const CRLF = '\r\n';
const OPTIONS = { date: new Date('2026-10-12T08:00:00Z'), locale: 'en-US', timeZone: 'UTC' };
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

function multipart(kind, boundary, parts) {
	return [
		`Content-Type: multipart/${kind}; boundary="${boundary}"`,
		'',
		...parts.flatMap((part) => [`--${boundary}`, part]),
		`--${boundary}--`,
	].join(CRLF);
}

function encodedPart(headers, bytes) {
	const lines = Buffer.from(bytes)
		.toString('base64')
		.match(/.{1,76}/gu);
	return [...headers, 'Content-Transfer-Encoding: base64', '', ...lines].join(CRLF);
}

export function dispatchFixture(rowCount) {
	const rows = Array.from({ length: rowCount }, (_, index) => {
		const id = `JOB${String(index + 1).padStart(4, '0')}`;
		const depot = ['North', 'South', 'Central'][index % 3];
		return { id, depot, state: index % 4 === 0 ? 'Pending' : 'Packed' };
	});
	const table = [
		'<table><tbody><tr><th>Dispatch</th><th>Depot</th><th>Status</th></tr>',
		...rows.map(
			({ id, depot, state }) => `<tr><td>${id}</td><td>${depot}</td><td>${state}</td></tr>`,
		),
		'</tbody></table>',
	].join('');
	const html = [
		'<h1>Dispatch readiness</h1>',
		'<p>Review these loads before handover.</p>',
		`<p><img src="cid:${CONTENT_ID}" width="24" height="12" alt="Depot mark"></p>`,
		table,
		'<p>End of dispatch review.</p>',
	].join('');
	const text = [
		'Dispatch readiness',
		...rows.map(({ id, depot, state }) => `${id} ${depot} ${state}`),
	].join(CRLF);
	const review = multipart('alternative', 'dispatch-alternative', [
		encodedPart(['Content-Type: text/plain; charset=utf-8'], text),
		multipart('related', 'dispatch-related', [
			encodedPart(['Content-Type: text/html; charset=utf-8'], html),
			encodedPart(
				[
					'Content-Type: image/png',
					`Content-ID: <${CONTENT_ID}>`,
					'Content-Disposition: inline; filename="mark.png"',
				],
				PNG,
			),
		]),
	]);
	const csv = [
		'dispatch,depot,status',
		...rows.map(({ id, depot, state }) => `${id},${depot},${state}`),
	].join(CRLF);
	const attachments = [
		{ name: 'dispatch-register.csv', type: 'text/csv', bytes: Buffer.from(csv) },
		{
			name: 'handover.txt',
			type: 'text/plain',
			bytes: Buffer.from('Review any pending loads at handover.'),
		},
	];
	const file = [
		'From: Dispatch Desk <desk@dispatch.example>',
		'To: Operations <ops@dispatch.example>',
		'Cc: Depot Lead <lead@dispatch.example>',
		'Date: Mon, 12 Oct 2026 08:00:00 +0000',
		`Subject: ${SUBJECT}`,
		'MIME-Version: 1.0',
		multipart('mixed', 'dispatch-mixed', [
			review,
			...attachments.map(({ name, type, bytes }) =>
				encodedPart(
					[`Content-Type: ${type}`, `Content-Disposition: attachment; filename="${name}"`],
					bytes,
				),
			),
		]),
		'',
	].join(CRLF);
	return { input: Buffer.from(file), rows, html, text, attachments };
}

function verifyAttachments(actual, expected) {
	const manifest = (parts) =>
		parts.map(({ name, mimeType, bytes, inline }) => ({
			name,
			mimeType,
			sha256: sha256(bytes),
			inline,
		}));
	assert.deepEqual(
		manifest(actual),
		manifest(
			expected.map(({ name, type, bytes }) => ({ name, mimeType: type, bytes, inline: false })),
		),
		'Attachment content or order changed',
	);
}

function verifyMessage(message, fixture) {
	assert.equal(message.format, 'eml');
	assert.equal(message.subject, SUBJECT);
	assert.deepEqual(message.from, { name: 'Dispatch Desk', address: 'desk@dispatch.example' });
	assert.deepEqual(message.to, [{ name: 'Operations', address: 'ops@dispatch.example' }]);
	assert.equal(message.date?.toISOString(), OPTIONS.date.toISOString());
	assert.equal(message.body.text, fixture.text);
	assert.equal(message.body.html, fixture.html);
	assert.deepEqual(message.warnings, []);
	const images = message.attachments.filter(({ inline }) => inline);
	assert.equal(images.length, 1);
	assert.equal(images[0].contentId, CONTENT_ID);
	assert.equal(sha256(images[0].bytes), sha256(PNG));
	verifyAttachments(
		message.attachments.filter(({ inline }) => !inline),
		fixture.attachments,
	);
}

function verifyHtml({ html, report, attachments }, fixture) {
	assert.deepEqual(report, { body: 'html', omitted: [] });
	assert.ok(html.includes('<!DOCTYPE html>') && html.includes(`<title>${SUBJECT}</title>`));
	assert.ok(html.includes("default-src 'none'"));
	assert.ok(html.includes('End of dispatch review.'));
	assert.ok(html.includes('data:image/png;base64,' + PNG.toString('base64')));
	assert.ok(!html.includes('cid:'));
	const rows = Array.from(
		html.matchAll(/<tr><td>(JOB\d{4})<\/td><td>(\w+)<\/td><td>(\w+)<\/td><\/tr>/gu),
		([, id, depot, state]) => ({ id, depot, state }),
	);
	assert.deepEqual(rows, fixture.rows, 'HTML lost or reordered dispatch table data');
	verifyAttachments(attachments, fixture.attachments);
	return { bytes: Buffer.byteLength(html), sha256: sha256(html), rows: rows.length };
}

async function readDispatchPdf(pdf, bytes) {
	const reader = await pdf.openPdf(bytes);
	const pages = [];
	for (let index = 0; index < reader.pageCount; index++) pages.push(await reader.page(index));
	return pages;
}

export function verifyDispatchPdf(pages, reportedPages, expected) {
	assert.equal(pages.length, reportedPages, 'The PDF report and file disagree on page count');
	if (expected.length >= DEFAULT_ROWS)
		assert.ok(pages.length > 1, 'The dispatch table did not paginate');
	const body = [];
	let images = 0;
	for (const [index, page] of pages.entries()) {
		const text = page.spans
			.filter(({ artifact, invisible }) => !artifact && !invisible)
			.map(({ text }) => text)
			.join(' ')
			.replace(/\s+/gu, ' ')
			.trim();
		assert.ok(text, 'Blank PDF page: ' + (index + 1));
		body.push(text);
		images += page.images.length;
	}
	assert.ok(body[0].includes(SUBJECT));
	assert.ok(body.at(-1).includes('End of dispatch review.'));
	assert.equal(images, 1, 'The inline picture did not print exactly once');
	const rows = Array.from(
		body.join(' ').matchAll(/\b(JOB\d{4}) (North|South|Central) (Pending|Packed)\b/gu),
		([, id, depot, state]) => ({ id, depot, state }),
	);
	assert.deepEqual(rows, expected, 'PDF lost or reordered dispatch table data');
	return { pages: reportedPages, rows: rows.length, visibleImages: images };
}

export async function benchmarkEmail(email, pdf, fixture, runs) {
	const timings = { parseMime: [], exportHtml: [], exportPdf: [], reopenPdf: [] };
	let output;
	for (let sample = 0; sample <= runs; sample++) {
		const measure = (phase, operation) => time(operation, sample ? timings[phase] : undefined);
		const message = await measure('parseMime', () => email.parseEmail(fixture.input));
		verifyMessage(message, fixture);
		const html = await measure('exportHtml', () => email.exportEmailHtml(message, OPTIONS));
		const htmlResult = verifyHtml(html, fixture);
		const result = await measure('exportPdf', () => email.exportEmailPdf(message, OPTIONS));
		const pages = await measure('reopenPdf', () => readDispatchPdf(pdf, result.bytes));
		const pdfResult = verifyDispatchPdf(pages, result.report.pages, fixture.rows);
		assert.equal(result.report.body, 'html');
		assert.deepEqual(result.report.omitted, []);
		verifyAttachments(result.attachments, fixture.attachments);
		const fingerprint = {
			html: htmlResult,
			pdf: { ...pdfResult, bytes: result.bytes.byteLength, sha256: sha256(result.bytes) },
			attachments: fixture.attachments.length,
		};
		if (output) assert.deepEqual(fingerprint, output, 'Email output changed across samples');
		output = fingerprint;
	}
	return { runs, warmups: 1, output, timing: summarizeTimings(timings) };
}

function count(value, max, option) {
	const parsed = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || parsed > max)
		throw new RangeError(`${option} must be an integer between 1 and ${max}`);
	return parsed;
}

async function main() {
	const { values } = parseArgs({
		options: {
			rows: { type: 'string', default: String(DEFAULT_ROWS) },
			runs: { type: 'string', default: '5' },
		},
	});
	const rows = count(values.rows, 450, '--rows');
	const runs = count(values.runs, 50, '--runs');
	const fixture = dispatchFixture(rows);
	const [email, pdf] = await Promise.all([import(EMAIL.href), import(PDF.href)]);
	const result = await benchmarkEmail(email, pdf, fixture, runs);
	console.log(
		JSON.stringify(
			{
				benchmark: 'email-dispatch-mime-v1',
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
					entrySha256: sha256(readFileSync(EMAIL)),
					pdfEntrySha256: sha256(readFileSync(PDF)),
				},
				fixture: { rows, bytes: fixture.input.byteLength, sha256: sha256(fixture.input) },
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
