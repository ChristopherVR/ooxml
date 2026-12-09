import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const PPTX = new URL('src/core/dist/pptx/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const XML = new URL('src/core/dist/xml/index.mjs', ROOT);
const SAMPLE = 'samples/pptx/product-launch-keynote.pptx';
const INPUT_SHA256 = '17d920f94d279f1b1b0922b3585b7e5c8a5b1c650c2be08c1ecc09f5bf51eefa';
const SLIDE = 'ppt/slides/slide1.xml';
const CORE = 'docProps/core.xml';
const TITLE = '<dc:title>Aerie: the weather, from your own roof</dc:title>';
const SUBJECT =
	'<dc:subject>Nimbuswright launch keynote for the Aerie home weather station</dc:subject>';
const WEATHER = '<a:t>The weather,</a:t>';
const ROOF = '<a:t>own roof.</a:t>';
const C14N = 'http://www.w3.org/2001/10/xml-exc-c14n#';
const TEXT = new TextDecoder('utf-8', { fatal: true });
const UTF8 = new TextEncoder();
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export function replaceUnique(source, before, after) {
	const [left, right, ...remaining] = source.split(before);
	assert.ok(
		right !== undefined && remaining.length === 0,
		'Edit must match exactly one authored value',
	);
	assert.notEqual(before, after, 'Edit must change the authored value');
	return left + after + right;
}

export function verifyPayloads(expected, actual) {
	assert.deepEqual(
		[...actual.keys()].sort(),
		[...expected.keys()].sort(),
		'Package file inventory changed',
	);
	for (const [part, hash] of expected)
		assert.equal(actual.get(part), hash, `Unexpected payload at ${part}`);
	return sha256(JSON.stringify([...actual].sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))));
}

export function verifyConflict(result) {
	assert.equal(result.status, 'unresolved', 'Overlapping title edits should not produce a package');
	assert.equal('bytes' in result, false, 'A conflicted merge must not return bytes');
	assert.equal(result.issues.length, 1, 'Expected one reported title conflict');
	assert.match(result.issues[0], /\|title.+overlapping text changes/u);
}

function index(opc, bytes) {
	const archive = opc.indexZipArchive(bytes);
	assert.ok(archive, 'Expected a readable PowerPoint ZIP');
	return archive;
}

function read(opc, archive, part) {
	const entry = archive.entries.get(part);
	assert.ok(entry && !entry.directory, `Missing package file ${part}`);
	return opc.inflateZipEntry(entry, { verifyCrc: true });
}

function canonical(opc, xml, value) {
	const doc = xml.parseXml(value);
	assert.ok(doc.documentElement, 'Expected an XML root');
	return opc.signature.canonicalize(doc.documentElement, C14N);
}

function payloads(opc, xml, archive, normalizedParts) {
	return new Map(
		[...archive.entries]
			.filter(([, entry]) => !entry.directory)
			.map(([part]) => {
				const raw = read(opc, archive, part);
				return [
					part,
					sha256(normalizedParts.has(part) ? canonical(opc, xml, TEXT.decode(raw)) : raw),
				];
			}),
	);
}

async function prepare(opc, xml, base) {
	const archive = index(opc, base);
	const slide = TEXT.decode(read(opc, archive, SLIDE));
	const core = TEXT.decode(read(opc, archive, CORE));
	const localSlide = replaceUnique(slide, WEATHER, '<a:t>The weather outside,</a:t>');
	const remoteSlide = replaceUnique(slide, ROOF, '<a:t>own rooftop.</a:t>');
	const localCore = replaceUnique(core, TITLE, '<dc:title>Aerie readiness review</dc:title>');
	const remoteSubject = '<dc:subject>Aerie launch review &amp; support</dc:subject>';
	const remoteCore = replaceUnique(core, SUBJECT, remoteSubject);
	const conflictCore = replaceUnique(
		core,
		TITLE,
		'<dc:title>Nimbuswright leadership discussion</dc:title>',
	);
	const changedParts = new Set([SLIDE, CORE]);
	const norms = payloads(opc, xml, archive, changedParts);
	assert.equal(norms.size, 99, 'Unexpected authored fixture inventory');
	const mediaParts = [...norms.keys()].filter((part) => part.startsWith('ppt/media/')).length;
	assert.equal(mediaParts, 5, 'Unexpected authored media-part count');
	const mergedSlide = replaceUnique(localSlide, ROOF, '<a:t>own rooftop.</a:t>');
	const mergedCore = replaceUnique(localCore, SUBJECT, remoteSubject);
	norms.set(SLIDE, sha256(canonical(opc, xml, mergedSlide)));
	norms.set(CORE, sha256(canonical(opc, xml, mergedCore)));
	function write(slideXml, metadataXml) {
		return opc.writeZipIncremental(
			archive,
			new Map([
				[SLIDE, UTF8.encode(slideXml)],
				[CORE, UTF8.encode(metadataXml)],
			]),
		);
	}
	return {
		local: await write(localSlide, localCore),
		remote: await write(remoteSlide, remoteCore),
		conflicting: await write(remoteSlide, conflictCore),
		expected: norms,
		changedParts,
		mediaParts,
	};
}

async function verifyReopenedDeck(PptxHandler, bytes) {
	const handler = new PptxHandler();
	try {
		const { slides } = await handler.load(Uint8Array.from(bytes).buffer);
		assert.equal(slides.length, 13);
		assert.ok(
			slides[0].elements.some(
				(element) => element.text === 'The weather outside,\nfrom your\nown rooftop.',
			),
			'Reopened PowerPoint lost title changes',
		);
	} finally {
		handler.dispose();
	}
}

async function benchmark(pptx, opc, xml, base, fixture, runs) {
	const { local, remote, conflicting, expected, changedParts, mediaParts } = fixture;
	const firstPass = { merge: [], refuseOverlap: [] };
	const warm = { merge: [], refuseOverlap: [] };
	let payloadSha256;
	for (let i = 0; i <= runs; i++) {
		const samples = i === 0 ? firstPass : warm;
		const merged = await time(() => pptx.mergePptxSnapshots(base, local, remote), samples.merge);
		assert.equal(
			merged.status,
			'merged',
			`Independent edits did not merge: ${JSON.stringify(merged.issues)}`,
		);
		const result = payloads(opc, xml, index(opc, merged.bytes), changedParts);
		const hash = verifyPayloads(expected, result);
		if (payloadSha256) assert.equal(hash, payloadSha256, 'Merged payload changed across samples');
		payloadSha256 = hash;
		await verifyReopenedDeck(pptx.PptxHandler, merged.bytes);

		const refused = await time(
			() => pptx.mergePptxSnapshots(base, local, conflicting),
			samples.refuseOverlap,
		);
		verifyConflict(refused);
	}
	return {
		output: {
			payloadSha256,
			verifiedFiles: expected.size,
			preservedFiles: expected.size - changedParts.size,
			preservedMediaFiles: mediaParts,
			reopenedSlides: 13,
		},
		firstPasses: 1,
		warmRuns: runs,
		timing: { firstPass: summarizeTimings(firstPass), warm: summarizeTimings(warm) },
	};
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const base = readFileSync(new URL(SAMPLE, ROOT));
	assert.equal(sha256(base), INPUT_SHA256, 'The authored sample changed');
	const [pptx, opc, xml] = await Promise.all([
		import(PPTX.href),
		import(OPC.href),
		import(XML.href),
	]);
	const fixture = await prepare(opc, xml, base);
	console.log(
		JSON.stringify(
			{
				benchmark: 'opc-powerpoint-snapshot-merge-v1',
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
					entries: {
						pptx: sha256(readFileSync(PPTX)),
						opc: sha256(readFileSync(OPC)),
						xml: sha256(readFileSync(XML)),
					},
				},
				fixture: {
					path: SAMPLE,
					bytes: base.byteLength,
					sha256: INPUT_SHA256,
					localSha256: sha256(fixture.local),
					remoteSha256: sha256(fixture.remote),
					conflictSha256: sha256(fixture.conflicting),
				},
				...(await benchmark(pptx, opc, xml, base, fixture, runs)),
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
