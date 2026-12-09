import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/opc/compress-pictures.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const DRAWING = new URL('src/core/dist/drawingml/index.mjs', ROOT);
const CONTENT_TYPES = '[Content_Types].xml';
const PROFILE = { targetPpi: 150, jpegQuality: 0.85, deleteCroppedAreas: false };
const FIXTURES = new Map([
	[
		'newsletter',
		{
			path: 'samples/docx/community-newsletter.docx',
			sha256: 'a8a45c289d666825c8b5583b80a8d2406ec5aa49e274940f1d4ba968e324a5f5',
			rewrites: [
				['word/media/masthead.png', 1240, 340, 1240, 340],
				['word/media/east-field.png', 760, 520, 425, 291],
				['word/media/sunflower.png', 440, 440, 201, 201],
			],
			skipped: 0,
		},
	],
	[
		'portfolio',
		{
			path: 'samples/pptx/studio-portfolio.pptx',
			sha256: 'c0c77e489d2cd4cf81587c22e59f8c5a370f44f73a8e5290131a361efac68eaa',
			rewrites: [
				['ppt/media/image1.png', 720, 828, 688, 791],
				['ppt/media/image4.png', 960, 600, 960, 600],
				['ppt/media/image5.png', 640, 400, 625, 391],
			],
			skipped: 9,
		},
	],
]);

const TEXT = new TextDecoder('utf-8', { fatal: true });
const sha256 = (data) => createHash('sha256').update(data).digest('hex');
const toJpeg = (name) => name.replace(/\.png$/u, '.jpg');

export function checkRewriteReport(report, fixture) {
	assert.deepEqual(
		report.rewritten.map(({ partName, widthBefore, heightBefore, widthAfter, heightAfter }) => [
			partName,
			widthBefore,
			heightBefore,
			widthAfter,
			heightAfter,
		]),
		fixture.rewrites,
		'The compressor did not rewrite the expected pictures at the expected dimensions',
	);
	assert.equal(report.skipped.length, fixture.skipped, 'The number of skipped pictures changed');
	for (const picture of report.skipped)
		assert.equal(picture.reason, 'not-smaller', picture.partName);
	for (const picture of report.rewritten) {
		assert.equal(picture.newPartName, toJpeg(picture.partName), 'Expected a JPEG replacement');
		assert.ok(picture.bytesAfter < picture.bytesBefore, 'A picture got bigger');
		assert.equal(picture.deletedCrop, false, 'The workload must leave crop rectangles in place');
	}
}

function readPart(opc, archive, name) {
	const entry = archive.entries.get(name);
	assert.ok(entry, `Missing package part: ${name}`);
	return opc.inflateZipEntry(entry, { verifyCrc: true });
}

export function verifyRelationships(before, after, redirect, owner, resolve) {
	assert.deepEqual(
		[...after.keys()].sort(),
		[...before.keys()].sort(),
		`Relationship IDs changed in ${owner}`,
	);
	const redirected = new Set();
	for (const [id, old] of before) {
		const found = after.get(id);
		const oldPart = old.mode === 'Internal' ? resolve(owner, old.target) : '';
		const newPart = redirect.get(oldPart);
		if (!newPart) {
			assert.deepEqual(found, old, `Unrelated relationship changed in ${owner}: ${id}`);
			continue;
		}
		assert.deepEqual(
			{ ...found, target: old.target },
			old,
			`Relationship metadata changed in ${owner}: ${id}`,
		);
		assert.equal(
			resolve(owner, found.target),
			newPart,
			`Image target not redirected in ${owner}: ${id}`,
		);
		redirected.add(oldPart);
	}
	return redirected;
}

function verifySavedPackage(opc, inspect, before, inputSize, saved, fixture) {
	const { bytes, report } = saved;
	checkRewriteReport(report, fixture);
	assert.equal(report.bytesBefore, inputSize);
	assert.equal(report.bytesAfter, bytes.byteLength);
	assert.ok(bytes.byteLength < inputSize, 'The package was not reduced');
	const after = opc.indexZipArchive(bytes);
	assert.ok(after, 'The saved Office package cannot be reopened');
	const redirect = new Map(
		report.rewritten.map(({ partName, newPartName }) => [partName, newPartName]),
	);
	const expectedParts = before.order.map((name) => redirect.get(name) ?? name);
	assert.deepEqual(
		[...after.order].sort(),
		expectedParts.sort(),
		'Package parts were lost or added',
	);

	const oldTypes = opc.parseContentTypes(TEXT.decode(readPart(opc, before, CONTENT_TYPES)));
	const newTypes = opc.parseContentTypes(TEXT.decode(readPart(opc, after, CONTENT_TYPES)));
	const redirected = new Set();
	let untouched = 0;
	for (const [name, old] of before.entries) {
		if (redirect.has(name) || name === CONTENT_TYPES) continue;
		assert.equal(
			opc.contentTypeForPart(newTypes, name),
			opc.contentTypeForPart(oldTypes, name),
			`Unrelated content type changed: ${name}`,
		);
		const relationshipPart = /^(.*\/)?_rels\/(.*)\.rels$/u.exec(name);
		if (relationshipPart) {
			const links = (archive) => opc.parseRelationships(TEXT.decode(readPart(opc, archive, name)));
			const owner = (relationshipPart[1] ?? '') + relationshipPart[2];
			const changed = verifyRelationships(
				links(before),
				links(after),
				redirect,
				owner,
				opc.resolvePartPath,
			);
			for (const part of changed) redirected.add(part);
			if (changed.size) continue;
		}
		const current = after.entries.get(name);
		assert.equal(current.crc, old.crc, `Checksum changed for ${name}`);
		assert.equal(current.method, old.method, `Compression changed for ${name}`);
		assert.equal(
			Buffer.compare(old.compressedData, current.compressedData),
			0,
			`Untouched part changed: ${name}`,
		);
		untouched++;
	}
	assert.deepEqual(
		redirected,
		new Set(redirect.keys()),
		'A converted image is no longer reachable',
	);

	for (const picture of report.rewritten) {
		const {
			partName,
			newPartName,
			bytesBefore,
			bytesAfter,
			widthBefore,
			heightBefore,
			widthAfter,
			heightAfter,
		} = picture;
		const original = readPart(opc, before, partName);
		const converted = readPart(opc, after, newPartName);
		assert.equal(original.byteLength, bytesBefore);
		assert.equal(converted.byteLength, bytesAfter);
		assert.deepEqual(inspect(original), {
			mimeType: 'image/png',
			pixelWidth: widthBefore,
			pixelHeight: heightBefore,
		});
		assert.deepEqual(inspect(converted), {
			mimeType: 'image/jpeg',
			pixelWidth: widthAfter,
			pixelHeight: heightAfter,
		});
		assert.equal(opc.contentTypeForPart(newTypes, newPartName), 'image/jpeg');
	}
	return {
		bytes: bytes.byteLength,
		sha256: sha256(bytes),
		rewrittenPictures: report.rewritten.length,
		downsampledPictures: report.rewritten.filter(
			(p) => p.widthAfter < p.widthBefore || p.heightAfter < p.heightBefore,
		).length,
		skippedPictures: report.skipped.length,
		untouchedParts: untouched,
	};
}

async function benchmark(compress, opc, inspect, fixture, bytes, runs) {
	const before = opc.indexZipArchive(bytes);
	assert.ok(before, 'Invalid fixture package');
	const first = { compress: [] };
	const warm = { compress: [] };
	let output;
	for (let run = 0; run <= runs; run++) {
		const samples = run === 0 ? first : warm;
		const saved = await time(() => compress(bytes, PROFILE), samples.compress);
		const verified = verifySavedPackage(opc, inspect, before, bytes.byteLength, saved, fixture);
		if (output) assert.deepEqual(verified, output, 'The output changed across timing samples');
		output = verified;
	}
	return {
		firstPasses: 1,
		warmRuns: runs,
		output,
		timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
	};
}

async function main() {
	const { values } = parseArgs({
		options: {
			fixture: { type: 'string', default: 'newsletter' },
			runs: { type: 'string', default: '5' },
		},
	});
	const fixture = FIXTURES.get(values.fixture);
	if (!fixture) throw new RangeError('--fixture must be newsletter or portfolio');
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const bytes = readFileSync(new URL(fixture.path, ROOT));
	assert.equal(sha256(bytes), fixture.sha256, 'The fixture changed');
	const { compressPackagePictures } = await import(ENTRY.href);
	const opc = await import(OPC.href);
	const { inspectRasterImage } = await import(DRAWING.href);
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	console.log(
		JSON.stringify(
			{
				benchmark: 'office-picture-compression-v1',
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
				profile: PROFILE,
				fixture: { path: fixture.path, sha256: fixture.sha256, bytes: bytes.byteLength },
				...(await benchmark(
					compressPackagePictures,
					opc,
					inspectRasterImage,
					fixture,
					bytes,
					runs,
				)),
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
