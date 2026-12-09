import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';
import {
	makePptxOpeningDeck,
	PPTX_OPEN_LARGE,
	PPTX_OPEN_SMALL,
	PPTX_SHAPES_PER_SLIDE,
} from './perf-budget-pptx.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/pptx/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const CORE_PROPERTIES = 'docProps/core.xml';
const SHIFT = 12;
const sha256 = (input) => createHash('sha256').update(input).digest('hex');
const editIndex = (count) => Math.floor(count / 2);
const shapeProjection = ({ type, shapeType, text, x, y, width, height }) => [
	type,
	shapeType,
	text,
	x,
	y,
	width,
	height,
];

export function verifySlideContents(slides, count, edited = false) {
	assert.equal(slides.length, count, 'Slide count changed');
	const projection = slides.map((slide, index) => {
		assert.equal(
			slide.elements.length,
			PPTX_SHAPES_PER_SLIDE,
			`Slide ${index + 1}: shape count changed`,
		);
		return slide.elements.map((shape, i) => {
			const actual = shapeProjection(shape);
			assert.deepEqual(
				actual,
				[
					'shape',
					'rect',
					`Deck slide ${index + 1} shape ${i + 1}`,
					40 + (i % 3) * 305 + (edited && index === editIndex(count) && i === 0 ? SHIFT : 0),
					56 + Math.floor(i / 3) * 112,
					265,
					77,
				],
				`Slide ${index + 1}, shape ${i + 1}: content or position changed`,
			);
			return actual;
		});
	});
	return sha256(JSON.stringify(projection));
}

export function verifyPreviews(previews, count) {
	assert.equal(previews.length, count, 'Preview count changed');
	for (let i = 0; i < count; i++) {
		assert.deepEqual(
			previews[i],
			[i, count, PPTX_SHAPES_PER_SLIDE],
			`Slide ${i + 1}: preview order, total, or shape count changed`,
		);
	}
}

function packageParts(opc, bytes) {
	const archive = opc.indexZipArchive(bytes);
	assert.ok(archive, 'PowerPoint package cannot be indexed');
	return new Map(
		[...archive.entries.keys()]
			.sort()
			.map((name) => [
				name,
				sha256(opc.inflateZipEntry(archive.entries.get(name), { verifyCrc: true })),
			]),
	);
}

export function verifySavedParts(before, after, count) {
	assert.deepEqual([...after.keys()], [...before.keys()], 'Package part inventory changed');
	assert.ok(before.has(CORE_PROPERTIES), 'The fixture is missing core document properties');
	const edited = `ppt/slides/slide${editIndex(count) + 1}.xml`;
	const changed = [...before]
		.filter(([name, hash]) => hash !== after.get(name))
		.map(([name]) => name);
	// The writer also updates the modified time in the core properties part.
	assert.deepEqual(
		changed.filter((name) => name !== CORE_PROPERTIES),
		[edited],
		'Wrong slide XML was rewritten',
	);
	return {
		edited,
		preservedParts: before.size - 2,
		contentSha256: sha256(JSON.stringify([...after].filter(([name]) => name !== CORE_PROPERTIES))),
	};
}

const timings = () => ({ firstPreview: [], open: [], save: [], reopen: [] });

async function benchmark(PptxHandler, opc, bytes, count, runs) {
	const inputParts = packageParts(opc, bytes);
	const first = timings();
	const warm = timings();
	let inputContentSha256;
	let output;
	for (let i = 0; i <= runs; i++) {
		const samples = i === 0 ? first : warm;
		const reader = new PptxHandler();
		const verifier = new PptxHandler();
		try {
			const payload = Uint8Array.from(bytes).buffer;
			const previews = [];
			const cpuStart = process.cpuUsage();
			const start = performance.now();
			const opened = await time(
				() =>
					reader.load(payload, {
						onSlideLoaded({ index, total, slide }) {
							if (previews.length === 0) {
								const wallMs = performance.now() - start;
								const { user, system } = process.cpuUsage(cpuStart);
								samples.firstPreview.push({ wallMs, cpuMs: (user + system) / 1000 });
							}
							previews.push([index, total, slide.elements.length]);
						},
					}),
				samples.open,
			);
			verifyPreviews(previews, count);
			const content = verifySlideContents(opened.slides, count);
			if (inputContentSha256) assert.equal(content, inputContentSha256);
			inputContentSha256 = content;

			const target = opened.slides[editIndex(count)];
			target.elements[0].x += SHIFT;
			target.isDirty = true;
			const saved = await time(() => reader.save(opened.slides), samples.save);
			const savedPayload = Uint8Array.from(saved).buffer;
			const reopened = await time(() => verifier.load(savedPayload), samples.reopen);
			const parts = verifySavedParts(inputParts, packageParts(opc, saved), count);
			const result = {
				...parts,
				modelSha256: verifySlideContents(reopened.slides, count, true),
				verifiedShapes: count * PPTX_SHAPES_PER_SLIDE,
				verifiedPreviews: previews.length,
			};
			if (output)
				assert.deepEqual(result, output, 'Reopened content changed across timing samples');
			output = result;
		} finally {
			reader.dispose();
			verifier.dispose();
		}
	}
	return {
		inputContentSha256,
		output,
		firstPasses: 1,
		warmRuns: runs,
		timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
	};
}

async function main() {
	const { values } = parseArgs({
		options: {
			deck: { type: 'string', default: 'large' },
			runs: { type: 'string', default: '5' },
		},
	});
	const decks = new Map([
		['small', PPTX_OPEN_SMALL],
		['large', PPTX_OPEN_LARGE],
	]);
	const slideCount = decks.get(values.deck);
	if (!slideCount) throw new RangeError('--deck must be small or large');
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');

	const { PptxHandler } = await import(ENTRY.href);
	const opc = await import(OPC.href);
	const bytes = await makePptxOpeningDeck(slideCount);
	console.log(
		JSON.stringify(
			{
				benchmark: 'pptx-open-edit-save-v1',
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
					entrySha256: sha256(readFileSync(ENTRY)),
				},
				fixture: { slideCount, shapesPerSlide: PPTX_SHAPES_PER_SLIDE, bytes: bytes.byteLength },
				...(await benchmark(PptxHandler, opc, bytes, slideCount, runs)),
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
