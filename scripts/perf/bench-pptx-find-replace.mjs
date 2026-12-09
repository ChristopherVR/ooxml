import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { PPTX_OPEN_LARGE, PPTX_SHAPES_PER_SLIDE } from './perf-budget-pptx.mjs';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const PPTX = new URL('src/core/dist/pptx/index.mjs', ROOT);
const FIND = new URL('src/core/dist/pptx/editor/render/find-replace.mjs', ROOT);
const QUERY = 'Release [draft]';
const REPLACEMENT = 'Release [approved]';
const CONTROL = 'Release (draft)';
const TAIL = ' window';
const sha256 = (value) => createHash('sha256').update(value).digest('hex');
const prefix = (slide, shape) => 'Workstream ' + (slide + 1) + '.' + (shape + 1) + ': ';
const notes = (slide) => 'Slide ' + (slide + 1) + ' reviewer reminder: ' + QUERY;
const isTarget = (slide, shape) => slide % 3 !== 2 && shape % 4 === 0;

async function makeFindDeck({ PresentationBuilder }, count) {
	const { handler, createSlide } = await PresentationBuilder.create();
	try {
		const slides = Array.from({ length: count }, (_, slide) => {
			const builder = createSlide('Blank').setNotes(notes(slide));
			for (let shape = 0; shape < PPTX_SHAPES_PER_SLIDE; shape++) {
				const segments = [{ text: prefix(slide, shape) }];
				if (isTarget(slide, shape)) {
					segments.push({ text: 'Release ', style: { bold: true } });
					segments.push({ text: '[draft]', style: { italic: true } });
				} else {
					segments.push({ text: CONTROL, style: { bold: true } });
				}
				segments.push({ text: TAIL });
				builder.addText(segments, {
					x: 40 + (shape % 3) * 305,
					y: 56 + Math.floor(shape / 3) * 112,
					width: 265,
					height: 60,
				});
			}
			return builder.build();
		});
		return await handler.save(slides);
	} finally {
		handler.dispose();
	}
}

/** Compare display text and formatting, not whether the writer keeps consumed empty runs. */
export function verifyFindDeck(slides, count, replaced = false) {
	assert.equal(slides.length, count, 'Slide count changed');
	const projection = slides.map((slide, index) => {
		assert.equal(slide.notes, notes(index), 'Speaker notes are outside the replacement scope');
		assert.equal(slide.elements.length, PPTX_SHAPES_PER_SLIDE);
		return [
			slide.notes,
			slide.elements.map((element, shape) => {
				const expected = [[prefix(index, shape), false, false]];
				if (isTarget(index, shape) && !replaced) {
					expected.push(['Release ', true, false], ['[draft]', false, true]);
				} else {
					expected.push([isTarget(index, shape) ? REPLACEMENT : CONTROL, true, false]);
				}
				expected.push([TAIL, false, false]);
				const runs = element.textSegments
					.filter((run) => run.text)
					.map((run) => [run.text, run.style.bold === true, run.style.italic === true]);
				assert.deepEqual(runs, expected, 'Text or style changed in ' + prefix(index, shape));
				return runs;
			}),
		];
	});
	return sha256(JSON.stringify(projection));
}

export function verifyMatches(matches, slides) {
	const expected = slides.flatMap((slide, index) =>
		slide.elements.flatMap((element, shape) =>
			isTarget(index, shape)
				? [[index, element.id, 1, 0, QUERY.length, prefix(index, shape).length]]
				: [],
		),
	);
	const actual = matches.map((match) => {
		assert.ok(!match.notes && !match.readOnly, 'Search left the editable slide scope');
		return [
			match.slideIndex,
			match.elementId,
			match.segmentIndex,
			match.startOffset,
			match.length,
			match.textOffset,
		];
	});
	assert.deepEqual(actual, expected, 'Search did not return the intended literal match locations');
	return expected.length;
}

async function benchmarkFindReplace(pptx, engine, count, runs) {
	const { PptxHandler } = pptx;
	const reader = new PptxHandler();
	const verifier = new PptxHandler();
	const first = { search: [], replace: [] };
	const warm = { search: [], replace: [] };
	try {
		const bytes = await makeFindDeck(pptx, count);
		const { slides } = await reader.load(Uint8Array.from(bytes).buffer);
		const inputSha256 = verifyFindDeck(slides, count);
		let last;
		let output;
		for (let pass = 0; pass <= runs; pass++) {
			const samples = pass ? warm : first;
			const matches = await time(() => engine.findInSlides(slides, QUERY), samples.search);
			const hits = verifyMatches(matches, slides);
			const result = await time(
				() => engine.applyFindReplacements(slides, matches, REPLACEMENT),
				samples.replace,
			);
			assert.equal(result.replacements, hits, 'Not all matches were replaced');
			assert.equal(
				verifyFindDeck(slides, count),
				inputSha256,
				'Search or replace mutated its input',
			);

			const changedSlides = result.slides.filter((slide, i) => slide !== slides[i]).length;
			assert.equal(changedSlides, count - Math.floor(count / 3));
			const verified = {
				hits,
				replacements: result.replacements,
				changedSlides,
				untouchedShapes: count * PPTX_SHAPES_PER_SLIDE - hits,
				unchangedNotes: count,
				contentSha256: verifyFindDeck(result.slides, count, true),
			};
			if (output) assert.deepEqual(verified, output, 'Replacements varied between runs');
			output = verified;
			last = result.slides;
		}
		const dirty = last.map((slide, i) =>
			slide === slides[i] ? slide : { ...slide, isDirty: true },
		);
		const saved = await reader.save(dirty);
		const reopened = await verifier.load(Uint8Array.from(saved).buffer);
		assert.equal(verifyFindDeck(reopened.slides, count, true), output.contentSha256);
		return {
			deck: {
				slides: count,
				shapesPerSlide: PPTX_SHAPES_PER_SLIDE,
				bytes: bytes.byteLength,
				inputSha256,
			},
			result: { ...output, verifiedSavedBytes: saved.byteLength },
			firstPasses: 1,
			warmRuns: runs,
			timing: { firstPass: summarizeTimings(first), warm: summarizeTimings(warm) },
		};
	} finally {
		reader.dispose();
		verifier.dispose();
	}
}

async function main() {
	const { values } = parseArgs({
		options: {
			slides: { type: 'string', default: String(PPTX_OPEN_LARGE) },
			runs: { type: 'string', default: '9' },
		},
	});
	const slides = Number(values.slides);
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.slides) || slides < 3 || slides > 250)
		throw new RangeError('--slides must be an integer between 3 and 250');
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const result = await benchmarkFindReplace(
		await import(PPTX.href),
		await import(FIND.href),
		slides,
		runs,
	);
	console.log(
		JSON.stringify(
			{
				benchmark: 'pptx-find-replace-v1',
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
					entrySha256: sha256(readFileSync(FIND)),
				},
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
