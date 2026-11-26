// Run after `bun run build`: node src/core/scripts/bench-pptx.mjs [--ole | fixture ...]
// For a CPU profile, add --cpu-prof before the script path. PPTX_BENCH_PHASE can
// select load or save, PPTX_BENCH_RUNS sets the sample count, and PPTX_BENCH_MODULE
// selects an alternate built entry point for comparisons.
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const defaultFixtures = [
	'e2e/Image_JPG_PNG_Audio_M4_A_Video_MP_4_12_Slides_36_8_MB_ff1095731b.pptx',
	'e2e/36_Slides_Extra_Large_22_5_MB_578ce6bbf3.pptx',
	'e2e/issue-132-hr-deck.pptx',
	'e2e/three-d-parity/three-d-charts.pptx',
	'e2e/chart-gallery.pptx',
	'corpus/smartart-chart-table-mix.pptx',
];
const args = process.argv.slice(2);
const ole = args.length === 1 && args[0] === '--ole';
const oleFixtures = ['e2e/ole-editable.pptx', 'corpus/ole-embedded-media.pptx'];
const fixtures = ole ? oleFixtures : args.length ? args : defaultFixtures;
const runs = Number(process.env.PPTX_BENCH_RUNS ?? 5);
const phase = process.env.PPTX_BENCH_PHASE ?? 'both';
if (!Number.isSafeInteger(runs) || runs < 1) throw new Error('Expected a positive run count');
if (!['both', 'load', 'save'].includes(phase)) throw new Error('Expected both, load or save');

const entry = process.env.PPTX_BENCH_MODULE;
const { PptxHandler } = await import(
	entry
		? pathToFileURL(resolve(entry)).href
		: new URL('../dist/pptx/index.mjs', import.meta.url).href
);
const fixedDate = new Date('2000-01-01T12:00:00Z');

async function load(handler, bytes) {
	return await handler.load(bytes);
}

async function save(handler, slides) {
	return await handler.save(slides, { fixedDate });
}

async function measure(samples, operation) {
	const start = performance.now();
	const cpuStart = process.cpuUsage();
	const result = await operation();
	const cpu = process.cpuUsage(cpuStart);
	samples.push({ wall: performance.now() - start, cpu: (cpu.user + cpu.system) / 1000 });
	return result;
}

function statistics(samples, key) {
	const values = samples.map((sample) => sample[key]).sort((a, b) => a - b);
	if (values.length === 0) return undefined;
	const low = values[Math.floor((values.length - 1) / 2)];
	const high = values[Math.floor(values.length / 2)];
	const round = (value) => Number(value.toFixed(1));
	return { median: round((low + high) / 2), min: round(values[0]), max: round(values.at(-1)) };
}

function metafilePreviews(slides) {
	const hash = createHash('sha256');
	let count = 0;
	function visit(elements) {
		for (const element of elements) {
			if (element.type === 'group') visit(element.children ?? []);
			if (element.type !== 'ole' || !/\.(emf|wmf)$/iu.test(element.previewImage ?? '')) continue;
			const url = element.previewImageData;
			if (!url?.startsWith('data:image/png;base64,')) continue;
			hash.update(url).update('\n');
			count++;
		}
	}
	for (const slide of slides) visit(slide.elements);
	return { count, sha256: hash.digest('hex') };
}

for (const fixture of fixtures) {
	const bytes = new Uint8Array(
		await readFile(new URL(`../pptx/__tests__/fixtures/${fixture}`, import.meta.url)),
	).buffer;
	const loadSamples = [];
	const firstLoadSample = [];
	const saveSamples = [];
	let previews;
	let savedHash;
	let savedBytes;
	let slideCount;
	for (let i = 0; i <= runs; i++) {
		const handler = new PptxHandler();
		try {
			const samples = i === 0 ? (ole ? firstLoadSample : undefined) : loadSamples;
			const data =
				samples && phase !== 'save'
					? await measure(samples, () => load(handler, bytes))
					: await load(handler, bytes);
			slideCount = data.slides.length;
			if (!slideCount) throw new Error(`No slides loaded from ${fixture}`);
			if (ole) {
				const current = metafilePreviews(data.slides);
				// Node has no canvas, so emf-converter renders no PNG previews there and the
				// count is 0; in a browser runtime the previews must be identical on every load.
				if (previews && previews.sha256 !== current.sha256) {
					throw new Error(`OLE metafile previews varied for ${fixture}`);
				}
				previews = current;
			}
			if (phase === 'load') continue;
			const result =
				i > 0
					? await measure(saveSamples, () => save(handler, data.slides))
					: await save(handler, data.slides);
			const hash = createHash('sha256').update(result).digest('hex');
			if (savedHash && savedHash !== hash) throw new Error(`Save bytes varied for ${fixture}`);
			savedHash = hash;
			savedBytes = result.byteLength;
		} finally {
			handler.dispose();
		}
	}
	console.log(
		JSON.stringify({
			fixture,
			runs,
			slideCount,
			savedBytes,
			savedHash,
			metafilePreviews: previews,
			firstLoadMs: firstLoadSample[0]?.wall,
			firstLoadCpuMs: firstLoadSample[0]?.cpu,
			loadMs: statistics(loadSamples, 'wall'),
			loadCpuMs: statistics(loadSamples, 'cpu'),
			saveMs: statistics(saveSamples, 'wall'),
			saveCpuMs: statistics(saveSamples, 'cpu'),
		}),
	);
}
