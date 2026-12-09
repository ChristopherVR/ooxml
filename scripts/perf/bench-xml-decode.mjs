import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { wordBodyFixture } from './bench-xml.mjs';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const ENTRY = new URL('src/core/dist/xml/index.mjs', ROOT);
const ENCODINGS = ['utf-8', 'utf-16le', 'utf-16be'];
const BOMS = {
	'utf-8': [0xef, 0xbb, 0xbf],
	'utf-16le': [0xff, 0xfe],
	'utf-16be': [0xfe, 0xff],
};
const LABEL = 'Zürich · Αθήνα · 台北 · 𝄞 · UTF-16';
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

export function xmlDecodeCases(paragraphs) {
	const utf8 = wordBodyFixture(paragraphs).source.replaceAll('Zürich', LABEL);
	return ENCODINGS.flatMap((encoding) => {
		const isUtf8 = encoding === 'utf-8';
		const strict = isUtf8
			? utf8
			: utf8.replace('encoding="UTF-8"', 'encoding="' + encoding.toUpperCase() + '"');
		const content = Buffer.from(strict, isUtf8 ? 'utf8' : 'utf16le');
		if (encoding === 'utf-16be') content.swap16();
		return [false, true].map((bom) => ({
			encoding,
			bom,
			input: bom ? Buffer.concat([Buffer.from(BOMS[encoding]), content]) : content,
			strict,
			resaved: Buffer.from(isUtf8 && bom ? '\uFEFF' + utf8 : utf8, 'utf8'),
		}));
	});
}

export async function benchmarkXmlDecode(xml, { paragraphs, runs }) {
	const cases = xmlDecodeCases(paragraphs).map((fixture) => ({
		...fixture,
		timing: { strictRead: [], normalizeForSave: [] },
	}));
	for (const fixture of cases)
		assert.equal(xml.xmlEncodingOf(fixture.input), fixture.encoding, 'Wrong source encoding');

	for (let round = 0; round <= runs; round++) {
		for (let offset = 0; offset < cases.length; offset++) {
			const index = (offset + round) % cases.length;
			const { input, strict, resaved, timing, encoding, bom } = cases[index];
			const read = async () => {
				const actual = await time(() => xml.decodeXmlBytes(input), timing.strictRead);
				assert.ok(actual === strict, 'Strict XML decode changed ' + encoding + ' BOM=' + bom);
			};
			const normalize = async () => {
				const actual = await time(
					() => Buffer.from(xml.decodeXmlPartText(input), 'utf8'),
					timing.normalizeForSave,
				);
				assert.ok(actual.equals(resaved), 'UTF-8 resave changed ' + encoding + ' BOM=' + bom);
			};
			for (const measure of (index + round) % 2 === 0 ? [read, normalize] : [normalize, read])
				await measure();
		}
	}
	return {
		paragraphs,
		warmRunsPerCase: runs,
		cases: cases.map(({ encoding, bom, input, strict, resaved, timing }) => ({
			encoding,
			bom,
			input: { bytes: input.byteLength, sha256: sha256(input) },
			strictRead: { utf16Units: strict.length, sha256OfUtf8Text: sha256(strict) },
			resaved: { bytes: resaved.byteLength, sha256: sha256(resaved) },
			timing: {
				firstMeasured: summarizeTimings(
					Object.fromEntries(
						Object.entries(timing).map(([name, samples]) => [name, samples.slice(0, 1)]),
					),
				),
				warm: summarizeTimings(
					Object.fromEntries(
						Object.entries(timing).map(([name, samples]) => [name, samples.slice(1)]),
					),
				),
			},
		})),
	};
}

function positiveInteger(value, maximum, name) {
	const parsed = Number(value);
	if (!/^[1-9]\d*$/u.test(value) || !Number.isSafeInteger(parsed) || parsed > maximum)
		throw new RangeError(name + ' must be an integer between 1 and ' + maximum);
	return parsed;
}

async function main() {
	const { values } = parseArgs({
		options: {
			paragraphs: { type: 'string', default: '12000' },
			runs: { type: 'string', default: '5' },
		},
	});
	const paragraphs = positiveInteger(values.paragraphs, 16000, '--paragraphs');
	const runs = positiveInteger(values.runs, 30, '--runs');
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const result = await benchmarkXmlDecode(await import(ENTRY.href), { paragraphs, runs });
	console.log(
		JSON.stringify(
			{
				benchmark: 'xml-part-encoding-normalization-v1',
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
