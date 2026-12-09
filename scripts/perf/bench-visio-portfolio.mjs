import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { readArchitectureFixture, verifySavedParts } from './bench-visio.mjs';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const VISIO = new URL('src/core/dist/visio/index.mjs', ROOT);
const OPC = new URL('src/core/dist/opc/index.mjs', ROOT);
const PAGE_LIST = 'visio/pages/pages.xml';
const RELATIONSHIPS = 'visio/pages/_rels/pages.xml.rels';
const CONTENT_TYPES = '[Content_Types].xml';
const SOURCE_PAGE = 'visio/pages/page2.xml';
const SOURCE_RELS = 'visio/pages/_rels/page2.xml.rels';
const LABEL = 'Application subnet';
const REVISED_LABEL = 'Application subnet (approved & live)';
const FIXED_DATE = new Date('2000-01-01T12:00:00Z');
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

function appendBeforeClose(xml, closing, items) {
	assert.ok(xml.endsWith(closing), 'Missing fixture closing tag ' + closing);
	return xml.slice(0, -closing.length) + items.join('') + closing;
}

export function makePortfolio(opc, sample, clones) {
	const archive = opc.indexZipArchive(sample.input);
	assert.ok(archive, 'Missing architecture ZIP');
	const read = (name) => {
		const part = archive.entries.get(name);
		assert.ok(part, 'Missing fixture part ' + name);
		return opc.inflateZipEntry(part, { verifyCrc: true });
	};
	const decoder = new TextDecoder();
	const xml = (name) => decoder.decode(read(name));
	const listing = xml(PAGE_LIST);
	const template = listing.match(/<Page ID="1" [\s\S]+?<\/Page>/u)?.[0];
	assert.ok(template?.includes('r:id="rIdPage1"'), 'Missing deployment page entry');
	const contentType = xml(CONTENT_TYPES);
	const relationships = xml(RELATIONSHIPS);
	const sourceData = read(SOURCE_PAGE);
	const sourceRelationships = read(SOURCE_RELS);
	const entries = [];
	const overrides = [];
	const relations = [];
	const updates = new Map();
	const pages = [...sample.info.pages];

	// Reuse the authored deployment geometry, connectors, layers and masters for each site.
	// Give each instance its own page, relationship and part; they share one title-block background.
	for (let i = 0; i < clones; i++) {
		const id = String(3 + i);
		const name = 'Deployment site ' + String(i + 1).padStart(2, '0');
		const filename = 'page' + (4 + i) + '.xml';
		const rel = 'rIdPerf' + id;
		const part = 'visio/pages/' + filename;
		pages.push({ id, name, shapes: 61, connectors: 34 });
		entries.push(
			template
				.replace('ID="1"', 'ID="' + id + '"')
				.replaceAll('="Deployment network"', '="' + name + '"')
				.replace('r:id="rIdPage1"', 'r:id="' + rel + '"'),
		);
		relations.push(
			'<Relationship Id="' +
				rel +
				'" Type="http://schemas.microsoft.com/visio/2010/relationships/page" Target="' +
				filename +
				'"/>',
		);
		overrides.push(
			'<Override PartName="/' + part + '" ContentType="application/vnd.ms-visio.page+xml"/>',
		);
		updates.set(part, sourceData);
		updates.set('visio/pages/_rels/' + filename + '.rels', sourceRelationships);
	}
	updates.set(PAGE_LIST, appendBeforeClose(listing, '</Pages>', entries));
	updates.set(CONTENT_TYPES, appendBeforeClose(contentType, '</Types>', overrides));
	updates.set(RELATIONSHIPS, appendBeforeClose(relationships, '</Relationships>', relations));
	const input = opc.writeZipIncrementalSync(archive, updates, undefined, { date: FIXED_DATE });
	const editPage = 3 + Math.floor(clones / 2);
	return {
		input,
		pages,
		target: {
			id: String(editPage),
			part: 'visio/pages/page' + (editPage + 1) + '.xml',
			shapeId: '3',
		},
	};
}

function pageFacts({ id, name, shapes, connectors }) {
	return { id, name, shapes: shapes.length, connectors: connectors.length };
}

function verifyModel(drawing, portfolio, label) {
	for (const page of drawing.pages)
		if (page.id !== '2')
			assert.equal(page.backgroundPageId, '2', 'Shared title-block background was lost');
	assert.ok(drawing.masters?.length, 'Drawing masters were lost');
	assert.deepEqual(
		drawing.pages.map(pageFacts),
		portfolio.pages,
		'Page or shape inventory changed',
	);
	assert.equal(
		drawing.pages
			.find(({ id }) => id === portfolio.target.id)
			?.shapes.find(({ id }) => id === portfolio.target.shapeId)?.text?.plainText,
		label,
		'The target label did not round-trip',
	);
}

export function verifyPageReuse(opened, merged, targetId) {
	assert.equal(merged.pages.length, opened.pages.length, 'Page inventory changed');
	let reusedPages = 0;
	for (const [i, page] of opened.pages.entries()) {
		if (page.id === targetId) {
			assert.notEqual(merged.pages[i], page, 'The edited page was not reparsed');
		} else {
			assert.equal(merged.pages[i], page, 'Unchanged page object was replaced: ' + page.id);
			reusedPages++;
		}
	}
	assert.equal(reusedPages, opened.pages.length - 1, 'The target page is missing');
	return reusedPages;
}

const timingSet = () => ({ open: [], editAndSave: [], incrementalReopen: [], fullReopen: [] });

async function runPortfolio(visio, opc, portfolio, runs) {
	const { input, target } = portfolio;
	const base = opc.indexZipArchive(input);
	assert.ok(base?.entries.has(target.part), 'Target must exist in the package');
	const first = timingSet();
	const warm = timingSet();
	let evidence;
	for (let i = 0; i <= runs; i++) {
		const samples = i === 0 ? first : warm;
		const documentCache = {};
		const opened = await time(() => visio.parseVsdx(input, { documentCache }), samples.open);
		verifyModel(opened, portfolio, LABEL);
		const oldCache = documentCache.entry;
		assert.ok(oldCache, 'Initial open did not populate document cache');
		const saved = await time(
			() =>
				visio.editVsdx(
					input,
					[
						{
							type: 'replace-plain-text',
							pageId: target.id,
							shapeId: target.shapeId,
							text: REVISED_LABEL,
						},
					],
					{ now: FIXED_DATE },
				),
			samples.editAndSave,
		);
		const fullRead = () => time(() => visio.parseVsdx(saved.bytes), samples.fullReopen);
		const changedPageRead = () =>
			time(
				() => visio.parseVsdxPages(saved.bytes, opened, [target.id], { documentCache }),
				samples.incrementalReopen,
			);
		let full;
		let merged;
		// Alternate which parse runs first, rather than always warming one path with the other.
		if (i % 2 === 0) {
			merged = await changedPageRead();
			full = await fullRead();
		} else {
			full = await fullRead();
			merged = await changedPageRead();
		}
		assert.ok(merged, 'The changed-page route fell back to a whole read');
		verifyModel(full, portfolio, REVISED_LABEL);
		assert.deepEqual(merged, full, 'Changed-page reopen differs from a complete read');
		assert.equal(documentCache.entry, oldCache, 'Document cache object was replaced');
		const preserved = verifySavedParts(
			base,
			opc.indexZipArchive(saved.bytes),
			saved.changedParts,
			target.part,
		);
		const proof = {
			...preserved,
			editedPart: target.part,
			reusedPages: verifyPageReuse(opened, merged, target.id),
			savedBytes: saved.bytes.byteLength,
			savedSha256: sha256(saved.bytes),
			documentSha256: sha256(JSON.stringify(full)),
		};
		if (evidence) assert.deepEqual(proof, evidence, 'Output changed across samples');
		evidence = proof;
	}
	return {
		evidence,
		firstPasses: 1,
		warmRuns: runs,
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
	const clones = new Map([
		['small', 2],
		['large', 28],
	]).get(values.fixture);
	if (!clones) throw new RangeError('--fixture must be small or large');
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 30)
		throw new RangeError('--runs must be an integer between 1 and 30');
	const opc = await import(OPC.href);
	const visio = await import(VISIO.href);
	const sample = readArchitectureFixture();
	const portfolio = makePortfolio(opc, sample, clones);
	const report = {
		benchmark: 'visio-portfolio-edit-reopen-v1',
		revision: execFileSync('git', ['rev-parse', 'HEAD'], { cwd: ROOT, encoding: 'utf8' }).trim(),
		metadata: {
			node: process.version,
			platform: process.platform,
			osRelease: release(),
			arch: process.arch,
			zlib: process.versions.zlib,
			cpu: cpus()[0]?.model.trim(),
			logicalCpus: availableParallelism(),
			lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
			visioEntrySha256: sha256(readFileSync(VISIO)),
			opcEntrySha256: sha256(readFileSync(OPC)),
		},
		fixture: {
			source: sample.info,
			bytes: portfolio.input.byteLength,
			sha256: sha256(portfolio.input),
			pages: portfolio.pages.length,
			topLevelShapes: portfolio.pages.reduce((sum, page) => sum + page.shapes, 0),
			connectors: portfolio.pages.reduce((sum, page) => sum + page.connectors, 0),
		},
		...(await runPortfolio(visio, opc, portfolio, runs)),
	};
	console.log(JSON.stringify(report, null, 2));
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
