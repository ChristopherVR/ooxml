import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { makePortfolio, verifyPageReuse } from './bench-visio-portfolio.mjs';

test('each copied drawing page receives its own part and page ID', () => {
	const entries = new Map([
		[
			'visio/pages/pages.xml',
			'<Pages><Page ID="1" Name="Deployment network" NameU="Deployment network" BackPage="2"><Rel r:id="rIdPage1"/></Page></Pages>',
		],
		['[Content_Types].xml', '<Types></Types>'],
		['visio/pages/_rels/pages.xml.rels', '<Relationships></Relationships>'],
		['visio/pages/page2.xml', '<PageContents>model</PageContents>'],
		['visio/pages/_rels/page2.xml.rels', '<Relationships>masters</Relationships>'],
	]);
	const seed = new Uint8Array([9, 8, 7]);
	let written;
	const opc = {
		indexZipArchive(input) {
			assert.equal(input, seed);
			return { entries };
		},
		inflateZipEntry(entry) {
			return Buffer.from(entry);
		},
		writeZipIncrementalSync(_archive, updates) {
			written = updates;
			return new Uint8Array([1]);
		},
	};
	const sample = { input: seed, info: { pages: [{ id: '0' }, { id: '1' }, { id: '2' }] } };
	const portfolio = makePortfolio(opc, sample, 2);
	assert.deepEqual(
		portfolio.pages.map(({ id }) => id),
		['0', '1', '2', '3', '4'],
	);
	assert.deepEqual(portfolio.target, { id: '4', shapeId: '3', part: 'visio/pages/page5.xml' });
	for (const [id, filename] of [
		['3', 'page4.xml'],
		['4', 'page5.xml'],
	]) {
		const part = 'visio/pages/' + filename;
		assert.match(written.get('[Content_Types].xml'), new RegExp('PartName="/' + part + '"'));
		assert.match(
			written.get('visio/pages/pages.xml'),
			new RegExp('<Page ID="' + id + '"[^>]+BackPage="2">'),
		);
		assert.match(
			written.get('visio/pages/_rels/pages.xml.rels'),
			new RegExp('Id="rIdPerf' + id + '"[^>]+Target="' + filename + '"'),
		);
		assert.equal(written.get(part).toString(), '<PageContents>model</PageContents>');
		assert.equal(
			written.get('visio/pages/_rels/' + filename + '.rels').toString(),
			'<Relationships>masters</Relationships>',
		);
	}
});

test('incremental reopen must replace exactly the selected page object', () => {
	const first = { id: '3' };
	const target = { id: '4' };
	const last = { id: '5' };
	const before = { pages: [first, target, last] };
	assert.equal(verifyPageReuse(before, { pages: [first, { ...target }, last] }, '4'), 2);
	assert.throws(() => verifyPageReuse(before, before, '4'), /was not reparsed/);
	assert.throws(
		() => verifyPageReuse(before, { pages: [{ ...first }, { ...target }, last] }, '4'),
		/Unchanged page object was replaced/,
	);
	assert.throws(() => verifyPageReuse(before, { pages: [first, last] }, '4'), /inventory/);
});

test('validates fixture choice and run count before loading the built engine', () => {
	const script = fileURLToPath(new URL('./bench-visio-portfolio.mjs', import.meta.url));
	for (const [flag, value, error] of [
		['--fixture', 'extra', /--fixture must be small or large/],
		['--runs', '0', /--runs must be an integer/],
		['--runs', '31', /--runs must be an integer/],
	]) {
		const result = spawnSync(process.execPath, [script, flag, value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, error);
	}
});
