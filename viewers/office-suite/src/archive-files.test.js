import assert from 'node:assert/strict';
import { test } from 'node:test';
import { indexZipArchive, inflateZipEntry } from 'ooxml-core/opc';
import { archiveFiles } from './archive-files.js';

const file = (id, name = 'Notes.docx', bytes = Uint8Array.of(7)) => ({ id, name, bytes });
const workspace = (exportFile = file) => ({ sessions: new Map(), export: exportFile });

test('only selected exports enter the ZIP, in order, without saving edits or including source metadata', async () => {
	const original = file('one', 'Report.docx');
	const edited = file('one', 'Report-copy.docm', Uint8Array.of(42, 43));
	const saved = file('two', 'Plan.vsdx', Uint8Array.of(9, 10, 11));
	const selected = new Set(['one', 'two']);
	const events = [];
	const sessions = workspace(async (id) => {
		events.push('start ' + id);
		await Promise.resolve();
		events.push('finish ' + id);
		return {
			...(id === 'one' ? edited : saved),
			cloud: { providerId: 'PRIVATE' },
			sourceUrl: 'PRIVATE',
		};
	});
	sessions.sessions.set('one', { doc: original, version: 2, saved: 1 });
	sessions.sessions.set('other', { preview: true });
	const result = await archiveFiles(selected, sessions, undefined, (count, total) => {
		selected.clear();
		events.push(`${count}/${total}`);
	});
	assert.deepEqual(events, ['start one', 'finish one', '1/2', 'start two', 'finish two', '2/2']);
	assert.equal(result.name, 'Office files.zip');
	assert.ok(result.bytes instanceof Uint8Array);
	const zip = indexZipArchive(result.bytes);
	assert.deepEqual(zip.order, [edited.name, saved.name]);
	for (const entry of [edited, saved]) {
		const stored = zip.entries.get(entry.name);
		assert.equal(stored.method, 0);
		assert.deepEqual(inflateZipEntry(stored), entry.bytes);
	}
	assert.doesNotMatch(new TextDecoder().decode(result.bytes), /PRIVATE/u);
	assert.deepEqual(sessions.sessions.get('one'), {
		doc: file('one', 'Report.docx'),
		version: 2,
		saved: 1,
	});
});

async function pack(names, title) {
	const ids = names.map((_, i) => String(i));
	const sessions = workspace((id) => file(id, names[Number(id)], Uint8Array.of(Number(id))));
	const result = await archiveFiles(ids, sessions, title);
	const zip = indexZipArchive(result.bytes);
	assert.equal(zip.order.length, names.length);
	zip.order.forEach((name, i) =>
		assert.deepEqual(inflateZipEntry(zip.entries.get(name)), Uint8Array.of(i)),
	);
	return { name: result.name, entries: zip.order };
}

test('case, Unicode normalization, generated suffixes and sanitization never cause overwrites', async () => {
	const { entries } = await pack([
		'Café.xlsx',
		'CAFÉ (2).xlsx',
		'Cafe\u0301.XLSX',
		'Straße.docx',
		'STRASSE.docx',
		'Plan?.pptm',
		'Plan*.pptm',
		'Plan_.pptx',
	]);
	assert.deepEqual(entries, [
		'Café.xlsx',
		'CAFÉ (2).xlsx',
		'Café (3).XLSX',
		'Straße.docx',
		'STRASSE (2).docx',
		'Plan_.pptm',
		'Plan_ (2).pptm',
		'Plan_.pptx',
	]);
});

test('only portable leaf names survive in the ZIP and its own download name', async () => {
	const { name, entries } = await pack(
		[
			'..\\..\\private\\CON.docx',
			'/folder/a%2fb#c.xlsx',
			' C:\\folder\\x:y*.xlam',
			'..\u202eslides\u0000. .ppsx',
			'COM¹.extra.dotm',
			'..../.vstx',
		],
		'../private/ Budget:Q4.ZIP ',
	);
	assert.equal(name, 'Budget_Q4.zip');
	assert.deepEqual(entries, [
		'_CON.docx',
		'a_2fb_c.xlsx',
		'x_y_.xlam',
		'_slides_.ppsx',
		'_COM1.extra.dotm',
		'Document.vstx',
	]);
	assert.equal((await pack(['File.docx'], '...')).name, 'Office files.zip');
	assert.equal((await pack(['File.docx'], 'NUL')).name, '_NUL.zip');
});

test('long names fit a filename component without cutting off Unicode, suffixes or extensions', async () => {
	const long = 'A' + '📕'.repeat(120);
	const { name, entries } = await pack([long + '1.xlsm', long + '2.xlsm'], long);
	for (const entry of [name, ...entries]) {
		assert.ok(new TextEncoder().encode(entry).length <= 255);
		assert.ok(!entry.includes('\ufffd'));
	}
	assert.match(entries[0], /📕\.xlsm$/u);
	assert.match(entries[1], /📕 \(2\)\.xlsm$/u);
	assert.match(name, /📕\.zip$/u);
});

test('invalid selections stop before reading any document', async () => {
	let reads = 0;
	const sessions = workspace(() => {
		reads++;
	});
	for (const ids of [
		[],
		'one',
		['one', 'one'],
		['ok', 'https://drive/item'],
		['../file'],
		[''],
		[null],
		[{ id: 'one' }],
	])
		await assert.rejects(archiveFiles(ids, sessions), /Select/u);
	await assert.rejects(
		archiveFiles(
			Array.from({ length: 101 }, (_, i) => String(i)),
			sessions,
		),
		/100 files/u,
	);
	assert.equal(reads, 0);
});

test('all 100 selected files fit even when they have the same name', async () => {
	const { entries } = await pack(Array(100).fill('Report.docx'));
	assert.equal(entries[0], 'Report.docx');
	assert.equal(entries[99], 'Report (100).docx');
});

test('a missing, mismatched or failed export stops the entire download without leaking details', async () => {
	for (const missing of [
		() => undefined,
		() => file('another'),
		() => file('b', 'NotOffice.exe'),
		() => file('b', 'Empty.docx', new Uint8Array()),
		() => {
			throw new Error('PRIVATE');
		},
	]) {
		const log = [];
		const sessions = workspace((id) => {
			log.push(id);
			return id === 'b' ? missing() : file(id);
		});
		await assert.rejects(
			archiveFiles(['a', 'b', 'c'], sessions, undefined, (n) => log.push(n)),
			(error) => {
				assert.match(error.message, /selected file/u);
				assert.doesNotMatch(error.message, /PRIVATE/u);
				return true;
			},
		);
		assert.deepEqual(log, ['a', 1, 'b']);
	}
});

test('an incomplete deck or pending suggestion blocks even if the state changes during export', async () => {
	for (const [flag, reason] of [
		['preview', /reviewing/u],
		['incomplete', /loading/u],
	]) {
		let reads = 0;
		const open = { [flag]: true };
		const sessions = workspace((id) => {
			reads++;
			open[flag] = true;
			return file(id);
		});
		sessions.sessions.set('a', open);
		await assert.rejects(archiveFiles(['a'], sessions), reason);
		assert.equal(reads, 0);
		open[flag] = false;
		await assert.rejects(archiveFiles(['a'], sessions), reason);
		assert.equal(reads, 1);
	}
});

test('the aggregate size guard applies to the exported bytes and stops before writing a ZIP', async () => {
	const bytes = new Uint8Array(2 * 1024 * 1024);
	const sessions = workspace((id) => file(id, 'Report' + id + '.pptx', bytes));
	const ids = Array.from({ length: 66 }, (_, i) => String(i));
	let progress;
	await assert.rejects(
		archiveFiles(ids, sessions, 'Large', (n) => {
			progress = n;
		}),
		/128 MB/u,
	);
	assert.equal(progress, 64);
});
