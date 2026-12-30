import assert from 'node:assert/strict';
import test from 'node:test';
import { indexZipArchive, writeZipIncremental } from 'ooxml-core/opc';
import { archiveFiles } from './archive-files.js';
import { readProjectArchive } from './project-archive-worker.js';
import { planProjectFiles, projectLabel, restoreProject } from './project-restore.js';
import { createStarter } from './starters.js';

const archive = async (entries, level = 0) =>
	new File(
		[await writeZipIncremental(null, new Map(entries), undefined, { level })],
		'Transfer.zip',
	);

test('Download ZIP can travel to a new profile without library metadata, secrets or linked storage', async () => {
	const originals = await Promise.all(
		[
			['project-brief', 'Plan.docx'],
			['budget', 'Spending.xlsx'],
			['project-update', 'Overview.pptx'],
			['organization-chart', 'Team.vsdx'],
		].map(async ([id, name]) => ({
			id,
			name,
			bytes: await createStarter(id),
			sourceUrl: 'private',
			cloud: { providerId: 'private' },
		})),
	);
	const zip = await archiveFiles(
		originals.map((doc) => doc.id),
		{
			sessions: new Map(),
			export: (id) => originals.find((doc) => doc.id === id),
		},
		'Workshop',
	);
	const files = await readProjectArchive(new File([zip.bytes], zip.name));
	assert.deepEqual(
		files.map((entry) => entry.kind),
		['docx', 'xlsx', 'pptx', 'vsdx'],
	);
	for (const [i, file] of files.entries()) {
		assert.deepEqual(Object.keys(file).sort(), ['bytes', 'kind', 'name']);
		assert.equal(file.name, originals[i].name);
		assert.deepEqual(file.bytes, originals[i].bytes);
		assert.equal(
			file.bytes.buffer.byteLength,
			file.bytes.byteLength,
			'one buffer per library record',
		);
	}
	const { project, saved } = setup();
	const result = await project.restore('Workshop', planProjectFiles(files, []));
	assert.deepEqual(
		result.files,
		saved.map((doc) => doc.id),
	);
	for (const [i, copy] of saved.entries()) {
		assert.notEqual(copy.id, originals[i].id);
		assert.equal(copy.revision, 1);
		assert.deepEqual(copy.bytes, files[i].bytes);
		assert.equal(copy.sourceUrl, undefined);
		assert.equal(copy.cloud, undefined);
	}
});

test('unreadable, empty, nested or mislabeled archives stop before offering any partial import', async () => {
	const doc = await createStarter('meeting-notes');
	const valid = ['Notes.docx', doc];
	const bad = [
		[],
		[valid, ['Sample.txt', 'text']],
		[['folder/Notes.docx', doc]],
		[['Notes.xlsx', doc]],
		[valid, ['Other.pptx', 'invalid']],
		Array.from({ length: 101 }, (_, i) => ['A' + i + '.docx', '']),
	];
	for (const entries of bad) await assert.rejects(readProjectArchive(await archive(entries)));
	const compressed = await readProjectArchive(await archive([valid], 6));
	assert.deepEqual(compressed[0].bytes, doc);
	const bytes = new Uint8Array(await (await archive([valid])).arrayBuffer());
	bytes[indexZipArchive(bytes).entries.get('Notes.docx').dataOffset] ^= 1;
	await assert.rejects(readProjectArchive(new File([bytes], 'Corrupt.zip')));
	let read = false;
	await assert.rejects(
		readProjectArchive({
			size: 130 * 1024 * 1024,
			arrayBuffer() {
				read = true;
			},
		}),
		/128/,
	);
	assert.equal(read, false);
});

test('project import distinguishes a missing file from damage inside the archive', async () => {
	const zip = await archive([['Notes.docx', await createStarter('meeting-notes')]]);
	let attempts = 0;
	const [notes] = await readProjectArchive({
		size: zip.size,
		arrayBuffer() {
			if (!attempts++) throw new DOMException('Not ready', 'NotFoundError');
			return zip.arrayBuffer();
		},
	});
	assert.equal(notes.name, 'Notes.docx');
	assert.equal(attempts, 2);
	await assert.rejects(
		readProjectArchive({
			size: zip.size,
			arrayBuffer() {
				throw new DOMException('Private path', 'NotFoundError');
			},
		}),
		{ message: 'Office could not read this ZIP. Choose it again or try a local copy.' },
	);
});

test('the proposed names reserve existing names, including other files in this batch', () => {
	const inputs = [{ name: 'Plan.docx' }, { name: 'Plan (2).docx' }, { name: 'Notes.xlsx' }];
	const plan = planProjectFiles(inputs, [{ name: 'PLAN.docx' }]);
	assert.deepEqual(
		plan.map((file) => file.name),
		['Plan (3).docx', 'Plan (2).docx', 'Notes.xlsx'],
	);
	assert.equal(inputs[0].name, 'Plan.docx');
	assert.equal(projectLabel('Costs.zip', [{ name: 'Costs' }]), 'Costs (2)');
	assert.ok(projectLabel('x'.repeat(110) + '.zip', []).length <= 80);
});

function setup() {
	const saved = [];
	const store = {
		listInfo: async () => saved,
		commit: async (changes) => {
			for (const { document, expected } of changes) {
				assert.equal(expected, 0);
				saved.push(document);
			}
		},
	};
	const library = { projects: [], save: (p) => ({ ...p, id: 'group' }) };
	return { project: restoreProject(store, () => library), library, store, saved };
}
const copies = [{ name: 'Plan.docx', kind: 'docx', bytes: Uint8Array.of(1) }];

test('a failed group write retries with the same committed copies and leaves other files alone', async () => {
	const { project, saved, library } = setup();
	const write = library.save;
	library.save = () => {
		throw new Error('PRIVATE information');
	};
	await assert.rejects(project.restore('Brief', copies), /My files/);
	assert.equal(project.imported, true);
	assert.equal(saved.length, 1);
	library.save = write;
	const result = await project.restore('Renamed', copies);
	assert.equal(saved.length, 1);
	assert.deepEqual(result.files, [saved[0].id]);
});

test('duplicate projects, new file collisions, cancellation and failed commits never replace a file', async () => {
	const { project, saved, library, store } = setup();
	library.projects.push({ name: 'Brief' });
	await assert.rejects(project.restore('brief', copies), /already/);
	await assert.rejects(project.restore('  ', copies));
	saved.push({ id: 'else', name: 'Plan.docx' });
	await assert.rejects(project.restore('Second', copies), /changed/);
	assert.equal(saved.length, 1);
	saved.length = 0;
	assert.equal(await project.restore('Second', copies, () => false), undefined);
	assert.equal(saved.length, 0);
	store.commit = () => {
		throw new DOMException('Abort', 'AbortError');
	};
	await assert.rejects(project.restore('Second', copies), /No files/);
	assert.equal(project.imported, false);
	assert.equal(saved.length, 0);
});
