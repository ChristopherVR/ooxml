import assert from 'node:assert/strict';
import test from 'node:test';
import {
	fileSize,
	incompleteSearch,
	libraryScope,
	libraryResults,
	revealMatch,
	searchProgress,
	unusedName,
} from './library-model.js';

const files = [
	{ id: 'a', kind: 'docx', name: 'Plan 10.docx', modified: 3, size: 1024 },
	{ id: 'b', kind: 'docx', name: 'plan 2.docx', modified: 1, size: 1024 },
	{ id: 'c', kind: 'xlsx', name: 'Estimates.xlsx', modified: 2, size: 4096 },
	{ id: 'd', kind: 'xlsx', parent: { id: 'a' }, name: 'plan.xlsx', modified: 4, size: 2048 },
];
const ids = (list) => list.map((file) => file.id);

test('Home and Favourites exclude embedded files and respect the app filter', () => {
	const favourites = new Set(['a', 'c', 'd']);
	assert.deepEqual(ids(libraryScope(files, {})), ['a', 'c', 'b']);
	assert.deepEqual(ids(libraryScope(files, { favourites })), ['a', 'c']);
	assert.deepEqual(ids(libraryScope(files, { favourites, kind: 'docx' })), ['a']);
	assert.deepEqual(ids(libraryScope(files, { favourites, kind: 'pptx' })), []);
	assert.deepEqual(ids(files), ['a', 'b', 'c', 'd']);
});

test('projects retain only present, top-level members in the chosen app', () => {
	const project = { files: ['deleted', 'd', 'c', 'a', 'a'] };
	assert.deepEqual(ids(libraryScope(files, { project })), ['a', 'c']);
	assert.deepEqual(ids(libraryScope(files, { project, kind: 'xlsx' })), ['c']);
	assert.deepEqual(ids(libraryScope(files, { project: { files: [] } })), []);
});

test('one result per in-scope file, whether the name, content or both match', () => {
	const scope = libraryScope(files, { favourites: new Set(['a', 'c']) });
	const matches = new Map(files.map((file) => [file.id, { excerpt: 'plan' }]));
	assert.deepEqual(ids(libraryResults(scope, 'PLAN', matches)), ['a', 'c']);
	assert.deepEqual(ids(libraryResults(scope, 'PLAN', new Map())), ['a']);
	assert.deepEqual(ids(libraryResults(scope, '未知', new Map())), []);
});

test('sort by date, natural name or size without changing search priority', () => {
	const scope = libraryScope(files, {});
	const sorted = (by) => ids(libraryResults(scope, '', new Map(), by));
	assert.deepEqual(sorted('oldest'), ['b', 'c', 'a']);
	assert.deepEqual(sorted('name'), ['c', 'b', 'a']);
	assert.deepEqual(sorted('reverse'), ['a', 'b', 'c']);
	assert.deepEqual(sorted('size'), ['c', 'a', 'b']);
	assert.deepEqual(sorted('newest'), ['a', 'c', 'b']);
	assert.deepEqual(ids(scope), ['a', 'c', 'b']);
});

test('fresh names respect existing numbers, case, extension and deleted files', () => {
	const existing = [{ name: 'Brief.DOCX' }, { name: 'brief 2.docx' }, { name: 'BRIEF 4.docx' }];
	assert.equal(unusedName(existing, 'Brief', 'docx'), 'Brief 3.docx');
	assert.equal(unusedName(existing, 'Brief', 'pptx'), 'Brief.pptx');
	assert.equal(unusedName(existing, 'Brief', 'docx', true), 'Brief 1.docx');
	assert.equal(unusedName(files, 'Plan', 'docx', true), 'Plan 1.docx');
});

test('the size and search summaries distinguish bytes, partial reads and skipped files', () => {
	assert.deepEqual([0, 1023, 1025, 1024 * 1536].map(fileSize), ['0 B', '1023 B', '2 KB', '1.5 MB']);
	const status = { checked: 1, skipped: 2, partial: 1, total: 4, done: false };
	assert.equal(searchProgress(status), 'Searching saved copies… 3 of 4');
	assert.equal(
		searchProgress({ ...status, done: true }),
		'1 saved file checked · 1 partially read · 2 skipped',
	);
	assert.equal(
		searchProgress({ checked: 2, partial: 0, skipped: 0, done: true }),
		'2 saved files checked',
	);
});

test('only the same clean saved version can reveal a search target', () => {
	const reached = [];
	const target = { type: 'cells', sheetIndex: 2, cells: [{ address: 'B4' }] };
	const match = { revision: 4, target };
	const session = {
		doc: { revision: 4 },
		editor: {
			reveal: (hit) => reached.push(hit),
			view: { state: () => ({ format: { editing: false } }) },
		},
	};
	const library = { sessions: new Map([['book', session]]), isEdited: () => false };
	revealMatch(library, 'gone', match);
	revealMatch(library, 'book', { ...match, revision: 3 });
	revealMatch({ ...library, isEdited: () => true }, 'book', match);
	for (const flag of ['loading', 'preview', 'object']) {
		session[flag] = true;
		revealMatch(library, 'book', match);
		delete session[flag];
	}
	assert.deepEqual(reached, []);
	revealMatch(library, 'book', match);
	session.editor.view.state = () => ({ format: { editing: true } });
	revealMatch(library, 'book', match);
	assert.deepEqual(reached, [target]);
});

test('only a complete miss can rule out a phrase across the requested files', () => {
	const complete = { done: true, checked: 1, skipped: 0, partial: 0 };
	const partial = 'No matches in the text checked';
	assert.equal(incompleteSearch(complete), '');
	assert.equal(incompleteSearch({ ...complete, done: false, skipped: 1 }), '');
	assert.equal(incompleteSearch({ ...complete, partial: 1 }), partial);
	assert.equal(incompleteSearch({ ...complete, skipped: 1 }), partial);
	assert.equal(incompleteSearch(complete, 1), partial);
	assert.equal(
		incompleteSearch({ ...complete, checked: 0, skipped: 1 }),
		'Saved text could not be checked',
	);
});
