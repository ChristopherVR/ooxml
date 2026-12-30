import assert from 'node:assert/strict';
import test from 'node:test';
import { gatherContext } from './context.js';

function state(id, text) {
	return {
		selectedChannelId: id,
		messages: [
			{
				authorName: 'Sam',
				text,
				attachments: [{ name: 'Plan.docx', kind: 'docx', internal: 'private' }],
			},
		],
	};
}

test('a channel change during an attached file read cannot introduce a different conversation', async () => {
	let current = state('first', 'Allowed');
	const teams = { getState: () => current };
	const sessions = {
		async forContext() {
			current.messages[0].text = 'Reused object';
			current = state('other', 'Later channel');
		},
	};
	const { context, source } = await gatherContext({
		sessions,
		ids: ['file'],
		teams,
		channelId: 'first',
	});
	assert.deepEqual(context.teams, [
		{ author: 'Sam', text: 'Allowed', attachments: [{ name: 'Plan.docx', kind: 'docx' }] },
	]);
	assert.doesNotMatch(source, /Reused object|Later channel|private/u);
});

test('a channel that is no longer selected or was never requested supplies no messages', async () => {
	const teams = { getState: () => state('other', 'No permission') };
	for (const channelId of ['first', undefined]) {
		const { context, source } = await gatherContext({ ids: [], teams, channelId });
		assert.equal(context, null);
		assert.doesNotMatch(source, /No permission/u);
	}
});

/** Workbooks made by the core, kept as the sessions would hand them over. */
async function library(books) {
	const { createXlsxFromSheets } = await import('ooxml-core/automation');
	const docs = new Map();
	for (const [id, rows] of Object.entries(books))
		docs.set(id, {
			id,
			name: `${id}.xlsx`,
			kind: 'xlsx',
			revision: 1,
			bytes: rows && (await createXlsxFromSheets([{ name: 'Data', rows }])),
		});
	return {
		names: new Map([...docs].map(([id, d]) => [id, d.name])),
		sessions: {
			async forContext(id) {
				const doc = docs.get(id);
				if (doc && !doc.bytes) throw new Error('Damaged');
				return doc;
			},
		},
	};
}

test('a project reads each file once, and names the ones it could not read', async () => {
	const { sessions, names } = await library({
		costs: [['Venue', 10]],
		plan: [['Task']],
		bad: null,
	});
	const progress = [];
	const { context, docs, unread, partial } = await gatherContext({
		sessions,
		names,
		ids: ['costs'],
		projects: [{ name: 'Offsite', files: ['costs', 'plan', 'bad'] }],
		selection: { id: 'costs', sheetIndex: 0, sheet: 'Data', range: 'B1' },
		onProgress: (at, of) => progress.push(`${at}/${of}`),
	});
	assert.deepEqual(
		docs.map((d) => d.id),
		['costs', 'plan'],
	);
	assert.deepEqual(context.projects, ['Offsite']);
	assert.deepEqual(context.files[0].selection, { sheetIndex: 0, range: 'B1' });
	assert.ok(!('selection' in context.files[1]));
	assert.deepEqual([unread, context.unread], [['bad.xlsx'], ['bad.xlsx']]);
	assert.equal(partial, false);
	assert.deepEqual(progress, ['1/3', '2/3', '3/3']);
	// A file attached by itself still reports why it cannot be read.
	await assert.rejects(gatherContext({ sessions, names, ids: ['bad'] }), /Damaged/u);
});

test('files that do not fit give the room to the answer, and the reply is marked partial', async () => {
	const rows = (city) => Array.from({ length: 300 }, (_, i) => [`${city} ${i}`, i]);
	const north = rows('Oslo');
	north[250] = ['Lisbon exception', 77];
	const { sessions, names } = await library({ north, south: rows('Rome') });
	const { context, source, partial } = await gatherContext({
		sessions,
		names,
		ids: [],
		projects: [{ name: 'Sales', files: ['north', 'south'] }],
		prompt: 'What is the Lisbon exception?',
		maxChars: 9000,
	});
	assert.equal(partial, true);
	assert.ok(source.length <= 9000);
	const [first, second] = context.files.map((f) => f.content.sheets[0].cells);
	assert.ok(first.some((c) => c.value === 'Lisbon exception'));
	assert.ok(first.some((c) => c.value === 77));
	assert.ok(first.length > second.length);
});
