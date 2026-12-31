import test from 'node:test';
import assert from 'node:assert/strict';
import { offlineReply } from './offline.js';
import { ACTIONS_FENCE } from './protocol.js';
import { preflightActions } from '../ai-operations.js';

/** The changes the offline preview proposes for `files` when asked to title-case them. */
async function proposed(files) {
	const full = await offlineReply({
		messages: [{ role: 'user', content: 'User request: Title-case these files' }],
		context: { files },
		signal: new AbortController().signal,
		onText: () => {},
		animate: false,
	});
	const start = full.indexOf('```' + ACTIONS_FENCE);
	if (start < 0) return [];
	const body = full.slice(full.indexOf('\n', start) + 1, full.lastIndexOf('```'));
	return JSON.parse(body).changes;
}

test('the offline preview title-cases text in every product and leaves formulas alone', async () => {
	const changes = await proposed([
		{
			id: 'book',
			kind: 'xlsx',
			content: {
				sheets: [
					{
						index: 0,
						name: 'Budget',
						cells: [
							{ address: 'A1', value: 'launch budget' },
							{ address: 'A2', value: 42 },
							{ address: 'A3', value: 'total cost', formula: 'LOWER("TOTAL COST")' },
							{ address: 'A4', value: 'Already Done' },
						],
					},
				],
			},
		},
		{
			id: 'drawing',
			kind: 'vsdx',
			content: {
				pages: [
					{
						id: '0',
						shapes: [
							{ id: '1', text: 'start here', children: [{ id: '2', text: 'inner step' }] },
							{ id: '3', text: '', children: [] },
						],
					},
				],
			},
		},
	]);
	assert.deepEqual(changes, [
		{
			documentId: 'book',
			type: 'cells',
			sheetIndex: 0,
			cells: [{ address: 'A1', input: 'Launch Budget' }],
		},
		{ documentId: 'drawing', type: 'shape_text', pageId: '0', shapeId: '1', text: 'Start Here' },
		{ documentId: 'drawing', type: 'shape_text', pageId: '0', shapeId: '2', text: 'Inner Step' },
	]);
});

test('a delayed preview catches up in one tick without exposing a partial action', async (t) => {
	t.mock.timers.enable({ apis: ['setTimeout'] });
	let elapsed = 0;
	t.mock.method(performance, 'now', () => elapsed);
	const frames = [];
	const response = offlineReply({
		messages: [{ content: 'Make a budget workbook for a team offsite' }],
		signal: new AbortController().signal,
		onText: (text) => frames.push(text),
	});
	assert.equal(frames.length, 1);
	assert.ok(!frames[0].includes(ACTIONS_FENCE));
	elapsed = 20000;
	t.mock.timers.tick(elapsed);
	await Promise.resolve();
	assert.ok(frames.at(-1).includes(ACTIONS_FENCE));
	assert.deepEqual(frames, [frames[0], await response]);
});

test('stopping a delayed preview prevents the final action from being sent', async (t) => {
	t.mock.timers.enable({ apis: ['setTimeout'] });
	const controller = new AbortController();
	const frames = [];
	const response = offlineReply({
		messages: [{ content: 'Make a budget workbook for a team offsite' }],
		signal: controller.signal,
		onText: (text) => frames.push(text),
	});
	controller.abort();
	t.mock.timers.tick(20000);
	await assert.rejects(response, { name: 'AbortError' });
	assert.equal(frames.length, 1);
	assert.ok(!frames[0].includes(ACTIONS_FENCE));
});

test('the offline sample deck shows several layouts and builds', async () => {
	const reply = await offlineReply({
		messages: [
			{ role: 'user', content: 'User request: Create a presentation about our product launch' },
		],
		context: {},
		signal: new AbortController().signal,
		onText: () => {},
		animate: false,
	});
	const body = reply.slice(
		reply.indexOf('{', reply.indexOf(ACTIONS_FENCE)),
		reply.lastIndexOf('```'),
	);
	const { create } = JSON.parse(body);
	assert.ok(create[0].theme);
	assert.ok(create[0].slides.some((slide) => slide.steps));
	assert.ok(create[0].slides.some((slide) => slide.columns));
	await preflightActions({ create });
});
