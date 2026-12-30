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
