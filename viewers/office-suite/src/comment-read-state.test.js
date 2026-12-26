import assert from 'node:assert/strict';
import { test } from 'node:test';
import { commentReadState } from './comment-read-state.js';

test('keeps what each profile has read apart', async () => {
	// Without IndexedDB (as here) the store lasts until the page closes.
	const work = commentReadState('work');
	assert.equal(commentReadState('work'), work);
	await work.markRead(['a']);
	assert.deepEqual([...(await commentReadState('work').read(['a', 'b']))], ['a']);
	assert.deepEqual([...(await commentReadState('home').read(['a']))], []);
});
