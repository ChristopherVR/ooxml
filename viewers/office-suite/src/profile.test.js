import assert from 'node:assert/strict';
import { test } from 'node:test';

import { avatar, unsavedFeedback } from './profile.js';

test('an avatar shows initials without text, so its button is named by the profile name', () => {
	const html = avatar({ name: 'Alex Morgan', photo: '' });
	assert.equal(html, '<span class="avatar" aria-hidden="true" data-initials="AM"></span>');
});

test('an avatar with a photo shows the photo and no initials', () => {
	const html = avatar({ name: 'Alex Morgan', photo: 'data:image/png;base64,AAAA' }, true);
	assert.doesNotMatch(html, /data-initials/u);
	assert.match(html, /<img src="data:image\/png;base64,AAAA" alt="" \/>/u);
});

test('a presentation that cannot be saved is to be closed, not saved, before switching', () => {
	const refusal = Object.assign(new Error('refused'), { incomplete: 'Deck.pptx' });
	const feedback = unsavedFeedback(refusal, 'switching workspaces');
	assert.match(feedback, /^Deck\.pptx did not finish loading.*Close that presentation/u);
	assert.doesNotMatch(feedback, /Save them/u);
	assert.match(
		unsavedFeedback(new Error('disk'), 'switching workspaces'),
		/Save them and try again/u,
	);
});
