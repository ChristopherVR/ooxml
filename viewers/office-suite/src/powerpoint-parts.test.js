import assert from 'node:assert/strict';
import { test } from 'node:test';
import { pptxMessages } from './powerpoint-parts.js';

test('has a dictionary for each language but English, which is built in', async () => {
	for (const locale of [undefined, 'en', 'xx']) {
		assert.equal(await pptxMessages(locale), undefined);
	}
	const german = await pptxMessages('de');
	assert.equal(german['pptx.review.deleteInkMenu'], 'Freihand löschen');
});
