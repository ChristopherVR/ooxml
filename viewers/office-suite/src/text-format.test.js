import test from 'node:test';
import assert from 'node:assert/strict';
import { canFormat, formatChoices } from './text-format.js';

test('text formatting observes read-only, disabled and unsupported commands', () => {
	const word = { canEdit: true, onBold() {}, onFontSizeChange() {} };
	assert.equal(canFormat(word, 'bold'), true);
	assert.equal(canFormat(word, 'italic'), false);
	assert.equal(canFormat({ ...word, canEdit: false }, 'bold'), false);
	assert.equal(canFormat({ ...word, enabled: { fontSize: false } }, 'fontSize'), false);
	assert.equal(canFormat({ ...word, enabled: { fontSize: true } }, 'fontSize'), true);
	assert.equal(canFormat(undefined, 'alignment'), false);
});

test('font pickers preserve custom values and distinguish mixed selections from defaults', () => {
	const sizes = [10, 11, 12];
	assert.deepEqual(formatChoices(sizes, 10.5), ['10.5', '10', '11', '12']);
	assert.deepEqual(formatChoices(sizes, 11), ['10', '11', '12']);
	assert.deepEqual(formatChoices(sizes, null), ['', '10', '11', '12']);
	assert.deepEqual(sizes, [10, 11, 12]);
	assert.deepEqual(formatChoices(['Arial'], 'Custom family'), ['Custom family', 'Arial']);
});
