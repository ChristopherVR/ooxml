import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { dispatchRecipients, verifyMergedDispatch } from './bench-docx-mail-merge.mjs';

const script = fileURLToPath(new URL('./bench-docx-mail-merge.mjs', import.meta.url));
const p = (text, id = text) => ({ type: 'paragraph', id, runs: [{ text }] });

test('creates stable personalized CSV records with quoted values and leading zeroes', () => {
	const fixture = dispatchRecipients(2);
	assert.deepEqual(fixture, dispatchRecipients(2));
	assert.notEqual(fixture.csv, dispatchRecipients(1).csv);
	assert.deepEqual(fixture.records[0], {
		Recipient: 'Customer 1, \u201C\u00C9quipe\u201D',
		Reference: '000001',
		Depot: 'North "A"',
		Window: '09:00 to 13:00',
	});
	assert.match(
		fixture.csv,
		/"Customer 1, \u201C\u00C9quipe\u201D","000001","North ""A""","09:00 to 13:00"/u,
	);
});

test('proves exact saved content, distinct headers and a new page per recipient', () => {
	const { records } = dispatchRecipients(2);
	const first = [
		p('Your delivery is scheduled.'),
		p('Hello Customer 1, \u201C\u00C9quipe\u201D.'),
		p('Order 000001 leaves North "A".'),
		p('Delivery window: 09:00 to 13:00.', 'letter-1-end'),
	];
	const second = [
		p('Your delivery is scheduled.'),
		p('Hello Customer 2, \u201C\u00C9quipe\u201D.'),
		p('Order 000002 leaves South.'),
		p('Delivery window: 14:00 to 18:00.', 'letter-2-end'),
	];
	const firstHeader = {
		endsAtBlockId: 'letter-1-end',
		headers: { default: { blocks: [p('Dispatch reference: 000001')] } },
	};
	const secondHeader = {
		type: 'nextPage',
		endsAtBlockId: 'letter-2-end',
		headers: { default: { blocks: [p('Dispatch reference: 000002')] } },
	};
	const model = { blocks: [...first, ...second], sections: [firstHeader, secondHeader] };
	const output = verifyMergedDispatch(model, records);
	assert.equal(output.verifiedLetters, 2);
	assert.equal(output.paragraphs, 8);
	assert.equal(output.personalizedHeaders, 2);
	assert.match(output.contentSha256, /^[0-9a-f]{64}$/u);
	assert.throws(
		() => verifyMergedDispatch({ ...model, blocks: [...second, ...first] }, records),
		/reordered/u,
	);
	assert.throws(
		() => verifyMergedDispatch({ ...model, sections: [firstHeader, firstHeader] }, records),
		/new page/u,
	);
	assert.throws(
		() =>
			verifyMergedDispatch(
				{ ...model, sections: [firstHeader, { ...secondHeader, headers: firstHeader.headers }] },
				records,
			),
		/personalized header/u,
	);
	assert.throws(
		() =>
			verifyMergedDispatch(
				{ ...model, sections: [firstHeader, { ...secondHeader, endsAtBlockId: 'letter-1-end' }] },
				records,
			),
		/end at the end/u,
	);
	const field = { ...first[0], runs: [{ ...first[0].runs[0], fieldCode: 'MERGEFIELD Name' }] };
	assert.throws(
		() => verifyMergedDispatch({ ...model, blocks: [field, ...model.blocks.slice(1)] }, records),
		/live merge field/u,
	);
});

test('rejects out of range or malformed sizes before loading the packages', () => {
	for (const args of [
		['--recipients', '0'],
		['--recipients', '501'],
		['--runs', '1e1'],
		['--runs', '31'],
	]) {
		const result = spawnSync(process.execPath, [script, ...args], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /must be an integer/u);
	}
});
