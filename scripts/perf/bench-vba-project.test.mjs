import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import {
	verifyPackageParts,
	verifyProjectRoundTrip,
	withReviewNote,
} from './bench-vba-project.mjs';

test('appends a single CRLF comment without changing preceding source', () => {
	const source = 'Option Explicit\r\n';
	const edited = withReviewNote(source);
	assert.equal(edited, "Option Explicit\r\n' Inventory review: sample records checked.\r\n");
	assert.throws(() => withReviewNote(edited), /already has the benchmark note/);
});

test('checks the intended comment and preserved VBA metadata', () => {
	const before = {
		modules: [
			{ name: 'Module1', code: 'Option Explicit\r\n' },
			{ name: 'Sheet1', code: '' },
		],
		references: ['stdole'],
	};
	const edited = withReviewNote(before.modules[0].code);
	const after = {
		...before,
		modules: [{ ...before.modules[0], code: edited }, before.modules[1]],
	};
	verifyProjectRoundTrip(before, after, edited);
	assert.throws(() => verifyProjectRoundTrip(before, before, edited), /outside the intended/);
	assert.throws(
		() => verifyProjectRoundTrip(before, { ...after, references: [] }, edited),
		/outside the intended/,
	);
});

test('validates unrelated compressed parts without requiring identical macro bytes', () => {
	const project = 'xl/vbaProject.bin';
	const sheet = 'xl/worksheets/sheet1.xml';
	const part = (value) => ({ method: 8, crc: 12, compressedData: Buffer.from(value) });
	const archive = (macro, cell) => ({
		order: [project, sheet],
		entries: new Map([
			[project, part(macro)],
			[sheet, part(cell)],
		]),
	});
	const before = archive('original', 'sheet');
	assert.equal(verifyPackageParts(before, archive('edited', 'sheet')), 1);
	assert.throws(() => verifyPackageParts(before, archive('edited', 'other')), /contents changed/);
	assert.throws(
		() => verifyPackageParts(before, { ...before, order: [sheet, project] }),
		/order changed/,
	);
});

test('rejects an invalid workload before importing built packages', () => {
	const path = fileURLToPath(new URL('./bench-vba-project.mjs', import.meta.url));
	const result = spawnSync(process.execPath, [path, '--modules', '33'], { encoding: 'utf8' });
	assert.equal(result.status, 1);
	assert.match(result.stderr, /--modules must be an integer between 1 and 32/);
});
