import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { parse } from 'yaml';

function read(path) {
	return readFileSync(new URL('../../' + path, import.meta.url), 'utf8');
}

const dependabot = parse(read('.github/dependabot.yml'));
const audits = parse(read('.github/workflows/dependency-audit.yml'));

test('desktop Cargo has an exact security-only Dependabot route', () => {
	assert.match(read('desktop/src-tauri/Cargo.toml'), /^name = "ooxml-desktop"$/mu);
	assert.match(read('desktop/src-tauri/Cargo.lock'), /^name = "ooxml-desktop"$/mu);
	const cargo = dependabot.updates.filter((update) => update['package-ecosystem'] === 'cargo');
	assert.deepEqual(
		cargo.map((update) => update.directory),
		['/desktop/src-tauri'],
	);
	const [desktop] = cargo;
	assert.equal(desktop['open-pull-requests-limit'], 0, 'Do not queue routine Cargo updates');
	assert.equal(
		desktop['target-branch'],
		undefined,
		'Security updates must target the default branch',
	);
	assert.equal(desktop.ignore, undefined, 'Do not exclude desktop Cargo security updates');
	assert.deepEqual(desktop.groups, {
		'desktop-rust-security': { 'applies-to': 'security-updates', patterns: ['*'] },
	});
});

test('desktop Bun stays audit-only while independent Cargo advisory inspection remains enabled', () => {
	const bun = dependabot.updates.filter((update) => update['package-ecosystem'] === 'bun');
	assert.deepEqual(
		bun.map((update) => update.directory),
		['/'],
	);
	assert.ok(audits.jobs.audit.strategy.matrix.lockfile.includes('desktop/bun.lock'));
	assert.ok(
		audits.jobs['audit-cargo'].steps.some(
			(step) =>
				step.run?.includes('git show HEAD:desktop/src-tauri/Cargo.lock') &&
				step.run.includes('./cargo-audit audit'),
		),
	);
});
