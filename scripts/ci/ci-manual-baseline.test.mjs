import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';

const planner = fileURLToPath(new URL('./ci-plan.mjs', import.meta.url));

test('a manual baseline run plans from a descendant head but never hands off a checkout', () => {
	const cwd = mkdtempSync(join(tmpdir(), 'ooxml-ci-baseline-'));
	try {
		const git = (...args) =>
			execFileSync(
				'git',
				[
					'-c',
					'user.name=CI baseline test',
					'-c',
					'user.email=ci@example.invalid',
					'-c',
					'commit.gpgsign=false',
					...args,
				],
				{ cwd, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] },
			).trim();
		const commit = (message) => {
			writeFileSync(join(cwd, 'README.md'), message);
			git('add', 'README.md');
			git('commit', '-m', message);
			return git('rev-parse', 'HEAD');
		};
		git('init', '--initial-branch=main');
		const base = commit('base');
		const head = commit('main update');
		git('switch', '--detach', base);
		const sibling = commit('sibling documentation update');
		// The run is dispatched on the base: that is the commit every job checks out.
		git('switch', '--detach', base);

		const run = (event, revision) => {
			const output = join(cwd, 'outputs');
			rmSync(output, { force: true });
			const result = spawnSync(
				process.execPath,
				[planner, '--event', event, '--base', '', '--scope', 'changed', '--head', revision],
				{ cwd, encoding: 'utf8', env: { ...process.env, GITHUB_OUTPUT: output } },
			);
			assert.ifError(result.error);
			return {
				status: result.status,
				stderr: result.stderr,
				output: existsSync(output) ? readFileSync(output, 'utf8') : null,
			};
		};
		// The plan names the head it read; no checkout ref is written, so the jobs run only the
		// commit that triggered the run.
		const legitimate = run('workflow_dispatch', head.slice(0, 10));
		assert.equal(legitimate.status, 0, legitimate.stderr);
		const lines = (legitimate.output ?? '').trimEnd().split('\n');
		assert.equal(lines.length, 1);
		assert.ok(lines[0].startsWith('plan='));
		const plan = JSON.parse(lines[0].slice('plan='.length));
		assert.equal(plan.head, head);
		assert.equal(plan.ref, undefined);
		for (const [event, revision, expected] of [
			['workflow_dispatch', 'unknown-revision', /does not resolve to a commit/u],
			['schedule', head, /needs a manual run/u],
		]) {
			const rejected = run(event, revision);
			assert.notEqual(rejected.status, 0);
			assert.match(rejected.stderr, expected);
			assert.equal(rejected.output, null);
		}
		// The head must descend from the dispatched commit.
		git('switch', '--detach', head);
		const unrelated = run('workflow_dispatch', sibling);
		assert.notEqual(unrelated.status, 0);
		assert.match(unrelated.stderr, /must be an ancestor of the requested head/u);
		assert.equal(unrelated.output, null);
	} finally {
		rmSync(cwd, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
	}
});
