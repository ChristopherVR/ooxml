import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';

const planner = fileURLToPath(new URL('./ci-plan.mjs', import.meta.url));

test('only a manual baseline run can hand off an ancestor revision to checkout', () => {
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
		git('switch', 'main');
		assert.equal(git('rev-parse', 'HEAD'), head);

		const run = (event, revision, checkout) => {
			const output = join(cwd, 'outputs');
			rmSync(output, { force: true });
			const result = spawnSync(
				process.execPath,
				[
					planner,
					'--event',
					event,
					'--base',
					revision,
					'--scope',
					'changed',
					'--on-base',
					String(checkout),
				],
				{ cwd, encoding: 'utf8', env: { ...process.env, GITHUB_OUTPUT: output } },
			);
			assert.ifError(result.error);
			return {
				status: result.status,
				stderr: result.stderr,
				output: existsSync(output) ? readFileSync(output, 'utf8') : null,
			};
		};
		const legitimate = run('workflow_dispatch', base.slice(0, 10), true);
		assert.equal(legitimate.status, 0, legitimate.stderr);
		assert.equal(legitimate.output?.trimEnd().split('\n').at(-1), `ref=${base}`);
		const planOnly = run('workflow_dispatch', sibling, false);
		assert.equal(planOnly.status, 0, planOnly.stderr);
		assert.equal(planOnly.output?.trimEnd().split('\n').at(-1), 'ref=');
		for (const [event, revision, expected] of [
			['workflow_dispatch', sibling, /ancestor of the event commit/u],
			['workflow_dispatch', 'unknown-revision', /does not resolve to a commit/u],
			['schedule', base, /needs a manual run/u],
		]) {
			const rejected = run(event, revision, true);
			assert.notEqual(rejected.status, 0);
			assert.match(rejected.stderr, expected);
			assert.equal(rejected.output, null);
		}
	} finally {
		rmSync(cwd, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
	}
});
