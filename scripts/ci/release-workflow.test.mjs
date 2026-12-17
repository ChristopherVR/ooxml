import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, rmdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { parse } from 'yaml';

const { on, jobs } = parse(
	readFileSync(new URL('../../.github/workflows/release.yml', import.meta.url), 'utf8'),
);
const gate = jobs['ci-gate'];
const [{ run }] = gate.steps;
const sha = '1'.repeat(40);
const previous = '2'.repeat(40);

test('release checks CI with a read-only token before preparing a new release', () => {
	assert.deepEqual(Object.keys(on), ['schedule', 'workflow_dispatch']);
	assert.deepEqual(gate.permissions, { actions: 'read' });
	assert.deepEqual(jobs.prepare.needs, ['ci-gate']);
	assert.match(jobs.prepare.if, /needs\.ci-gate\.outputs\.blocked == 'false'/u);
	assert.match(jobs.prepare.if, /inputs\.tag == ''/u);
});

const canRunShell =
	spawnSync('bash', ['--noprofile', '--norc', '-c', 'node --version'], { stdio: 'ignore' })
		.status === 0;
const shell = {
	skip: !canRunShell && process.platform === 'win32' ? 'Bash and Node required' : false,
};
const stub = [
	'gh() {',
	'  [ "$*" = "run list --workflow ci.yml --branch main --commit $GITHUB_SHA --limit 30 --json conclusion,event,headSha,status" ] || { echo "unexpected gh lookup" >&2; return 91; }',
	'  [ "$GH_AVAILABLE" = "true" ] || return 1',
	'  printf "%s" "$CI_RUNS"',
	'}',
].join('\n');

function runGate(runs, overrides = {}) {
	const directory = mkdtempSync(join(tmpdir(), 'ooxml-release-gate-'));
	const output = join(directory, 'github-output');
	try {
		const call = spawnSync(
			'bash',
			['--noprofile', '--norc', '-eo', 'pipefail', '-c', stub + '\n' + run],
			{
				encoding: 'utf8',
				env: {
					...process.env,
					GITHUB_OUTPUT: output.replaceAll('\\', '/'),
					GITHUB_EVENT_NAME: 'schedule',
					GITHUB_SHA: sha,
					GH_TOKEN: '',
					GH_AVAILABLE: 'true',
					CI_RUNS: JSON.stringify(runs),
					INPUT_TAG: '',
					BYPASS: 'false',
					...overrides,
				},
				timeout: 5000,
			},
		);
		assert.ifError(call.error);
		assert.equal(call.status, 0, call.stderr);
		assert.equal(call.stderr, '');
		const decision = readFileSync(output, 'utf8').trim();
		assert.match(decision, /^blocked=(?:true|false)$/u);
		return decision === 'blocked=true';
	} finally {
		rmSync(output, { force: true });
		rmdirSync(directory);
	}
}

const success = { headSha: sha, event: 'push', status: 'completed', conclusion: 'success' };
const pending = { ...success, status: 'in_progress', conclusion: '' };
const olderSuccess = { ...success, headSha: previous };

test('allows a completed successful push or nightly CI run for the release commit', shell, () => {
	assert.equal(runGate([success]), false);
	assert.equal(runGate([{ ...success, event: 'schedule' }]), false);
});

test('blocks pending CI even if older CI passed', shell, () => {
	assert.equal(runGate([pending, olderSuccess]), true);
	assert.equal(runGate([pending, success]), true);
	assert.equal(runGate([olderSuccess]), true);
});

test('blocks missing, failed, cancelled or inconclusive CI evidence', shell, () => {
	assert.equal(runGate([]), true);
	for (const conclusion of ['failure', 'cancelled', 'skipped', 'neutral']) {
		assert.equal(runGate([{ ...success, conclusion }]), true);
	}
	assert.equal(runGate([], { GH_AVAILABLE: 'false' }), true);
});

test('does not treat PR or configurable manual CI as main release evidence', shell, () => {
	for (const event of ['pull_request', 'workflow_dispatch']) {
		assert.equal(runGate([{ ...success, event }]), true);
	}
});

test(
	'only explicit manual release overrides and existing-tag re-publish skip the lookup',
	shell,
	() => {
		const manual = { GITHUB_EVENT_NAME: 'workflow_dispatch', GH_AVAILABLE: 'false' };
		assert.equal(runGate([], { ...manual, BYPASS: 'true' }), false);
		assert.equal(runGate([], { ...manual, INPUT_TAG: 'example@1.0.0' }), false);
		assert.equal(runGate([], manual), true);
		assert.equal(runGate([], { BYPASS: 'true' }), true);
	},
);

test('a rejected release push does not fetch, rebase or retry against newer main', shell, () => {
	const bump = jobs.release.steps.find(
		({ name }) => name === 'Commit version bumps and changelogs',
	);
	const stubGit = [
		'node() { printf "package.json CHANGELOG.md"; }',
		'git() {',
		'  printf "git %s\n" "$1"',
		'  case "$1" in',
		'    config|add|commit) return 0 ;;',
		'    diff|push) return 1 ;;',
		'    *) return 91 ;;',
		'  esac',
		'}',
	].join('\n');
	const result = spawnSync(
		'bash',
		['--noprofile', '--norc', '-eo', 'pipefail', '-c', stubGit + '\n' + bump.run],
		{
			encoding: 'utf8',
			env: {
				...process.env,
				PUSH_TOKEN: '',
				GITHUB_REPOSITORY: 'example/example',
			},
			timeout: 5000,
		},
	);
	assert.ifError(result.error);
	assert.equal(result.status, 1, result.stderr);
	assert.equal(result.stderr, '');
	assert.match(result.stdout, /Could not fast-forward main/u);
	assert.deepEqual(result.stdout.match(/^git \w+/gmu), [
		'git config',
		'git config',
		'git add',
		'git diff',
		'git commit',
		'git push',
	]);
});
