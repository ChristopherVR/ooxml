import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { parse } from 'yaml';

const workflow = parse(
	readFileSync(new URL('../../.github/workflows/discord-alerts.yml', import.meta.url), 'utf8'),
);
const { alert } = workflow.jobs;
const [step] = alert.steps;

test('only trusted main-branch CI, Release, and Security failures reach the webhook', () => {
	assert.deepEqual(workflow.on.workflow_run, {
		workflows: ['CI', 'Release', 'Security'],
		types: ['completed'],
		branches: ['main'],
	});
	assert.deepEqual(workflow.permissions, {});
	assert.equal(alert.permissions, undefined);
	assert.equal(alert['timeout-minutes'], 2);
	assert.deepEqual(
		alert.if.split(' && ').map((clause) => clause.trim()),
		[
			"github.event.workflow_run.conclusion == 'failure'",
			"github.event.workflow_run.head_branch == 'main'",
			'github.event.workflow_run.head_repository.id == github.event.repository.id',
			'contains(fromJSON(\'["push", "schedule", "workflow_dispatch"]\'), github.event.workflow_run.event)',
		],
	);
	assert.equal(step.env.RUN_ID, '${{ github.event.workflow_run.id }}');
	assert.equal(step.env.SHA, '${{ github.event.workflow_run.head_sha }}');
	assert.ok(Object.values(step.env).every((value) => !value.includes('.html_url')));
	assert.ok(alert.steps.every((entry) => !entry.uses));
});

const canRunShell =
	spawnSync('bash', ['--noprofile', '--norc', '-c', 'jq --version'], { stdio: 'ignore' }).status ===
	0;
const shell = {
	skip: !canRunShell && process.platform === 'win32' ? 'Bash and jq required' : false,
};
const webhook = 'https://example.invalid/webhooks/test-only';
const repository = 'test-owner/test-project';
const sha = '0123456789abcdef0123456789abcdef01234567';
const runId = '123456789';
const canonicalRun = 'https://github.com/test-owner/test-project/actions/runs/123456789';
const stub = [
	'curl() {',
	'  printf "%s\\n" "mock delivery"',
	'  local expected="--proto =https --fail --silent --output /dev/null --connect-timeout 5 --max-time 15 --retry 3 --retry-max-time 30 -H content-type: application/json -d"',
	'  [[ "${*:1:17}" = "$expected" && "${19}" = -- && "${20}" = "$WEBHOOK" ]] || return 99',
	'  if [[ "$MOCK_RESPONSE" = failure ]]; then return 22; fi',
	'  printf "%s\\n" "${18}"',
	'}',
].join('\n');

function run(overrides = {}) {
	const result = spawnSync(
		'bash',
		['--noprofile', '--norc', '-eo', 'pipefail', '-c', stub + '\n' + step.run],
		{
			encoding: 'utf8',
			env: {
				...process.env,
				WEBHOOK: webhook,
				REPO: repository,
				RUN_ID: runId,
				SHA: sha,
				WORKFLOW: 'CI',
				MOCK_RESPONSE: 'success',
				RUN_URL: 'https://example.invalid/run/123',
				...overrides,
			},
			timeout: 5_000,
		},
	);
	assert.ifError(result.error);
	assert.equal(result.status, 0, result.stderr);
	assert.equal(result.stderr, '');
	assert.ok(!result.stdout.includes(webhook));
	return result.stdout.trim().replaceAll('\r\n', '\n');
}

for (const workflowName of ['CI', 'Release', 'Security']) {
	test('formats a canonical failure notification for ' + workflowName, shell, () => {
		const output = run({ WORKFLOW: workflowName });
		const [delivery, ...body] = output.split('\n');
		assert.equal(delivery, 'mock delivery');
		const payload = JSON.parse(body.join('\n'));
		assert.deepEqual(payload.allowed_mentions, { parse: [] });
		assert.deepEqual(payload.embeds, [
			{
				title: workflowName + ' failed on main',
				url: canonicalRun,
				description:
					'Commit [`0123456`](https://github.com/test-owner/test-project/commit/' +
					sha +
					'). [Open the run](' +
					canonicalRun +
					').',
				color: 15158332,
			},
		]);
	});
}

test('skips unconfigured delivery before contacting the webhook', shell, () => {
	assert.equal(run({ WEBHOOK: '' }), 'DISCORD_WEBHOOK_CI is not set; skipping.');
});

test('skips incomplete run metadata before contacting the webhook', shell, () => {
	const warning = '::warning::Discord alert skipped: missing or invalid GitHub run metadata';
	assert.equal(run({ RUN_ID: '' }), warning);
	assert.equal(run({ SHA: '0123456' }), warning);
});

test('delivery failure keeps the alert nonblocking without exposing private details', shell, () => {
	assert.equal(run({ MOCK_RESPONSE: 'failure' }), 'mock delivery\n::warning::Discord alert failed');
});
