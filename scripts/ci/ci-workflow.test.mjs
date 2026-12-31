import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { verificationShell } from './verify-shell.mjs';

const workflow = readFileSync(new URL('../../.github/workflows/ci.yml', import.meta.url), 'utf8');
const browserJob = workflow.match(/^  pptx-e2e:\r?\n([\s\S]*?)(?=^  \S)/m)?.[1];

test('main CI finishes the running push and plans from the last green commit', () => {
	const concurrency = workflow.match(/^concurrency:\r?\n([\s\S]*?)(?=^\S)/m)?.[1];
	assert.ok(concurrency);
	assert.match(concurrency, /github\.event_name == 'push' && 'push-main'/u);
	assert.doesNotMatch(concurrency, /^\s*queue:\s*max\b/mu);
	assert.match(concurrency, /cancel-in-progress: \$\{\{ github.event_name == 'pull_request' \}\}/u);
	const planJob = workflow.match(/^  plan:\r?\n([\s\S]*?)(?=^  \S)/m)?.[1];
	assert.ok(planJob);
	assert.match(planJob, /actions: read/u);
	assert.match(planJob, /--green-base true/u);
	assert.doesNotMatch(workflow.replace(planJob, ''), /actions: read/u);
});

test('the nightly run is skipped on forks, and only the nightly run', () => {
	const jobs = [
		...workflow
			.slice(workflow.search(/^jobs:/m))
			.matchAll(/^  ([\w-]+):\r?\n([\s\S]*?)(?=^  [\w-]+:|(?![\s\S]))/gm),
	];
	assert.equal(jobs[0]?.[1], 'plan');
	assert.match(
		jobs[0][2],
		/^    if: github\.event_name != 'schedule' \|\| github\.repository == 'ChristopherVR\/ooxml'$/mu,
	);
	// A job without the plan in its needs would still start on a fork's schedule.
	for (const [, name, body] of jobs.slice(1)) {
		const needs = body.match(/^    needs:\s*(\[[^\]]*\]|[\w-]+)/m)?.[1] ?? '';
		assert.match(needs, /\bplan\b/u, `${name} needs the plan`);
	}
});

/** Runs the browser-suite step with a fake `bun` whose attempts behave as `outcomes` says. */
function runBrowserStep(outcomes) {
	const command = browserJob.match(
		/- name: Run the browser suite[\s\S]*?        run: \|\r?\n([\s\S]*?)(?=^      -)/m,
	)?.[1];
	assert.ok(command, 'the browser job has a runner command');
	const script = command.replace(/^          /gm, '');
	const dir = mkdtempSync(join(tmpdir(), 'ooxml-ci-retry-'));
	try {
		// Mimic Playwright clearing its output on each run: `crash` leaves no report, `fail` records
		// failed tests, `pass` succeeds. Shell functions keep this portable to Windows and Linux.
		const harness = `
outcomes="${outcomes.join(' ')}"
attempts=0
bun() {
  attempts=$((attempts + 1))
  printf '%s\\n' "$*" >> commands.txt
  printf '%s\\n' "$PPTX_E2E_SHARD" >> shards.txt
  rm -rf test-results playwright-report
  mkdir -p test-results playwright-report
  printf 'trace-%s' "$attempts" > test-results/trace.zip
  outcome=$(echo $outcomes | cut -d' ' -f$attempts)
  case "$outcome" in
    pass) return 0 ;;
    fail) printf '{"status":"failed","failedTests":["t"]}' > test-results/.last-run.json; return 1 ;;
    *) return 1 ;;
  esac
}
sleep() { :; }
${script}`;
		writeFileSync(join(dir, 'run.sh'), harness);
		const run = spawnSync(verificationShell(), ['-e', '-o', 'pipefail', 'run.sh'], {
			cwd: dir,
			encoding: 'utf8',
			env: {
				...process.env,
				PROJECT: 'vue',
				SHARD: '4',
				TOTAL: '7',
				SPECS: '',
				PPTX_E2E_SHARD: '4/7',
			},
		});
		const commands = readFileSync(join(dir, 'commands.txt'), 'utf8').trim().split('\n');
		const firstTrace = readFileSync(
			join(dir, 'ci-evidence/attempt-1/test-results/trace.zip'),
			'utf8',
		);
		const shards = readFileSync(join(dir, 'shards.txt'), 'utf8').trim().split('\n');
		return { status: run.status, commands, shards, firstTrace, stderr: run.stderr };
	} finally {
		rmSync(dir, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
	}
}

test('recorded browser failures run again alone; a crash runs the shard again', () => {
	assert.ok(browserJob);
	const flaky = runBrowserStep(['fail', 'pass']);
	assert.equal(flaky.status, 0, flaky.stderr);
	assert.equal(flaky.commands.length, 2);
	assert.doesNotMatch(flaky.commands[0], /--last-failed/u);
	assert.match(flaky.commands[1], /--last-failed/u);
	assert.equal(flaky.firstTrace, 'trace-1');

	const failed = runBrowserStep(['fail', 'fail']);
	assert.notEqual(failed.status, 0);
	assert.equal(failed.commands.length, 2);
	assert.match(failed.commands[1], /--last-failed/u);

	const crashed = runBrowserStep(['crash', 'pass']);
	assert.equal(crashed.status, 0, crashed.stderr);
	assert.equal(crashed.commands.length, 2);
	assert.doesNotMatch(crashed.commands[1], /--last-failed/u);
	assert.equal(crashed.firstTrace, 'trace-1');

	const twice = runBrowserStep(['crash', 'crash']);
	assert.notEqual(twice.status, 0);
	assert.equal(twice.commands.length, 2);
	assert.deepEqual(twice.shards, ['4/7', '4/7']);
	assert.ok(twice.commands.every((command) => !command.includes('--shard=')));
	assert.match(browserJob, /- name: Preserve the report\s+if: always\(\)/u);
	assert.match(browserJob, /viewers\/pptx\/ci-evidence\//u);
});

/** Runs the setup action's cache-key step on a lockfile and returns the outputs it writes. */
function cacheKeys(lock) {
	const action = readFileSync(
		new URL('../../.github/actions/setup/action.yml', import.meta.url),
		'utf8',
	);
	const script = action
		.match(/- id: keys\r?\n\s+shell: bash\r?\n\s+run: \|\r?\n([\s\S]*?)(?=^    -)/m)?.[1]
		?.replace(/^        /gm, '');
	assert.ok(script, 'the setup action has a cache-key step');
	const dir = mkdtempSync(join(tmpdir(), 'ooxml-ci-keys-'));
	try {
		writeFileSync(join(dir, 'bun.lock'), lock);
		writeFileSync(join(dir, 'keys.sh'), script);
		const run = spawnSync(verificationShell(), ['-e', 'keys.sh'], {
			cwd: dir,
			encoding: 'utf8',
			env: { ...process.env, GITHUB_OUTPUT: join(dir, 'out') },
		});
		if (run.status !== 0) return { error: run.stdout + run.stderr };
		return Object.fromEntries(
			readFileSync(join(dir, 'out'), 'utf8')
				.trim()
				.split('\n')
				.map((line) => line.split('=')),
		);
	} finally {
		rmSync(dir, { recursive: true, force: true });
	}
}

const lockfile = ({
	core = '1.0.0',
	range = '^1.0.0',
	leftPad = '1.0.0',
	playwright = '1.65.0',
}) => `{
  "lockfileVersion": 1,
  "workspaces": {
    "src/core": {
      "name": "ooxml-core",
      "version": "${core}",
    },
    "viewers/pptx/packages/react": {
      "name": "pptx-react-viewer",
      "dependencies": {
        "ooxml-core": "${range}",
      },
    },
  },
  "packages": {
    "left-pad": ["left-pad@${leftPad}", "", {}, "sha512-a"],

    "playwright-core": ["playwright-core@${playwright}", "", {}, "sha512-b"],
  }
}
`;

test('the install and browser caches keep their keys through a release bump', () => {
	const before = cacheKeys(lockfile({}));
	assert.match(before.packages ?? '', /^[0-9a-f]{64}$/u);
	assert.equal(before.playwright, '1.65.0');
	// A release bump: workspace versions and the ranges on them.
	assert.deepEqual(cacheKeys(lockfile({ core: '1.1.0', range: '^1.1.0' })), before);
	// A resolved package moves the install cache and keeps the browsers.
	const dependency = cacheKeys(lockfile({ leftPad: '1.0.1' }));
	assert.notEqual(dependency.packages, before.packages);
	assert.equal(dependency.playwright, before.playwright);
	// A Playwright update moves both.
	const browsers = cacheKeys(lockfile({ playwright: '1.66.0' }));
	assert.notEqual(browsers.packages, before.packages);
	assert.equal(browsers.playwright, '1.66.0');
	// A lockfile without Playwright fails instead of sharing one empty key.
	assert.ok(cacheKeys(lockfile({}).replace(/^.*playwright-core.*$/mu, '')).error);
});
