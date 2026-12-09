import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { parse } from 'yaml';

const action = parse(
	readFileSync(new URL('../../.github/actions/chromium-deps/action.yml', import.meta.url), 'utf8'),
);
const [step] = action.runs.steps;

test('Chromium system packages cannot be installed from a workflow cache', () => {
	assert.ok(action.runs.steps.every((entry) => !entry.uses));
	assert.equal(step['working-directory'], '${{ inputs.working-directory }}');
	assert.match(step.run, /sudo apt-get install -y --no-install-recommends/u);
	assert.doesNotMatch(step.run, /\bdpkg\b|allow-unauthenticated|AllowInsecure/u);
});

const bashAvailable =
	spawnSync('bash', ['--noprofile', '--norc', '-c', 'exit 0'], { stdio: 'ignore' }).status === 0;
const hasBash = {
	skip: process.platform === 'win32' && !bashAvailable ? 'Bash not on PATH' : false,
};

const mocks = `RUNNER_TEMP=$PWD
trace="$PWD/commands"
bun() {
	printf 'bun %s\\n' "$*" >> "$trace"
	if [[ "$*" = 'x playwright install-deps --dry-run chromium' ]]; then
		if [[ "$CHROMIUM_TEST_MODE" = installed || -f "$PWD/installed" ]]; then return 0; fi
		if [[ "$CHROMIUM_TEST_MODE" = fallback ]]; then echo 'Cannot list packages'; return 1; fi
		printf '%s\\n' 'Chromium is missing these packages:' '  fonts-liberation' '  libx11-6'
		return 1
	fi
	[[ "$*" = 'x playwright install-deps chromium' ]]
}
sudo() {
	printf 'sudo %s\\n' "$*" >> "$trace"
	[[ "$1" = apt-get ]] || return 99
	if [[ "$2" = update ]]; then
		[[ "$CHROMIUM_TEST_MODE" != mirror-failure ]]
	elif [[ "$2" = install ]]; then
		: > "$PWD/installed"
	else
		return 99
	fi
}`;

function run(mode) {
	const cwd = mkdtempSync(join(tmpdir(), 'chromium-system-deps-'));
	try {
		const result = spawnSync('bash', ['--noprofile', '--norc', '-c', `${mocks}\n${step.run}`], {
			cwd,
			encoding: 'utf8',
			env: { ...process.env, CHROMIUM_TEST_MODE: mode },
		});
		assert.ifError(result.error);
		return {
			status: result.status,
			trace: readFileSync(join(cwd, 'commands'), 'utf8').trim().split(/\r?\n/u),
		};
	} finally {
		rmSync(cwd, { recursive: true, force: true });
	}
}

const CHECK = 'bun x playwright install-deps --dry-run chromium';
const APT_UPDATE = 'sudo apt-get update -o Acquire::Retries=3';

test('an already provisioned runner does no network or privileged work', hasBash, () => {
	assert.deepEqual(run('installed'), { status: 0, trace: [CHECK] });
});

test(
	'APT installs only the listed missing packages and verifies them through its normal path',
	hasBash,
	() => {
		assert.deepEqual(run('missing'), {
			status: 0,
			trace: [
				CHECK,
				APT_UPDATE,
				'sudo apt-get install -y --no-install-recommends -o Acquire::Retries=3 fonts-liberation libx11-6',
				CHECK,
			],
		});
	},
);

test(
	'Playwright installs dependencies normally if the dry run cannot enumerate them',
	hasBash,
	() => {
		assert.deepEqual(run('fallback'), {
			status: 0,
			trace: [CHECK, CHECK, 'bun x playwright install-deps chromium'],
		});
	},
);

test('an APT update failure is visible and does not continue to installation', hasBash, () => {
	assert.deepEqual(run('mirror-failure'), { status: 1, trace: [CHECK, APT_UPDATE] });
});
