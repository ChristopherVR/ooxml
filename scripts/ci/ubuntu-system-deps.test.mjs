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
const scan = parse(
	readFileSync(new URL('../../.github/workflows/repo-malware-files.yml', import.meta.url), 'utf8'),
);
const installClam = scan.jobs.scan.steps.find((entry) => entry.run?.includes('clamav-freshclam'));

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
	if [[ "$1" = systemctl || "$1" = freshclam ]]; then return 0; fi
	[[ "$1" = apt-get ]] || return 99
	if [[ "$2" = update ]]; then
		[[ "$CHROMIUM_TEST_MODE" != mirror-failure ]]
	elif [[ "$2" = install ]]; then
		: > "$PWD/installed"
	else
		return 99
	fi
}`;

function run(mode, script = step.run) {
	const cwd = mkdtempSync(join(tmpdir(), 'chromium-system-deps-'));
	try {
		const result = spawnSync('bash', ['--noprofile', '--norc', '-ec', `${mocks}\n${script}`], {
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
const OPTIONS =
	'-o Acquire::Retries=3 -o Dir::Etc::sourcelist=/etc/apt/sources.list.d/ubuntu.sources -o Dir::Etc::sourceparts=-';
const APT_UPDATE = `sudo apt-get update ${OPTIONS}`;

test('ClamAV uses only Ubuntu packages and still refreshes signatures', hasBash, () => {
	assert.deepEqual(run('missing', installClam.run), {
		status: 0,
		trace: [
			APT_UPDATE,
			`sudo apt-get install --yes --no-install-recommends ${OPTIONS} clamav clamav-freshclam`,
			'sudo systemctl stop clamav-freshclam.service',
			'sudo freshclam --stdout',
		],
	});
	assert.deepEqual(run('mirror-failure', installClam.run), { status: 1, trace: [APT_UPDATE] });
});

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
				`sudo apt-get install -y --no-install-recommends ${OPTIONS} fonts-liberation libx11-6`,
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
