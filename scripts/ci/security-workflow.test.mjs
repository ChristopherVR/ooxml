import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';

const workflow = readFileSync(
	new URL('../../.github/workflows/security.yml', import.meta.url),
	'utf8',
);

test('security supersedes only running checks for the same pull request', () => {
	const concurrency = workflow.match(/^concurrency:\r?\n([\s\S]*?)(?=^\S)/mu)?.[1];
	assert.ok(concurrency);
	assert.match(
		concurrency,
		/^  group: security-\$\{\{ github\.event\.pull_request\.number \|\| github\.ref \}\}$/mu,
	);
	assert.match(
		concurrency,
		/^  cancel-in-progress: \$\{\{ github\.event_name == 'pull_request' \}\}$/mu,
	);
	assert.doesNotMatch(concurrency, /^\s*queue:\s*max\b/mu);
});
