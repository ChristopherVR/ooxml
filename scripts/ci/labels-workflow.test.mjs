import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { compileFunction } from 'node:vm';

import { parse } from 'yaml';

const workflow = parse(
	readFileSync(new URL('../../.github/workflows/labels.yml', import.meta.url), 'utf8'),
);
const sync = workflow.jobs.sync.steps.find(({ uses }) =>
	uses?.startsWith('actions/github-script@'),
);
const labels = JSON.parse(
	readFileSync(new URL('../../.github/labels.json', import.meta.url), 'utf8'),
);
const repo = { owner: 'example', repo: 'docs' };
const fixture = { name: 'documentation', color: '0075ca', description: 'Documentation changes' };

async function syncLocally(entries, { updateStatus, onStart = () => {} } = {}) {
	const calls = [];
	const github = {
		rest: {
			issues: {
				updateLabel: async (params) => {
					calls.push(['update', params]);
					if (updateStatus)
						throw Object.assign(new Error('Label update'), { status: updateStatus });
				},
				createLabel: async (params) => void calls.push(['create', params]),
			},
		},
	};
	const load = (name) => {
		assert.equal(name, 'node:fs');
		return {
			readFileSync: (path, encoding) => {
				assert.equal(path, '.github/labels.json');
				assert.equal(encoding, 'utf8');
				return JSON.stringify(entries);
			},
		};
	};
	const run = compileFunction('return (async () => {\n' + sync.with.script + '\n})();', [
		'require',
		'github',
		'context',
		'core',
	]);
	onStart(calls);
	await run(load, github, { repo }, { info() {} });
	return calls;
}

test('the existing label definitions keep their names, colors, and descriptions', async () => {
	assert.deepEqual(
		await syncLocally(labels),
		labels.map(({ name, color, description }) => ['update', { ...repo, name, color, description }]),
	);
});

test('a normal exported label ignores response metadata and creates only when absent', async () => {
	const exported = { ...fixture, id: 84, node_id: 'label-documentation', default: true };
	const params = { ...repo, ...fixture };
	assert.deepEqual(await syncLocally([exported], { updateStatus: 404 }), [
		['update', params],
		['create', params],
	]);
});

test('an unexpected update error does not create a label', async () => {
	let calls;
	await assert.rejects(
		syncLocally([fixture], {
			updateStatus: 500,
			onStart: (observed) => {
				calls = observed;
			},
		}),
		{ status: 500 },
	);
	assert.deepEqual(calls, [['update', { ...repo, ...fixture }]]);
});
