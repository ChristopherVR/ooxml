import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';

import {
	A11Y_SHARDS,
	PPTX_BINDINGS,
	PPTX_E2E_SHARDS,
	VIEWER_BROWSER_SHARDS,
	VIEWERS,
	baselineBase,
	onBasePlan,
	plan,
	plannedFiles,
	shardsFor,
	viewersOfArea,
} from './ci-plan.mjs';
import { pushBase } from './ci-base.mjs';
import {
	CORE_SHIPPING,
	classifyCoreManifest,
	classifyLock,
	parseLock,
	refineManifests,
} from './ci-manifests.mjs';

const viewers = (result) => result.viewers.map((viewer) => viewer.name);
const ALL_VIEWERS = Object.keys(VIEWERS);
/** The viewers checked in the shared `viewers` job; pptx has its own jobs (`plan.pptx`). */
const MATRIX_VIEWERS = ALL_VIEWERS.filter((key) => !VIEWERS[key].ownJobs);

test('UI typechecks reuse core declarations from the build job', () => {
	for (const file of [
		'src/ui/src/pptx/render/table-style.ts',
		'src/ui/src/teams/app/presentation-preview.ts',
		'src/ui/tsconfig.pptx.json',
		'.github/workflows/ci.yml',
	]) {
		const result = plan([file]);
		assert.equal(result.typecheck.ui, true);
		assert.equal(result.build, true);
	}
	const workflow = readFileSync(new URL('../../.github/workflows/ci.yml', import.meta.url), 'utf8');
	const job = workflow.match(/^  typecheck-ui:\r?\n([\s\S]*?)(?=^  \S)/m)?.[1];
	assert.ok(job, 'the workflow has a UI typecheck job');
	assert.match(job, /needs:\s*\[[^\]]*\bbuild\b[^\]]*\]/u);
	assert.match(
		job,
		/download-artifact@\S+(?: +#[^\r\n]*)?\s+with:\s+name:\s*core-dist\s+path:\s*src\/core\/dist/u,
	);
	assert.ok(job.indexOf('download-artifact') < job.indexOf('src/ui typecheck'));
});

test('the viewers and the pptx jobs reuse ooxml-ui from the build job, not after the ui tests', () => {
	const workflow = readFileSync(new URL('../../.github/workflows/ci.yml', import.meta.url), 'utf8');
	const job = (name) =>
		workflow.match(new RegExp(`^  ${name}:\\r?\\n([\\s\\S]*?)(?=^  \\S)`, 'm'))?.[1] ?? '';
	const build = job('build');
	assert.ok(build.indexOf('bun run build') < build.indexOf('bun run --cwd src/ui build'));
	assert.match(
		build,
		/upload-artifact@\S+(?: +#[^\r\n]*)?\s+with:\s+name:\s*ui-dist\s+path:\s*src\/ui\/dist/u,
	);
	for (const name of ['viewers', 'pptx-build']) {
		assert.match(job(name), /needs:\s*\[[^\]]*\bbuild\b[^\]]*\]/u, name);
		assert.doesNotMatch(job(name), /needs:\s*\[[^\]]*\bui\b|needs\.ui\./u, name);
	}
	// The ui job checks the build job's ooxml-ui instead of building its own.
	assert.doesNotMatch(job('ui'), /src\/ui build|upload-artifact/u);
});

test('a docs-only change runs nothing', () => {
	const result = plan(['docs/project/releasing.md', 'AGENTS.md']);
	assert.equal(result.full, false);
	assert.equal(result.test.run, false);
	assert.deepEqual(result.test.shards, []);
	assert.equal(result.typecheck.strict, false);
	assert.equal(result.build, false);
	assert.equal(result.schemaValidation, false);
	assert.deepEqual(result.viewers, []);
});

test('a docx change tests the changed files, typechecks and checks only the docx viewer', () => {
	const result = plan(['src/core/docx/block-parser.ts'], { testFiles: 20 });
	assert.equal(result.test.mode, 'changed');
	assert.deepEqual(result.test.shards, [1]);
	assert.equal(result.typecheck.strict, true);
	assert.equal(result.schemaValidation, true);
	assert.deepEqual(viewers(result), ['docx']);
});

test('a pptx-only change skips the strict typecheck and checks only the pptx viewer', () => {
	const result = plan(['src/core/pptx/converter/index.ts'], { testFiles: 5 });
	assert.equal(result.typecheck.strict, false);
	assert.equal(result.typecheck.pptx, true);
	assert.equal(result.pptx.run, true);
	assert.deepEqual(viewers(result), []);
});

test('the pptx viewer runs in its own jobs, also for its demos and browser tests at the root', () => {
	for (const file of [
		'viewers/pptx/packages/react/src/index.ts',
		'demos/pptx/demo-vue/src/App.vue',
		'e2e/pptx/viewer-basics.spec.ts',
	]) {
		const result = plan([file], { testFiles: 0 });
		assert.equal(result.pptx.run, true, file);
		assert.deepEqual(viewers(result), [], file);
		assert.equal(result.build, true, file);
	}
	assert.equal(plan(['viewers/docx/src/index.ts'], { testFiles: 0 }).pptx.run, false);
});

test('a shared area can break every viewer', () => {
	const result = plan(['src/core/xml/parse.ts'], { testFiles: 300 });
	assert.deepEqual(viewers(result), MATRIX_VIEWERS);
	assert.equal(result.pptx.run, true);
	assert.deepEqual(result.test.shards, [1, 2, 3, 4, 5]);
});

test('a ui change checks the ui package and every viewer, but not the unit suite', () => {
	const result = plan(['src/ui/src/menu/context-menu.ts']);
	assert.equal(result.ui, true);
	assert.equal(result.test.run, false);
	assert.deepEqual(viewers(result), MATRIX_VIEWERS);
	assert.equal(result.pptx.run, true);
});

test('a change inside one viewer checks only that viewer, on a built core and ui', () => {
	const result = plan(['viewers/xlsx/packages/react/src/index.ts']);
	assert.deepEqual(viewers(result), ['xlsx']);
	assert.equal(result.viewers[0].dir, 'viewers/xlsx');
	assert.equal(result.test.run, false);
	assert.equal(result.scripts, false);
	assert.equal(result.build, true);
	assert.equal(result.ui, true);
});

test('the root demos and browser tests of a viewer check that viewer', () => {
	assert.deepEqual(viewers(plan(['demos/xlsx/demo-vanilla/src.ts'])), ['xlsx']);
	assert.deepEqual(viewers(plan(['e2e/docx/editing.spec.ts'])), ['docx']);
});

test("a viewer's top-level notes and licence change nothing, its docs and scripts do", () => {
	assert.deepEqual(plan(['viewers/docx/README.md', 'viewers/docx/LICENSE']).viewers, []);
	assert.deepEqual(viewers(plan(['docs/visio/api.md'])), ['visio']);
	assert.deepEqual(viewers(plan(['viewers/teams/scripts/build-packages.mjs'])), ['teams']);
});

test('the shared package table is read by the visio scripts', () => {
	assert.deepEqual(viewers(plan(['scripts/release/viewer-packages.mjs'])), ['visio']);
});

test('every script a viewer verification runs exists in that viewer', () => {
	for (const viewer of Object.values(VIEWERS)) {
		const manifest = JSON.parse(readFileSync(join(viewer.dir, 'package.json'), 'utf8'));
		const commands = viewer.ownJobs
			? viewer.verify
			: [...Object.values(viewer.groups), ...Object.values(viewer.before ?? {})].flat();
		assert.ok(commands.length > 0, viewer.name);
		for (const command of commands) {
			const script = /^bun run ([\w:.-]+)/u.exec(command)?.[1];
			if (script) assert.ok(manifest.scripts?.[script], `${viewer.name}: ${command}`);
		}
	}
	for (const viewer of plan([], { full: true }).viewers)
		assert.equal(typeof viewer.verify, 'string');
});

test('a scripts or workflow-support change runs the script checks only', () => {
	const result = plan(['scripts/release/release-plan.mjs']);
	assert.equal(result.scripts, true);
	assert.equal(result.test.run, false);
	assert.equal(result.ui, false);
	assert.deepEqual(result.viewers, []);
});

test('dependency, compiler and CI configuration runs everything', () => {
	for (const file of [
		'package.json',
		'bun.lock',
		'src/core/package.json',
		'src/core/tsconfig.json',
		'.github/workflows/ci.yml',
		'src/core/vitest.config.ts',
		'src/core/vitest.timings.json',
		'scripts/ci/test-workers.mjs',
		'scripts/ci/test-sequencer.mjs',
	]) {
		const result = plan([file]);
		assert.equal(result.full, true, file);
		assert.equal(result.test.mode, 'all', file);
		assert.equal(result.test.shards.length, 6, file);
		assert.deepEqual(viewers(result), MATRIX_VIEWERS, file);
		assert.equal(result.pptx.run, true, file);
	}
});

test('a manual or scheduled run is always full', () => {
	const result = plan([], { full: true });
	assert.equal(result.full, true);
	assert.deepEqual(viewers(result), MATRIX_VIEWERS);
	assert.equal(result.pptx.run, true);
});

test('shards grow with the number of test files, to a cap of six', () => {
	assert.deepEqual(shardsFor(0, false), []);
	assert.deepEqual(shardsFor(1, false), [1]);
	assert.deepEqual(shardsFor(61, false), [1, 2]);
	assert.equal(shardsFor(10_000, false).length, 6);
	assert.equal(shardsFor(0, true).length, 6);
});

test('only format areas narrow the viewers to check', () => {
	assert.deepEqual(viewersOfArea('xlsx'), ['xlsx']);
	assert.deepEqual(viewersOfArea('pptx'), ['pptx']);
	assert.deepEqual(viewersOfArea('collab'), ALL_VIEWERS);
});

const pptx = (...files) => plan(files, { testFiles: 1 }).pptx;

test('a pptx binding change tests that package and runs only its own browser project', () => {
	const result = pptx('viewers/pptx/packages/vue/src/viewer/components/TableRenderer.vue');
	assert.deepEqual(result.tests, ['vue']);
	assert.deepEqual(result.e2e.projects, ['vue']);
	assert.deepEqual(
		result.e2e.matrix.map((entry) => entry.total),
		Array(PPTX_E2E_SHARDS.vue).fill(PPTX_E2E_SHARDS.vue),
	);
	assert.equal(result.e2e.specs, '');
	assert.equal(result.packaged, true);
});

test('a pptx test-only change runs its unit leg and no browser suite', () => {
	const result = pptx('viewers/pptx/packages/vue/src/viewer/table.test.ts');
	assert.deepEqual(result.tests, ['vue']);
	assert.deepEqual(result.e2e.projects, []);
	assert.equal(result.packaged, false);
});

test('shared pptx code tests every dependent package and runs the parity reference project', () => {
	const result = pptx('viewers/pptx/packages/shared/src/render/chart-axis.ts');
	assert.ok(result.tests.includes('shared') && result.tests.includes('svelte'));
	assert.ok(!result.tests.includes('core') && !result.tests.includes('tools'));
	assert.deepEqual(result.e2e.projects, ['react']);
});

test('the PowerPoint MCP server no longer drives shared UI or binding tests', () => {
	const result = pptx('viewers/pptx/packages/tools/src/server.ts');
	assert.deepEqual(result.tests, ['tools']);
	assert.deepEqual(result.e2e.projects, []);
	assert.equal(result.packaged, false);
});

test('an engine change runs every pptx unit leg and the reference project; its tests run nothing', () => {
	const result = pptx('src/core/pptx/core/core/runtime/PptxHandlerRuntimeSmartArt.ts');
	assert.equal(result.tests.length, 11);
	assert.deepEqual(result.e2e.projects, ['react']);
	assert.equal(pptx('src/core/pptx/core/core/runtime/smartart.test.ts').run, false);
	assert.equal(pptx('src/core/xlsx/model.ts').run, false);
});

test('another format area adds no pptx work, whatever else reaches the viewer', () => {
	// Each of these reaches pptx without running its engine legs; the docx and xlsx sources next to
	// them cannot break the viewer, so they must not turn the whole pptx run on.
	for (const reach of [
		'src/core/xml/lite.test.ts',
		'docs/pptx/guide/installation.md',
		'e2e/pptx/viewer-basics.spec.ts',
		'viewers/pptx/packages/cli/src/index.ts',
	]) {
		const result = pptx(reach, 'src/core/xlsx/model.ts', 'src/core/docx/model.ts');
		assert.deepEqual(result, pptx(reach), reach);
	}
	// A shared area next to them still reaches every leg, and so does a core file outside any area.
	assert.equal(pptx('src/core/xlsx/model.ts', 'src/core/xml/lite.ts').tests.length, 11);
	assert.equal(pptx('docs/pptx/guide/installation.md', 'src/core/index.ts').tests.length, 11);
});

test('changed spec files alone run just those specs, in every binding, on few shards', () => {
	const result = pptx('e2e/pptx/viewer-basics.spec.ts', 'e2e/pptx/smartart-reload.spec.ts');
	assert.deepEqual(result.tests, []);
	assert.deepEqual(result.e2e.projects, PPTX_BINDINGS);
	assert.deepEqual(
		result.e2e.matrix,
		PPTX_BINDINGS.map((project) => ({ project, shard: 1, total: 1 })),
	);
	assert.equal(result.e2e.specs, 'smartart-reload.spec.ts viewer-basics.spec.ts');
});

test('a demo runs its own binding; pptx docs run nothing', () => {
	assert.deepEqual(pptx('demos/pptx/demo-angular/src/app.component.ts').e2e.projects, ['angular']);
	assert.equal(pptx('docs/pptx/guide/installation.md').run, false);
});

test('suite-wide pptx files and CI configuration run the whole browser suite', () => {
	for (const file of [
		'e2e/pptx/global-setup.ts',
		'viewers/pptx/playwright.config.ts',
		'.github/workflows/ci.yml',
	]) {
		const result = pptx(file);
		assert.deepEqual(result.e2e.projects, PPTX_BINDINGS, file);
		const total = Object.values(PPTX_E2E_SHARDS).reduce((sum, count) => sum + count, 0);
		assert.equal(result.e2e.matrix.length, total, file);
		assert.equal(result.e2e.specs, '', file);
	}
});

const verifyOf = (name, ...files) =>
	plan(files, { testFiles: 1 })
		.viewers.find((viewer) => viewer.name === name)
		?.verify.split('\n') ?? [];

const browserOf = (name, ...files) =>
	plan(files, { testFiles: 1 })
		.viewerBrowser.filter((entry) => entry.name === name)
		.flatMap((entry) => entry.verify.split('\n'));

test('a demo change runs only its viewer typecheck and browser tests', () => {
	const result = plan(['demos/docx/demo-vanilla/main.ts'], { testFiles: 1 });
	assert.deepEqual(viewers(result), ['docx']);
	assert.deepEqual(verifyOf('docx', 'demos/docx/demo-vanilla/main.ts'), ['bun run typecheck']);
	const total = VIEWER_BROWSER_SHARDS.docx;
	assert.deepEqual(
		browserOf('docx', 'demos/docx/demo-vanilla/main.ts'),
		Array.from({ length: total }, (_, i) => `bun run test:browser -- --shard=${i + 1}/${total}`),
	);
	assert.equal(result.checks.core, false);
	assert.equal(result.pptx.run, false);
});

test('changed spec files alone run only those specs; support code runs the whole suite', () => {
	assert.deepEqual(browserOf('docx', 'e2e/docx/editor.spec.ts'), [
		'bun run test:browser -- editor.spec.ts',
	]);
	assert.equal(browserOf('docx', 'e2e/docx/helpers.ts').length, VIEWER_BROWSER_SHARDS.docx);
	// visio's test:browser also tests the packages, so it is never narrowed to specs
	assert.ok(
		browserOf('visio', 'e2e/visio/viewer.spec.ts').some((c) => c.includes('native-blocks')),
	);
});

test('a viewer test file, its MCP server and its docs run only what they can break', () => {
	assert.deepEqual(verifyOf('docx', 'viewers/docx/packages/react/src/a.test.ts'), [
		'bun run typecheck',
		'bun run test',
	]);
	const mcp = verifyOf('docx', 'viewers/docx/mcp/src/index.js');
	assert.equal(mcp.length, 1);
	assert.ok(mcp[0].includes('npm test'));
	assert.deepEqual(verifyOf('docx', 'docs/docx/guide.md'), []);
	assert.deepEqual(verifyOf('visio', 'docs/visio/site.test.mjs'), ['bun run test:docs']);
});

test('a product docs site under docs/ checks its viewer; the other docs folders stay inert', () => {
	assert.deepEqual(viewers(plan(['docs/visio/.vitepress/config.ts'])), ['visio']);
	assert.deepEqual(verifyOf('visio', 'docs/visio/theme.test.mjs'), ['bun run test:docs']);
	for (const file of ['docs/shared/mcp.md', 'docs/project/releasing.md', 'docs/README.md'])
		assert.deepEqual(plan([file]).viewers, [], file);
});

test('a product editor in ooxml-ui checks its own viewer; shared ui checks every viewer', () => {
	const editor = plan(['src/ui/src/docx/model-adapter.ts'], { testFiles: 1 });
	assert.deepEqual(viewers(editor), ['docx']);
	assert.equal(editor.pptx.run, false);
	const ribbon = plan(['src/ui/src/ribbon/ribbon.ts'], { testFiles: 1 });
	assert.deepEqual(viewers(ribbon), MATRIX_VIEWERS);
	assert.equal(ribbon.pptx.run, true);
});

test('a core test change runs the core tests and its typecheck, no viewer and no build', () => {
	const result = plan(['src/core/docx/parse.test.ts'], { testFiles: 1 });
	assert.equal(result.test.run, true);
	assert.deepEqual(result.viewers, []);
	assert.equal(result.pptx.run, false);
	assert.equal(result.build, false);
	assert.equal(result.typecheck.pptx, false);
});

test('a core test helper or security corpus change runs the core tests and typechecks only', () => {
	for (const file of [
		'src/core/test-support/security-corpus/cases/teams.ts',
		'src/core/pptx/test-support/signature-package.ts',
		'src/core/xlsx/__fixtures__/build.ts',
	]) {
		const result = plan([file], { testFiles: 1 });
		assert.equal(result.test.run, true, file);
		assert.deepEqual(result.viewers, [], file);
		assert.equal(result.pptx.run, false, file);
		assert.equal(result.build, false, file);
		assert.deepEqual(result.viewerBrowser, [], file);
	}
});

test('teams builds its packages before its typecheck and browser tests', () => {
	const verify = verifyOf('teams', 'demos/teams/react/main.tsx');
	assert.equal(verify[0], 'bun run build:packages');
	assert.ok(verify.indexOf('bun run typecheck') > 0);
});

test('PowerPoint product UI reaches its own bindings without unrelated viewers', () => {
	const result = plan(['src/ui/src/pptx/render/group-drill.ts'], { testFiles: 1 });
	assert.equal(result.pptx.run, true);
	assert.equal(result.build, true);
	assert.deepEqual(viewers(result), []);
	assert.ok(result.pptx.tests.includes('angular'));
	assert.ok(result.pptx.tests.includes('vanilla'));
});

test('manual runs are full unless they ask for the changes since a base', () => {
	const diff = (base) => (base === 'abc' ? ['src/core/xlsx/model.ts'] : undefined);
	assert.equal(plannedFiles('schedule', 'abc', 'changed', diff), undefined);
	assert.equal(plannedFiles('workflow_dispatch', 'abc', 'full', diff), undefined);
	assert.equal(plannedFiles('workflow_dispatch', '', 'changed', diff), undefined);
	assert.equal(plannedFiles('workflow_dispatch', undefined, undefined, diff), undefined);
	assert.deepEqual(plannedFiles('workflow_dispatch', 'abc', 'changed', diff), [
		'src/core/xlsx/model.ts',
	]);
	// A base git cannot diff (not in a fork's history) falls back to a full run.
	assert.equal(plannedFiles('workflow_dispatch', 'missing', 'changed', diff), undefined);
	assert.deepEqual(plannedFiles('push', 'abc', undefined, diff), ['src/core/xlsx/model.ts']);
});

test('a run on the base tests the core sources the branch changed, with vitest related', () => {
	const changed = ['src/core/xlsx/model.ts', 'docs/docx/index.md'];
	const result = onBasePlan(plan(changed), changed);
	assert.equal(result.test.mode, 'related');
	assert.deepEqual(result.test.related, ['xlsx/model.ts']);
	const viewerOnly = ['viewers/docx/packages/react/src/index.ts'];
	const none = onBasePlan(plan(viewerOnly), viewerOnly);
	assert.equal(none.test.run, false);
	assert.deepEqual(none.test.shards, []);
});

const lock = (workspaces, packages = '"left-pad": ["left-pad@1.0.0", "", {}, "sha"],') => `{
  "lockfileVersion": 1,
  "workspaces": {
    ${workspaces}
  },
  "packages": {
    ${packages}
  },
}`;
const ws = (path, deps) => `"${path}": { "name": "x", "dependencies": { ${deps} }, },`;
const reader = (before, after) => (path, side) => (side === 'base' ? before[path] : after[path]);

test('a lockfile with trailing commas parses, commas inside strings survive', () => {
	assert.deepEqual(parseLock('{"a": ["x,}", 1,], "b": {"c": 2,},}'), {
		a: ['x,}', 1],
		b: { c: 2 },
	});
	assert.throws(() => parseLock('{"a": '));
});

test('a lock change confined to placeable workspaces plans as their manifests', () => {
	const before = lock(ws('demos/pptx/demo-host-review', '"a": "^1.0.0"'));
	const after = lock(ws('demos/pptx/demo-host-review', '"a": "^1.1.0"'));
	assert.deepEqual(classifyLock(before, after), {
		workspaces: ['demos/pptx/demo-host-review'],
		resolved: false,
	});
	const refined = refineManifests(
		['bun.lock', 'demos/pptx/demo-host-review/package.json'],
		reader({ 'bun.lock': before }, { 'bun.lock': after }),
	);
	assert.deepEqual(refined.files.sort(), ['demos/pptx/demo-host-review/package.json']);
	assert.equal(refined.deps, false);
	const result = plan(refined.files);
	assert.equal(result.full, false);
	assert.deepEqual(result.pptx.e2e.projects, []);
	assert.equal(plan(['bun.lock']).full, true);
});

test('a lock change to a package no workspace installs, the root workspace or an unplaceable one runs everything', () => {
	const base = lock(ws('viewers/docx/packages/react', '"a": "^1"'));
	const resolved = lock(
		ws('viewers/docx/packages/react', '"a": "^1"'),
		'"left-pad": ["left-pad@1.0.1", "", {}, "sha2"],',
	);
	assert.deepEqual(classifyLock(base, resolved), { everything: true });
	assert.deepEqual(classifyLock(base, lock(ws('', '"a": "^1"'))), { everything: true });
	assert.deepEqual(classifyLock(base, lock(ws('mcp', '"a": "^1"'))), {
		everything: true,
	});
	assert.deepEqual(classifyLock(base, '{ not json'), { everything: true });
	assert.deepEqual(classifyLock(undefined, base), { everything: true });
	const refined = refineManifests(
		['bun.lock'],
		reader({ 'bun.lock': base }, { 'bun.lock': resolved }),
	);
	assert.deepEqual(refined, { files: ['bun.lock'], deps: true });
});

test('a release bump (versions and workspace ranges) plans as no change', () => {
	const entry = (path, name, version, deps) =>
		`"${path}": { "name": "${name}", "version": "${version}", "dependencies": { ${deps} }, },`;
	const workspaces = (core, react, range) =>
		[
			entry('', 'root', '0.0.0', '"left-pad": "^1"'),
			entry('src/core', 'ooxml-core', core, '"left-pad": "^1"'),
			entry('viewers/pptx/packages/react', 'pptx-react-viewer', react, `"ooxml-core": "${range}"`),
		].join('\n');
	const before = lock(workspaces('1.53.1', '4.80.1', '^1.53.1'));
	const after = lock(workspaces('1.54.0', '4.81.0', '^1.54.0'));
	assert.deepEqual(classifyLock(before, after), { workspaces: [], resolved: false });
	const manifest = (version, range) =>
		JSON.stringify({ name: 'pptx-react-viewer', version, dependencies: { 'ooxml-core': range } });
	const core = (version) =>
		JSON.stringify({ name: 'ooxml-core', version, exports: { '.': './a.js' } });
	const root = (version) => JSON.stringify({ name: 'root', version, devDependencies: { a: '1' } });
	const files = [
		'bun.lock',
		'package.json',
		'src/core/package.json',
		'src/core/CHANGELOG.md',
		'viewers/pptx/packages/react/package.json',
		'viewers/pptx/packages/react/CHANGELOG.md',
	];
	const refined = refineManifests(
		files,
		reader(
			{
				'bun.lock': before,
				'package.json': root('0.0.0'),
				'src/core/package.json': core('1.53.1'),
				'viewers/pptx/packages/react/package.json': manifest('4.80.1', '^1.53.1'),
			},
			{
				'bun.lock': after,
				'package.json': root('0.0.1'),
				'src/core/package.json': core('1.54.0'),
				'viewers/pptx/packages/react/package.json': manifest('4.81.0', '^1.54.0'),
			},
		),
	);
	assert.deepEqual(refined, {
		files: ['src/core/CHANGELOG.md', 'viewers/pptx/packages/react/CHANGELOG.md'],
		deps: false,
	});
	// The changelogs reach only the changelog check.
	const result = plan(refined.files);
	assert.equal(result.full, false);
	assert.equal(result.scripts, true);
	assert.equal(result.build, false);
	assert.equal(result.test.run, false);
	assert.deepEqual(result.viewers, []);
	assert.equal(result.pptx.run, false);
	// A range on a package that is not a workspace is a real dependency change.
	const external = refineManifests(
		['viewers/pptx/packages/react/package.json'],
		reader(
			{ 'viewers/pptx/packages/react/package.json': manifest('4.80.1', '^1.53.1') },
			{
				'viewers/pptx/packages/react/package.json': JSON.stringify({
					name: 'pptx-react-viewer',
					version: '4.80.1',
					dependencies: { 'ooxml-core': '^1.53.1', clsx: '^2' },
				}),
			},
		),
	);
	assert.deepEqual(external.files, ['viewers/pptx/packages/react/package.json']);
	assert.ok(plan(external.files).pptx.e2e.projects.includes('react'));
});

test('a root manifest change is configuration, a dependency change only in its dependency fields', () => {
	const root = (extra) =>
		JSON.stringify({ name: 'root', scripts: { test: 'a' }, devDependencies: { a: '1' }, ...extra });
	const refine = (after) =>
		refineManifests(
			['package.json'],
			reader({ 'package.json': root({}) }, { 'package.json': after }),
		);
	const scripts = refine(root({ scripts: { test: 'b' } }));
	assert.deepEqual(scripts, { files: ['package.json'], deps: false });
	// The planner runs everything, on the reference project only.
	assert.equal(plan(scripts.files, { reference: true }).full, true);
	assert.deepEqual(plan(scripts.files, { reference: true }).pptx.e2e.projects, ['react']);
	assert.deepEqual(refine(root({ devDependencies: { a: '2' } })), {
		files: ['package.json'],
		deps: true,
	});
	assert.deepEqual(refine('{'), { files: ['package.json'], deps: true });
});

test('every changelog runs the changelog check, the root one included', () => {
	for (const file of [
		'CHANGELOG.md',
		'src/ui/CHANGELOG.md',
		'viewers/docx/packages/react/CHANGELOG.md',
	]) {
		const result = plan([file]);
		assert.equal(result.scripts, true, file);
		assert.equal(result.ui, false, file);
		assert.deepEqual(result.viewers, [], file);
	}
});

test('a core manifest change is inert, a shipping change or everything', () => {
	const manifest = (extra) =>
		JSON.stringify({
			name: 'ooxml-core',
			version: '1.0.0',
			exports: { '.': './a.js' },
			dependencies: { a: '1' },
			scripts: { build: 'x' },
			...extra,
		});
	assert.equal(classifyCoreManifest(manifest({}), manifest({ version: '1.0.1' })).kind, 'inert');
	assert.equal(
		classifyCoreManifest(manifest({}), manifest({ exports: { '.': './a.js', './b': './b.js' } }))
			.kind,
		'shipping',
	);
	assert.deepEqual(classifyCoreManifest(manifest({}), manifest({ dependencies: { a: '2' } })), {
		kind: 'everything',
		deps: true,
	});
	assert.deepEqual(classifyCoreManifest(manifest({}), manifest({ scripts: { build: 'y' } })), {
		kind: 'everything',
		deps: false,
	});
	assert.equal(classifyCoreManifest(manifest({}), '{').kind, 'everything');
	const read = (a, b) => reader({ 'src/core/package.json': a }, { 'src/core/package.json': b });
	assert.deepEqual(
		refineManifests(['src/core/package.json'], read(manifest({}), manifest({ version: '2.0.0' })))
			.files,
		[],
	);
	const shipping = refineManifests(
		['src/core/package.json'],
		read(manifest({}), manifest({ files: ['dist'] })),
	);
	assert.deepEqual(shipping.files, [CORE_SHIPPING]);
	const planned = plan(shipping.files);
	assert.equal(planned.full, false);
	assert.equal(planned.build, true);
	assert.equal(planned.checks.core, true);
	assert.equal(planned.typecheck.strict, true);
	assert.equal(planned.test.run, true);
	assert.equal(planned.test.mode, 'changed');
	assert.deepEqual(viewers(planned), []);
	assert.equal(planned.pptx.run, false);
	assert.equal(plan(['src/core/package.json']).full, true);
});

test('a configuration full run uses the reference project, a dependency or nightly run all five', () => {
	const config = plan(['src/core/tsconfig.json'], { reference: true });
	assert.equal(config.full, true);
	assert.deepEqual(config.pptx.e2e.projects, ['react']);
	assert.equal(config.pptx.e2e.matrix.length, PPTX_E2E_SHARDS.react);
	assert.match(config.pptx.e2e.reason, /reference only/u);
	const deps = plan(['bun.lock']);
	assert.deepEqual(deps.pptx.e2e.projects, PPTX_BINDINGS);
	assert.match(deps.pptx.e2e.reason, /all bindings/u);
	const nightly = plan([], { full: true });
	assert.equal(nightly.pptx.e2e.projects.length, PPTX_BINDINGS.length);
	// A binding's own change on top of a config change still runs that binding.
	const both = plan(['src/core/tsconfig.json', 'demos/pptx/demo-vue/main.ts'], {
		reference: true,
	});
	assert.deepEqual(both.pptx.e2e.projects, ['react', 'vue']);
	assert.equal(plan(['viewers/pptx/packages/vue/src/a.ts']).pptx.e2e.reason, '');
});

const commits = ['head', 'c3', 'c2', 'c1', 'c0'];
const git =
	() =>
	(...args) => {
		if (args[0] === 'rev-parse') return 'head';
		if (args[0] === 'rev-list') return commits.join('\n');
		if (args[0] === 'merge-base') {
			const [, , candidate, ref] = args;
			if (commits.indexOf(candidate) >= commits.indexOf(ref)) return '';
			throw new Error('not an ancestor');
		}
		throw new Error(args.join(' '));
	};
const runs =
	(...shas) =>
	async () => ({
		workflow_runs: shas.map((sha) => ({ head_sha: sha, conclusion: 'success', event: 'push' })),
	});
const lookup = (before, fetchJson, token = 't') =>
	pushBase({ before, repo: 'o/r', token, exec: git(), fetchJson });

test('a push plans from the newest green ancestor when it is older than the event base', async () => {
	assert.deepEqual(await lookup('c3', runs('c1', 'c0')), { base: 'c1', source: 'green' });
	// The event's own base is the green commit, or older than it: keep it.
	assert.deepEqual(await lookup('c1', runs('c1')), { base: 'c1', source: 'before' });
	assert.deepEqual(await lookup('c1', runs('c3')), { base: 'c1', source: 'before' });
	// HEAD's own run is not a base, and nothing green means a full run.
	assert.deepEqual(await lookup('c3', runs('head')), { base: '', source: 'none' });
});

test('a failed lookup, a missing token or non-success runs fall back safely', async () => {
	const fail = async () => {
		throw new Error('503');
	};
	assert.deepEqual(await lookup('c3', fail), { base: '', source: 'error' });
	assert.deepEqual(await lookup('c3', runs('c0'), ''), { base: '', source: 'error' });
	const other = async () => ({
		workflow_runs: [
			{ head_sha: 'c0', conclusion: 'failure', event: 'push' },
			{ head_sha: 'c1', conclusion: 'success', event: 'pull_request' },
		],
	});
	assert.deepEqual(await lookup('c3', other), { base: '', source: 'none' });
});

test('a full pptx run gives react more shards than the other bindings', () => {
	const { matrix } = pptx('e2e/pptx/global-setup.ts').e2e;
	for (const project of PPTX_BINDINGS) {
		const entries = matrix.filter((entry) => entry.project === project);
		assert.equal(entries.length, PPTX_E2E_SHARDS[project], project);
		assert.deepEqual(
			entries.map((entry) => [entry.shard, entry.total]),
			entries.map((_, i) => [i + 1, PPTX_E2E_SHARDS[project]]),
			project,
		);
	}
	assert.ok(PPTX_E2E_SHARDS.react > PPTX_E2E_SHARDS.vue);
});

test('viewer browser suites run in their own sharded entries, not in the viewers list', () => {
	const result = plan([], { full: true });
	for (const viewer of result.viewers)
		assert.doesNotMatch(viewer.verify, /test:browser|playwright/u, viewer.name);
	for (const name of Object.keys(VIEWER_BROWSER_SHARDS)) {
		const entries = result.viewerBrowser.filter((entry) => entry.name === name);
		assert.equal(entries.length, VIEWER_BROWSER_SHARDS[name], name);
		entries.forEach((entry, i) => {
			assert.equal(entry.shard, i + 1);
			assert.equal(entry.total, VIEWER_BROWSER_SHARDS[name]);
			assert.equal(entry.dir, `viewers/${name}`);
			if (entry.total > 1)
				assert.match(entry.verify, new RegExp(`--shard=${i + 1}/${entry.total}`, 'u'));
			else assert.doesNotMatch(entry.verify, /--shard/u);
			assert.doesNotMatch(entry.verify, /playwright install/u);
		});
	}
});

test('visio shards the main Playwright run and spreads the chained runs over the shards', () => {
	const entries = plan([], { full: true }).viewerBrowser.filter((entry) => entry.name === 'visio');
	const { sharded, rest } = VIEWERS.visio.browserChain;
	const before = VIEWERS.visio.before.browser;
	assert.equal(entries.length, VIEWER_BROWSER_SHARDS.visio);
	// Every command of the unsharded run runs exactly once across the shards.
	const commands = entries.flatMap((entry) => entry.verify.split('\n'));
	for (const command of rest)
		assert.equal(commands.filter((c) => c === command).length, 1, command);
	entries.forEach((entry, i) => {
		const lines = entry.verify.split('\n');
		assert.ok(lines.includes(`${sharded} --shard=${i + 1}/${entries.length}`), entry.verify);
		// A shard with a chained run builds the packages it reads first; one without does not.
		const chained = rest.some((command) => lines.includes(command));
		assert.equal(lines[0] === before[0], chained, entry.verify);
	});
	assert.ok(entries.some((entry) => !rest.some((command) => entry.verify.includes(command))));
	// Unsharded, the local run is the whole chain in order.
	assert.deepEqual(entries[0].local.split('\n'), [...before, sharded, ...rest]);
});

test("visio's browser chain matches its test:browser script", () => {
	const manifest = new URL('../../viewers/visio/package.json', import.meta.url);
	const script = JSON.parse(readFileSync(manifest, 'utf8')).scripts['test:browser'];
	const { sharded, rest } = VIEWERS.visio.browserChain;
	const chain = [sharded, ...rest].map((command) => command.replace(/^bun x /u, ''));
	assert.deepEqual(script.split(' && '), chain);
});

test('changed specs narrow a viewer browser run to one unsharded entry', () => {
	const result = plan(['e2e/docx/editing.spec.ts']);
	assert.deepEqual(
		result.viewerBrowser.map(({ name, shard, total }) => ({ name, shard, total })),
		[{ name: 'docx', shard: 1, total: 1 }],
	);
	assert.match(result.viewerBrowser[0].verify, /test:browser -- editing\.spec\.ts$/mu);
});

test('the browser jobs cache Playwright browsers and ci-success waits on the new jobs', () => {
	const workflow = readFileSync(new URL('../../.github/workflows/ci.yml', import.meta.url), 'utf8');
	const job = (name) =>
		workflow.match(new RegExp(`^  ${name}:\\r?\\n([\\s\\S]*?)(?=^  \\S)`, 'm'))?.[1] ?? '';
	for (const name of ['pptx-e2e', 'pptx-e2e-packaged', 'viewer-browser']) {
		assert.match(job(name), /path: ~\/\.cache\/ms-playwright/u, name);
		// Keyed on the Playwright version, which names the browsers, so a release bump keeps them.
		assert.match(
			job(name),
			/key: playwright-\$\{\{ runner\.os \}\}-\$\{\{ steps\.setup\.outputs\.playwright-version \}\}/u,
			name,
		);
		assert.match(job(name), /- id: setup\r?\n\s+uses: \.\/\.github\/actions\/setup/u, name);
	}
	assert.match(job('ui-test'), /--shard=\$\{\{ matrix\.shard \}\}\/3/u);
	const needs = /^  ci-success:[\s\S]*?needs:\s*\[([^\]]*)\]/m.exec(workflow)?.[1] ?? '';
	for (const name of [
		'ui',
		'ui-test',
		'viewers',
		'viewer-browser',
		'pptx-checks',
		'core-package-checks',
	])
		assert.match(needs, new RegExp(`\\b${name}\\b`, 'u'), name);
});

test('browser shards share built demos and an immutable timing baseline', () => {
	const workflow = readFileSync(new URL('../../.github/workflows/ci.yml', import.meta.url), 'utf8');
	const job = (name) =>
		workflow.match(new RegExp(`^  ${name}:\\r?\\n([\\s\\S]*?)(?=^  \\S)`, 'm'))?.[1] ?? '';
	assert.match(job('pptx-build'), /bun e2e-build\.ts/);
	assert.doesNotMatch(job('pptx-build'), /bun run typecheck|bun run test:binding-packages/);
	assert.match(job('pptx-checks'), /bun run test:binding-packages/);
	assert.match(job('core-package-checks'), /bun run test:package/);
	assert.match(job('pptx-e2e'), /name: pptx-demo-dist/);
	assert.doesNotMatch(job('pptx-e2e'), /bun run build/);
	// The shipping smoke must retain a build with no injected test handle.
	assert.match(job('pptx-e2e-packaged'), /bun run build/);
	assert.doesNotMatch(job('pptx-e2e-packaged'), /name: pptx-demo-dist/);
	assert.match(job('pptx-e2e'), /name: browser-timing-baseline/);
	assert.match(job('pptx-e2e'), /PPTX_E2E_SHARD:/);
	assert.doesNotMatch(job('pptx-e2e'), /--shard=/);
});

test('local verification preserves the same narrowed browser specs as CI', () => {
	for (const product of ['docx', 'xlsx', 'teams']) {
		const entry = plan([`e2e/${product}/example.spec.ts`]).viewerBrowser[0];
		assert.ok(entry, product);
		assert.match(entry.local, /example\.spec\.ts/, product);
		assert.doesNotMatch(entry.local, /--shard=/, product);
	}
});

test('shared browser runtime changes reach the configs that import them', () => {
	const shared = plan(['scripts/perf/browser-performance.mjs']);
	assert.deepEqual([...new Set(shared.viewerBrowser.map((item) => item.name))].sort(), [
		'docx',
		'visio',
		'xlsx',
	]);
	assert.deepEqual(shared.pptx.e2e.projects, PPTX_BINDINGS);
	for (const script of ['browser-shards', 'browser-timing-reporter', 'merge-browser-timings']) {
		const result = plan([`scripts/ci/${script}.mjs`]);
		assert.deepEqual(result.pptx.e2e.projects, PPTX_BINDINGS);
		assert.equal(result.viewerBrowser.length, 0);
	}
	assert.equal(plan(['scripts/ci/browser-shards.test.mjs']).pptx.run, false);
});

test('a release note runs the script tests that check it, and nothing else', () => {
	const result = plan(['docs/releases/2.0/notes/N1.md']);
	assert.equal(result.scripts, true);
	assert.equal(result.typecheck.strict, false);
	assert.equal(result.pptx.run, false);
	assert.equal(result.viewerBrowser.length, 0);
});

test('a sample or its generator runs the script tests that check the samples', () => {
	for (const file of ['samples/generators/xlsx/index.ts', 'samples/manifest.json']) {
		const result = plan([file]);
		assert.equal(result.scripts, true, file);
		assert.equal(result.typecheck.strict, false, file);
		assert.equal(result.pptx.run, false, file);
		assert.equal(result.viewerBrowser.length, 0, file);
	}
});

test('translated strings run the script test that holds them to the published terms', () => {
	for (const file of [
		'src/core/xlsx/ui/commands/i18n/rules.ts',
		'src/core/diagram/strings/ja.ts',
		'src/ui/src/docx/builtin-style-names.ts',
		'viewers/pptx/packages/locales/src/ko/ribbon.ts',
	])
		assert.equal(plan([file]).scripts, true, file);
});

test('a core area the sample generators import runs the script tests, its tests do not', () => {
	for (const file of [
		'src/core/docx/save.ts',
		'src/core/xlsx/write/save.ts',
		'src/core/pptx/core/builders/sdk/SlideBuilder.ts',
		'src/core/visio/edit.ts',
		'src/core/drawingml/raster-encode.ts',
		'src/core/chart/write/chart-space.ts',
		'src/core/diagram/write/data.ts',
		'src/core/opc/content-types.ts',
	])
		assert.equal(plan([file]).scripts, true, file);
	for (const file of [
		'src/core/docx/save.test.ts',
		'src/core/units/emu.ts',
		'src/core/teams/client.ts',
		'src/ui/src/docx/schema.ts',
	])
		assert.equal(plan([file]).scripts, false, file);
});

test('only what the gallery shows or opens runs the browser gates for a samples change', () => {
	for (const file of [
		'samples/manifest.json',
		'samples/thumbnails/technical-report.webp',
		'samples/xlsx/financial-model.xlsx',
		'samples/visio/platform-architecture.vsdx',
	])
		assert.equal(plan([file]).a11y.run, true, file);
	for (const file of [
		'samples/README.md',
		'samples/tsconfig.json',
		'samples/generators/build.ts',
		'samples/generators/docx/report/data.ts',
		'samples/generators/thumbnails.json',
	]) {
		assert.equal(plan([file]).a11y.run, false, file);
		assert.equal(plan([file]).scripts, true, file);
	}
});

test('the accessibility gates run for the suite, the shared UI, the viewers and the gates', () => {
	const suiteOnly = ['suite'];
	const all = ['suite', ...PPTX_BINDINGS.map((binding) => `pptx-${binding}`)];
	const gates = (files) => plan(files).a11y;
	for (const file of [
		'viewers/office-suite/src/session.js',
		'site/index.html',
		'src/ui/src/docx/schema.ts',
		'viewers/docx/packages/react/src/index.ts',
		'demos/xlsx/src/main.ts',
		'samples/docx/technical-report.docx',
		'scripts/suite/build-samples-page.mjs',
	]) {
		assert.equal(gates([file]).run, true, file);
		assert.deepEqual(gates([file]).projects, suiteOnly, file);
		assert.equal(gates([file]).matrix.length, A11Y_SHARDS.suiteOnly, file);
	}
	// A change PowerPoint can see adds the five demo projects, built once by pptx-build.
	for (const file of [
		'src/ui/src/ribbon/ribbon.ts',
		'src/ui/src/pptx/render/editor-keymap.ts',
		'viewers/pptx/packages/vue/src/index.ts',
		'e2e/a11y/keyboard.spec.ts',
	]) {
		assert.deepEqual(gates([file]).projects, all, file);
		assert.equal(gates([file]).matrix.length, A11Y_SHARDS.withPowerPoint, file);
		assert.equal(plan([file]).build, true, file);
	}
	assert.deepEqual(gates(['package.json']).projects, all);
	// The suite shell alone still builds the core and the UI the gates run on.
	assert.equal(plan(['site/index.html']).build, true);
	assert.equal(plan(['site/index.html']).ui, true);
});

test('the accessibility gates skip core-only, test-only and docs changes', () => {
	for (const file of [
		'src/core/docx/model.ts',
		'src/core/docx/write.test.ts',
		'src/core/xlsx/write/test-support/workbook.ts',
		'src/ui/src/dialog/dialog.test.ts',
		'docs/docx/index.md',
		'docs/accessibility.md',
		'README.md',
	])
		assert.equal(plan([file]).a11y.run, false, file);
	assert.deepEqual(plan(['docs/accessibility.md']).a11y.matrix, []);
});

test('a core writer change runs the export round trip, and only that', () => {
	for (const file of [
		'src/core/docx/write-table.ts',
		'src/core/xlsx/write/worksheet.ts',
		'src/core/pptx/core/core/runtime/PptxHandlerRuntimeSaveElements.ts',
		'src/core/drawingml/write-fill.ts',
	]) {
		const gates = plan([file]).a11y;
		assert.equal(gates.run, true, file);
		assert.deepEqual(gates.specs, ['export.spec.ts'], file);
		assert.deepEqual(gates.projects, ['suite'], file);
		assert.equal(gates.matrix.length, A11Y_SHARDS.suiteOnly, file);
	}
	// Anything else the gates read runs every spec.
	assert.deepEqual(plan(['src/core/docx/write.ts', 'site/index.html']).a11y.specs, []);
	assert.deepEqual(plan([], { full: true }).a11y.specs, []);
});

test('the OneDrive save check runs for the mergers, the storage sessions and the suite', () => {
	for (const file of [
		'src/core/xlsx/collab/merge-cell.ts',
		'src/core/docx/merge-snapshots.ts',
		'src/core/text/merge-three-way.ts',
		'src/core/embedding/storage-session.ts',
		'viewers/office-suite/src/cloud-files.js',
		'scripts/suite/suite-onedrive-check.mjs',
		'scripts/suite/suite-live-check.mjs',
		'src/core/xlsx/collab/live-adopt.ts',
		'scripts/test-support/onedrive-merge-checks.mjs',
	]) {
		const { a11y, build, ui } = plan([file]);
		assert.equal(a11y.run && a11y.onedrive, true, file);
		assert.equal(build && ui, true, file);
	}
	assert.equal(plan(['src/core/docx/write-table.ts']).a11y.onedrive, false);
	assert.equal(plan(['src/core/xlsx/collab/merge-snapshots.test.ts']).a11y.run, false);
});

test('the baselines are compared with a real commit, even for a full plan', () => {
	const commits = { HEAD: 'h', 'HEAD^': 'p', before: 'b', 'origin/main': 'h' };
	const commitOf = (ref) => commits[ref] ?? '';
	assert.equal(baselineBase(['', 'before', 'HEAD^'], commitOf), 'b');
	// A base git cannot find, or HEAD itself, is passed over.
	assert.equal(baselineBase(['gone', 'origin/main', 'HEAD^'], commitOf), 'p');
	assert.equal(baselineBase(['gone'], commitOf), '');
});

test('the byte budgets run when shipped code, the suite site or the budgets change', () => {
	for (const file of [
		'src/core/xml/parse.ts',
		'src/ui/src/docx/editor-core.ts',
		'src/ui/tsup.config.ts',
		'viewers/office-suite/src/main.js',
		'viewers/pptx/packages/vanilla/src/viewer/PptxViewer.ts',
		'site/index.html',
		'scripts/perf/perf-budgets.json',
		'scripts/perf/perf-budget-pptx.mjs',
		'scripts/perf/perf-budget-routes.mjs',
		'scripts/suite/build-suite.mjs',
	]) {
		const result = plan([file]);
		assert.equal(result.budgets, true, file);
		// The job measures the core and ooxml-ui builds.
		assert.equal(result.build && result.ui, true, file);
	}
	for (const file of [
		'src/core/xml/parse.test.ts',
		'viewers/office-suite/src/settings.test.js',
		'scripts/perf/perf-budgets.test.mjs',
		'site/docs/index.html',
		'viewers/docx/packages/react/src/index.ts',
		'docs/project/performance-budgets.md',
	])
		assert.equal(plan([file]).budgets, false, file);
	assert.equal(plan([], { full: true }).budgets, true);
});

test("the suite's own unit tests run for its files and for what they are built on", () => {
	for (const file of [
		'viewers/office-suite/src/powerpoint-parts.js',
		'viewers/office-suite/src/powerpoint-parts.test.js',
		'viewers/office-suite/package.json',
		'src/ui/src/files/__fixtures__/live-simulation.ts',
		'src/ui/src/suite/comment-read-store.ts',
		'src/core/embedding/storage-session.ts',
		'viewers/pptx/packages/locales/src/de/application-shell.ts',
	]) {
		const result = plan([file]);
		assert.equal(result.suiteUnit, true, file);
		// The job runs on the core and ooxml-ui builds.
		assert.equal(result.build && result.ui, true, file);
	}
	for (const file of [
		'viewers/office-suite/README.md',
		'src/core/xml/parse.test.ts',
		'viewers/docx/packages/react/src/index.ts',
		'viewers/pptx/packages/react/src/index.ts',
		'docs/suite/storage-integrations.md',
	])
		assert.equal(plan([file]).suiteUnit, false, file);
	assert.equal(plan([], { full: true }).suiteUnit, true);
});

test("ci-success waits on the suite's own unit tests, all of them", () => {
	const workflow = readFileSync(new URL('../../.github/workflows/ci.yml', import.meta.url), 'utf8');
	const job = workflow.match(/^  suite-unit:\r?\n([\s\S]*?)(?=^  \S)/m)?.[1] ?? '';
	assert.match(job, /needs: \[plan, build\]/u);
	assert.match(job, /plan\.outputs\.plan\)\.suiteUnit/u);
	assert.match(job, /name: core-dist/u);
	assert.match(job, /name: ui-dist/u);
	assert.match(job, /--cwd viewers\/office-suite test:unit/u);
	const needs = /^  ci-success:[\s\S]*?needs:\s*\[([^\]]*)\]/m.exec(workflow)?.[1] ?? '';
	assert.match(needs, /\bsuite-unit\b/u);
	// A list of files would leave the next test out.
	const { scripts } = JSON.parse(
		readFileSync(new URL('../../viewers/office-suite/package.json', import.meta.url), 'utf8'),
	);
	assert.equal(scripts['test:unit'], 'node --test "src/**/*.test.js"');
});

test('ci-success waits on the byte budgets, which run on the build job output', () => {
	const workflow = readFileSync(new URL('../../.github/workflows/ci.yml', import.meta.url), 'utf8');
	const job = workflow.match(/^  perf-budgets:\r?\n([\s\S]*?)(?=^  \S)/m)?.[1] ?? '';
	assert.match(job, /needs: \[plan, build\]/u);
	assert.match(job, /plan\.outputs\.plan\)\.budgets/u);
	assert.match(job, /name: core-dist/u);
	assert.match(job, /name: ui-dist/u);
	assert.match(job, /path: ~\/\.cache\/ms-playwright/u);
	assert.match(job, /node scripts\/perf\/perf-budgets\.mjs check/u);
	const needs = /^  ci-success:[\s\S]*?needs:\s*\[([^\]]*)\]/m.exec(workflow)?.[1] ?? '';
	assert.match(needs, /\bperf-budgets\b/u);
});
