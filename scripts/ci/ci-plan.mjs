#!/usr/bin/env node
// Decides what CI has to run for a change, so a docs edit does not run the unit suite and a
// one-file change does not start six runners.
//
//   node scripts/ci/ci-plan.mjs --base <sha> --event <push|pull_request|schedule|workflow_dispatch>
//     [--scope full|changed]   (manual runs only: plan from --base instead of everything)
//     [--head <rev>]           (manual, scope changed: plan from the changes between this commit
//                               and its ancestor HEAD, the dispatched commit, and run them there)
//
// Prints the plan as JSON and, with GITHUB_OUTPUT set, writes it as the `plan` output. The planner is
// deliberately conservative: anything it cannot place (a root manifest, a tsconfig, this file, the
// workflow) runs everything, and the nightly run is always a full one, so a missed dependency edge
// in `vitest --changed` is caught within a day instead of never.
import { execFileSync } from 'node:child_process';
import { appendFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { pushBase } from './ci-base.mjs';
import { repositoryGraph } from './ci-graph.mjs';
import { SHIPPING_AREA, gitReader, refineManifests } from './ci-manifests.mjs';

export const MAX_SHARDS = 6;
/** Test files one shard should take before another runner is worth its start-up cost. */
export const FILES_PER_SHARD = 60;
const ZERO_SHA = /^0+$/;

/** A copy of a viewer's standalone MCP server, installed on its own from the registry as a user would. */
const STANDALONE_MCP =
	'tmp=$(mktemp -d) && node ../../scripts/checks/copy-mcp-sources.mjs mcp "$tmp" && (cd "$tmp" && npm install --ignore-scripts --no-package-lock && npm test)';
export const PLAYWRIGHT_INSTALL = 'bun x playwright install --with-deps chromium';

/**
 * The viewers that live in this repository under `viewers/<name>`, and the commands that verify
 * each (run in order from the viewer's directory after the core and `ooxml-ui` are built, because
 * the viewers resolve `ooxml-ui` to the workspace copy through its `dist`). They replace the
 * CI each viewer had when it was a repository of its own.
 *
 * The commands are grouped by what can break them (see `viewerGroups`), so a change runs only the
 * groups it reaches: a demo or a spec its browser tests, a test file its unit tests, the MCP server
 * its own check. `before` lists commands a group needs first; `specFilter` says changed spec files
 * can be handed to `test:browser` to run only those.
 */
export const VIEWERS = {
	pptx: {
		name: 'pptx',
		dir: 'viewers/pptx',
		// More than one runner fits in the viewers job's ceiling (a ~20-minute unit suite and a
		// browser suite of hours of runner time), so pptx has its own jobs in ci.yml (`pptx-*`):
		// one build whose output the rest share, a unit job per package, the browser suite by
		// framework and shard, and the packaged-build smoke. `ownJobs` keeps it out of `viewers`;
		// `verify` is what its build job runs. Its `test:scripts` stays out: those scripts ran the
		// CI and releases of its own repository.
		ownJobs: true,
		verify: [
			'bun run build:packages',
			'node ../../scripts/checks/check-shipped-css.mjs viewers/pptx src/ui',
			'bun run typecheck',
			'bun run e2e:contract',
			'bun run check:viewer-props',
			'bun run test:binding-packages',
			'bun run check:tree-shaking',
		],
	},
	docx: {
		name: 'docx',
		dir: 'viewers/docx',
		groups: {
			types: ['bun run typecheck'],
			unit: ['bun run test'],
			scripts: ['bun run test:scripts'],
			mcp: [STANDALONE_MCP],
			browser: ['bun run test:browser'],
			packages: [
				'bun run build:packages',
				'node ../../scripts/checks/check-shipped-css.mjs viewers/docx',
				'bun run check:published',
				'bun run pack:smoke --workspace-runtime',
				'bun run check:shared',
			],
		},
		// `test:browser` is plain `playwright test`, so changed spec files can be passed through.
		specFilter: true,
	},
	xlsx: {
		name: 'xlsx',
		dir: 'viewers/xlsx',
		groups: {
			types: ['bun run typecheck'],
			unit: ['bun run test'],
			scripts: ['bun run test:scripts'],
			mcp: [STANDALONE_MCP],
			browser: ['bun run test:browser'],
			packages: [
				'bun run build:packages',
				'node ../../scripts/checks/check-shipped-css.mjs viewers/xlsx',
				'bun run check:published',
				'bun run pack:smoke --workspace-runtime',
				'bun run check:shared',
			],
		},
		specFilter: true,
	},
	visio: {
		name: 'visio',
		dir: 'viewers/visio',
		// What `bun run check` runs, split by what each step can be broken by.
		groups: {
			format: ['bun run fmt:check'],
			types: ['bun run typecheck'],
			unit: [
				'bun run check:core',
				'bun run check:converter',
				'bun run test',
				'bun run check:bindings',
			],
			docs: ['bun run test:docs'],
			mcp: [STANDALONE_MCP],
			browser: ['bun run test:browser'],
			packages: [
				'bun run build',
				'bun run test:worker',
				'bun run test:package',
				'bun run build:packages',
				'node ../../scripts/checks/check-shipped-css.mjs viewers/visio',
				'node scripts/test-packages.mjs --workspace-runtime',
			],
		},
		// Its `test:browser` also loads the built packages in a browser, through the consumer
		// project `test:packages` writes (`.package-build/consumer.txt`), so both run first.
		before: {
			browser: ['bun run build:packages', 'node scripts/test-packages.mjs --workspace-runtime'],
		},
		// `test:browser` chains three commands, so `--shard` cannot be passed through it:
		// `browserShardCommands` shards the first and gives the other two a shard each.
		browserChain: {
			sharded: 'bun x playwright test',
			rest: [
				'bun x playwright test --config native-blocks.playwright.config.ts',
				'node scripts/test-packages-browser.mjs --workspace-runtime',
			],
		},
	},
	teams: {
		name: 'teams',
		dir: 'viewers/teams',
		groups: {
			types: ['bun run typecheck'],
			unit: ['bun run test'],
			scripts: ['bun run test:scripts'],
			browser: ['bun run test:browser'],
			packages: [
				'bun run build:packages',
				'node ../../scripts/checks/check-shipped-css.mjs viewers/teams',
				'bun run check:published',
				'bun run pack:smoke --workspace-runtime',
			],
		},
		// The demos resolve the framework packages through their built dist.
		before: { types: ['bun run build:packages'], browser: ['bun run build:packages'] },
		specFilter: true,
	},
};
/** The order a viewer's check groups run in. */
const GROUP_ORDER = ['format', 'types', 'unit', 'scripts', 'docs', 'mcp', 'browser', 'packages'];
const ALL_GROUPS = new Set(GROUP_ORDER);
const ALL_VIEWERS = Object.keys(VIEWERS);

/** Files whose change can affect everything: dependencies, compiler and test configuration, CI. */
const EVERYTHING =
	/^(package\.json|bun\.lockb?|\.oxfmtrc\.json|\.github\/workflows\/ci\.yml|scripts\/ci\/ci-(plan|base|manifests|graph|lockfile)\.(mjs|test\.mjs)|scripts\/ci\/test-(workers|sequencer)\.(mjs|d\.mts)|src\/core\/(package\.json|tsconfig[^/]*\.json|vitest\.[^/]+|tsup[^/]*\.ts|tsdown[^/]*\.ts))$/;
/**
 * A product docs site lives at `docs/<viewer>/` but is checked by its viewer, so the planner reads
 * it as the viewer's `docs/` folder (`viewers/<viewer>/docs/`) before the generic `docs/` rule.
 */
const VIEWER_SITE = /^docs\/(docx|xlsx|pptx|visio|teams)\//;
export const asViewerPath = (file) => file.replace(VIEWER_SITE, 'viewers/$1/docs/');
/** Files that change nothing CI checks. */
const INERT = /^(docs\/|[^/]+\.md$|LICENSE|NOTICE|\.gitignore|\.gitattributes|\.claude\/|memory\/)/;
/** Changelogs, which the release flow writes: only the changelog check in the `scripts` job reads them. */
const CHANGELOG = /(^|\/)CHANGELOG\.md$/;
/** Top-level files of a viewer that change nothing CI checks (its docs are checked by its own tests). */
const VIEWER_INERT = /^viewers\/[^/]+\/([^/]+\.md|LICENSE|NOTICE|\.gitignore|\.gitattributes)$/;
/**
 * The viewer a path belongs to, or undefined: its own folder under `viewers/`, and the demos and
 * browser tests the viewers keep at the root (`demos/<viewer>/`, `e2e/<viewer>/`).
 */
const viewerOfFile = (file) => /^(?:viewers|demos|e2e)\/([^/]+)\//.exec(file)?.[1];

/** The area a format owns: only its own viewer can break. */
// `SHIPPING_AREA` is a change to the core's shipped manifest fields: it breaks no viewer's checks.
const AREA_VIEWERS = {
	docx: ['docx'],
	xlsx: ['xlsx'],
	visio: ['visio'],
	teams: ['teams'],
	pptx: ['pptx'],
	[SHIPPING_AREA]: [],
};

/** Which in-repo viewers a change under `src/core/<area>/` can break. Shared areas can break all of them. */
export function viewersOfArea(area) {
	return AREA_VIEWERS[area] ?? ALL_VIEWERS;
}

/**
 * What the import graph (ci-graph.mjs) says a shared source file reaches: the owner keys of viewers
 * (`docx`, `docx:mcp`, `pptx`, `pptx:react`, ...), or undefined when there is no graph or it cannot
 * say (not a module, or no viewer imports it), and the area rules decide instead.
 */
export function graphReach(reach, file) {
	const keys = reach?.(file);
	if (!keys) return undefined;
	const viewers = [...keys].filter((key) => ALL_VIEWERS.includes(key.split(':')[0]));
	return viewers.length > 0 ? new Set(viewers) : undefined;
}

/** Shard indexes for `count` test files: none for zero, one per `FILES_PER_SHARD`, at most six. */
export function shardsFor(count, full) {
	if (full) return Array.from({ length: MAX_SHARDS }, (_, i) => i + 1);
	if (count <= 0) return [];
	const n = Math.min(MAX_SHARDS, Math.max(1, Math.ceil(count / FILES_PER_SHARD)));
	return Array.from({ length: n }, (_, i) => i + 1);
}

/** The pptx viewer's packages and the ones each depends on, for the unit legs a change reaches. */
const PPTX_DEPENDS_ON = {
	core: [],
	tools: ['core'],
	shared: ['core'],
	locales: ['shared'],
	react: ['core', 'shared', 'locales'],
	react18: ['react'],
	vue: ['core', 'shared', 'locales'],
	angular: ['core', 'shared', 'locales'],
	vanilla: ['core', 'shared', 'locales'],
	svelte: ['core', 'shared', 'locales'],
	cli: ['core', 'react'],
};
const PPTX_LEGS = Object.keys(PPTX_DEPENDS_ON);
/** The five bindings, which are also the Playwright projects (one demo each). */
export const PPTX_BINDINGS = ['react', 'vue', 'angular', 'vanilla', 'svelte'];
/**
 * The Playwright project a cross-binding change runs. React is the parity reference: its parity
 * specs drive all five demos and diff them against it. The other four run for their own changes,
 * and all five on the nightly, manual full runs and changes to dependencies. A configuration or CI
 * change on a push or pull request runs the reference alone.
 */
const PPTX_REFERENCE_PROJECT = 'react';
/**
 * Shards per Playwright project for a full run of the suite. With the timing-balanced shards a
 * full run's suite work was, per project, react 50, vue 32, angular 37, vanilla 40 and svelte 31
 * minutes (52 runs, November 2026), and each job spends about 1.4 minutes starting up. At 14 and
 * 7 shards a job ran only 3.5 to 5.7 minutes of tests, so a sixth of the suite's runner time was
 * start-up while the 20-runner cap bounded the run. These counts keep shards near six minutes,
 * well inside the 35-minute job limit; the scheduler model (C1 evidence, compare2.mjs) puts a full
 * run 0.8 minutes and 29 runner-minutes lower.
 */
export const PPTX_E2E_SHARDS = { react: 8, vue: 4, angular: 5, vanilla: 5, svelte: 4 };
/** Shard ceiling when only changed specs run. */
const PPTX_SPEC_SHARDS_MAX = 10;
/** Changed spec files one shard takes when only specs changed. */
const PPTX_SPECS_PER_SHARD = 5;

/** The legs that test `leg`'s code: itself and every leg depending on it, transitively. */
function pptxDependents(leg) {
	const out = new Set([leg]);
	let grew = true;
	while (grew) {
		grew = false;
		for (const [key, deps] of Object.entries(PPTX_DEPENDS_ON)) {
			if (!out.has(key) && deps.some((dep) => out.has(dep))) {
				out.add(key);
				grew = true;
			}
		}
	}
	return out;
}

/** Tests, and the fixtures and helpers only tests import: none of them ships or reaches a viewer. */
const isTestFile = (path) =>
	/(\.test\.[cm]?[jt]sx?|\/(__tests__|__fixtures__|test-support)\/)/.test(path);

/**
 * What the pptx jobs run for a change. `reaches` is true when the change reaches the viewer at all
 * (its own files, an area of the core it reads, `ooxml-ui`, or everything). A change inside one
 * package runs that package's unit leg and its dependents' and, unless it only touched tests, the
 * browser suite for the binding it belongs to (the parity reference for shared packages). A change
 * to spec files alone runs just those specs. Configuration, fixtures and support code the whole
 * suite depends on run all of it.
 */
export function pptxPlan(files, { everything, reaches, reference = false, reach }) {
	const none = {
		run: false,
		tests: [],
		e2e: { projects: [], matrix: [], specs: '', reason: '' },
		packaged: false,
	};
	if (!reaches) return none;
	const legs = new Set();
	const projects = new Set();
	const specs = new Set();
	let allLegs = everything;
	// A full run for a configuration change (not the nightly, not a dependency change) needs only
	// the parity reference: its specs drive all five demos.
	const referenceOnly = everything && reference;
	let allProjects = everything && !referenceOnly;
	if (referenceOnly) projects.add(PPTX_REFERENCE_PROJECT);
	let packaged = everything;
	for (const file of files) {
		if (file.startsWith('src/core/') || file.startsWith('src/ui/')) {
			// The engine or the shared elements: every package's tests, the parity reference's browser
			// run. Their own tests, the other formats' core areas and the other products' editors in
			// ooxml-ui change nothing the viewer runs (as in `viewerGroups`), also when another file
			// reaches the viewer.
			if (isTestFile(file)) continue;
			// The import graph names the packages whose tests import the file, and whether the demos
			// and browser tests (`pptx`) do.
			const keys = graphReach(reach, file);
			if (keys) {
				for (const key of keys) {
					const leg = /^pptx:(.+)$/.exec(key)?.[1]?.replace(/^react-compat$/, 'react18');
					if (leg && PPTX_DEPENDS_ON[leg])
						for (const dependent of pptxDependents(leg)) legs.add(dependent);
				}
				if (keys.has('pptx')) {
					projects.add(PPTX_REFERENCE_PROJECT);
					packaged = true;
				}
				continue;
			}
			if (
				(file.startsWith('src/core/') && !viewersOfArea(file.split('/')[2]).includes('pptx')) ||
				(UI_PRODUCT.test(file) && !file.startsWith('src/ui/src/pptx/'))
			)
				continue;
			allLegs = true;
			projects.add(PPTX_REFERENCE_PROJECT);
			packaged = true;
			continue;
		}
		let match;
		if ((match = /^viewers\/pptx\/packages\/([^/]+)\//.exec(file))) {
			const leg = match[1] === 'react-compat' ? 'react18' : match[1];
			if (!PPTX_DEPENDS_ON[leg]) continue;
			for (const dependent of pptxDependents(leg)) legs.add(dependent);
			if (isTestFile(file) || leg === 'cli' || leg === 'tools') continue;
			projects.add(PPTX_BINDINGS.includes(leg) ? leg : PPTX_REFERENCE_PROJECT);
			packaged = true;
		} else if (/^viewers\/pptx\/(docs|\.github)\//.test(file)) {
			// The docs site is built by the Pages workflow; the old repository's workflows are inert.
		} else if ((match = /^demos\/pptx\/demo-([^/]+)\//.exec(file))) {
			// Each demo is its binding's browser surface; the locale and vue/vanilla tests import demos.
			if (PPTX_BINDINGS.includes(match[1])) projects.add(match[1]);
			for (const leg of ['locales', 'vue', 'vanilla']) legs.add(leg);
			packaged = true;
		} else if (file.startsWith('demos/pptx/')) {
			// Files every demo shares.
			allProjects = true;
			for (const leg of ['locales', 'vue', 'vanilla']) legs.add(leg);
			packaged = true;
		} else if (/^e2e\/pptx\/[^/]+\.spec\.ts$/.test(file)) {
			specs.add(file.slice('e2e/pptx/'.length));
		} else if (file.startsWith('e2e/pptx/fixtures/')) {
			// The fixtures are the demos' public dir and several packages' test decks.
			allProjects = true;
			for (const leg of ['shared', 'react', 'react18', 'vue', 'angular', 'vanilla', 'svelte'])
				legs.add(leg);
		} else if (file.startsWith('e2e/pptx/') || file.startsWith('viewers/pptx/')) {
			// Support code, configs, scripts and manifests the whole viewer depends on.
			allLegs = true;
			allProjects = true;
			packaged = true;
		}
	}
	const tests = allLegs ? PPTX_LEGS : PPTX_LEGS.filter((leg) => legs.has(leg));
	let projectList = allProjects ? PPTX_BINDINGS : PPTX_BINDINGS.filter((p) => projects.has(p));
	// Each project takes its own full-suite shard count.
	let counts = Object.fromEntries(
		projectList.map((project) => [project, PPTX_E2E_SHARDS[project]]),
	);
	let specFilter = '';
	if (projectList.length === 0 && specs.size > 0) {
		// Only specs changed: run just those, in every binding, on as few shards as they need.
		projectList = PPTX_BINDINGS;
		const total = Math.min(PPTX_SPEC_SHARDS_MAX, Math.ceil(specs.size / PPTX_SPECS_PER_SHARD));
		counts = Object.fromEntries(projectList.map((project) => [project, total]));
		specFilter = [...specs].sort().join(' ');
	}
	const run = tests.length > 0 || projectList.length > 0 || packaged;
	return {
		run,
		tests,
		e2e: {
			projects: projectList,
			// One entry per (project, shard), each carrying its project's shard count.
			matrix: projectList.flatMap((project) =>
				Array.from({ length: counts[project] }, (_, i) => ({
					project,
					shard: i + 1,
					total: counts[project],
				})),
			),
			specs: specFilter,
			reason: referenceOnly
				? 'reference only: configuration change'
				: everything
					? 'all bindings: dependency change, nightly or manual run'
					: '',
		},
		packaged,
	};
}

/**
 * The accessibility gates (`e2e/a11y`): the keyboard contract, axe, accessibility tree, token
 * contrast, reflow and export checks, run against the built suite and the PowerPoint demos.
 * Measured locally at two workers (the hosted runner's count): 151 tests in 2.6 minutes, 125 of
 * them in the suite project. Hosted runners are slower; allowing three times that, two shards keep
 * a job with the PowerPoint demos near four minutes of tests, and one does for the suite alone.
 * Revisit with the first CI timings.
 */
export const A11Y_SHARDS = { withPowerPoint: 2, suiteOnly: 1 };
/**
 * What the gates run against: the suite's sources and shell, the viewers and their demos, and what
 * the gallery spec shows and opens (the manifest, the thumbnails and the sample files). A sample's
 * generator or the README changes nothing a browser sees until the files are rebuilt.
 */
const A11Y_REACH =
	/^(src\/ui\/|site\/|samples\/(manifest\.json$|thumbnails\/|docx\/|xlsx\/|pptx\/|visio\/)|viewers\/|demos\/|e2e\/a11y\/|scripts\/suite\/(build-suite|build-samples-page|bundle-suite|suite-(?:source|workers|chunks)|build-pwa|preview-site)\.mjs$|scripts\/perf\/browser-performance\.mjs$)/;

/**
 * The core areas the sample generators (`samples/generators/`) import from source. A change to
 * one of them runs the script tests, where samples.test.mjs typechecks the generators and runs
 * each one twice, so a model or writer change that breaks a generator fails with that change.
 */
const SAMPLE_GENERATOR_CORE = /^src\/core\/(docx|xlsx|pptx|visio|drawingml|chart|diagram|opc)\//;

/** Files that hold interface strings in every language or in Japanese or Korean. */
const LOCALE_STRINGS =
	/^(viewers\/pptx\/packages\/locales\/src\/|src\/(core|ui)\/.*(\/i18n\/|locale|strings|translations|-names\.|[/-](ja|ko)[/.-]))/;
/**
 * What the byte budgets measure (scripts/perf/perf-budgets.mjs): the built core and ooxml-ui, and the
 * suite site, its shell and the bundle with the PowerPoint viewer sources it compiles in. The
 * screens load in the Playwright the accessibility gates install (`e2e/a11y/package.json`).
 */
const BUDGET_REACH =
	/^(src\/(core|ui)\/|viewers\/office-suite\/|viewers\/pptx\/packages\/|site\/(?!docs\/)|e2e\/a11y\/package\.json$|scripts\/perf\/(perf-budgets\.json|(perf-budgets|perf-budget-pptx|perf-budget-routes|bundle-size)\.mjs)$|scripts\/suite\/(bundle-suite|suite-(?:source|workers|chunks)|build-suite|build-pwa|shell-css|preview-site)\.mjs$)/;

/**
 * What the Office suite's own unit tests (`test:unit` in `viewers/office-suite`) run on: its
 * sources and tests, the live-document simulation one of them shares with ooxml-ui, and the built
 * core, ooxml-ui and PowerPoint dictionaries.
 */
const SUITE_UNIT_OWN = /^(viewers\/office-suite|src\/ui\/src\/files\/__fixtures__)\//;
const SUITE_UNIT_BUILT = /^(src\/(core|ui)|viewers\/pptx\/packages\/locales)\//;
const reachesSuiteUnit = (file) =>
	SUITE_UNIT_OWN.test(file) || (SUITE_UNIT_BUILT.test(file) && !isTestFile(file));

/** The core's writers: what a save writes, which the export round trip (`export.spec.ts`) reads. */
const CORE_WRITER = /^src\/core\/.*(writ|serializ|save)/i;

/**
 * What decides whether a OneDrive save keeps both sides' edits: the mergers, the storage sessions
 * and live changes in the core, and the checks themselves. The suite's own code is in A11Y_REACH.
 */
const ONEDRIVE_REACH =
	/^(src\/core\/(embedding\/|(?:.*\/)?(?:merge|live)-)|scripts\/(suite\/suite-(onedrive-check|live-check|check-init)|test-support\/(onedrive-|custom-storage-).*)\.mjs$)/;

/**
 * Whether the gates run, with which Playwright projects, spec files (none: all of them) and on
 * how many shards. A change to the suite, the shared UI, a viewer or the gates themselves runs the
 * suite project; the five PowerPoint demo projects join when the change also reaches PowerPoint.
 * A change to a core writer alone runs the export round trip. `onedrive` adds the suite's OneDrive
 * save and live checks (scripts/suite/suite-{onedrive,live}-check.mjs, some four minutes) to the first shard, which
 * already has the built suite and Chromium.
 */
export function a11yPlan(files, { everything, pptxReached }) {
	const reached = files.filter(
		(file) =>
			A11Y_REACH.test(file) &&
			!(isTestFile(file) && /^(src\/ui|viewers)\//.test(file)) &&
			!/^viewers\/[^/]+\/(docs|\.github)\//.test(file),
	);
	const writers = files.filter((file) => CORE_WRITER.test(file) && !isTestFile(file));
	const all = everything || reached.length > 0;
	const onedrive =
		all ||
		files.some(
			(file) => ONEDRIVE_REACH.test(file) && !(file.startsWith('src/') && isTestFile(file)),
		);
	const run = all || writers.length > 0 || onedrive;
	const pptx =
		all && (everything || pptxReached || reached.some((file) => file.startsWith('e2e/a11y/')));
	const total = !run ? 0 : pptx ? A11Y_SHARDS.withPowerPoint : A11Y_SHARDS.suiteOnly;
	return {
		run,
		pptx,
		projects: pptx ? ['suite', ...PPTX_BINDINGS.map((binding) => `pptx-${binding}`)] : ['suite'],
		specs: all ? [] : ['export.spec.ts'],
		onedrive,
		matrix: Array.from({ length: total }, (_, i) => ({ shard: i + 1, total })),
	};
}

/**
 * The commit the accessibility baselines are compared with (`e2e/a11y/check-baseline.mjs`): the
 * first of `refs` that names a commit other than HEAD. A full plan has no base of its own, so the
 * caller lists fallbacks after it; an empty answer fails the check rather than skipping it.
 */
export function baselineBase(refs, commitOf) {
	const head = commitOf('HEAD');
	for (const ref of refs) {
		const commit = ref ? commitOf(ref) : '';
		if (commit && commit !== head) return commit;
	}
	return '';
}

/** The product editors in `src/ui/src/<product>/`; each belongs to one viewer only. */
const UI_PRODUCT = /^src\/ui\/src\/(docx|xlsx|visio|teams|pptx)\//;
/**
 * Adds the groups of viewer `name` that the graph's `keys` reach: its source groups when its
 * packages, demos or browser tests import the file, its MCP check when its server does. Returns
 * 'source' when the source groups were added, 'graph' when the graph answered without them, and
 * false when it has no answer.
 */
function graphGroups(name, keys, add) {
	if (!keys) return false;
	if (keys.has(`${name}:mcp`)) add('mcp');
	if (!keys.has(name)) return 'graph';
	add(...SOURCE_GROUPS);
	return 'source';
}

/** The groups a change to a viewer's (or its engine's) source reaches. */
const SOURCE_GROUPS = ['types', 'unit', 'browser', 'packages'];

/**
 * The check groups of viewer `name` (not pptx, which has its own jobs) that a change reaches, and
 * the spec files to narrow its browser tests to when only specs reached them.
 */
export function viewerGroups(name, files, { everything, reach }) {
	const groups = new Set();
	const specs = new Set();
	let wholeBrowserSuite = false;
	const add = (...list) => list.forEach((group) => groups.add(group));
	if (everything) add(...ALL_GROUPS);
	for (const file of everything ? [] : files) {
		// Visio's package build reads the shared release table.
		if (file === 'scripts/release/viewer-packages.mjs' && name === 'visio') add('packages');
		if (file.startsWith('src/core/')) {
			// The core's own tests change nothing a viewer runs.
			if (isTestFile(file)) continue;
			const graphed = graphGroups(name, graphReach(reach, file), add);
			if (graphed) {
				wholeBrowserSuite ||= graphed === 'source';
				continue;
			}
			const area = file.split('/')[2];
			if (!viewersOfArea(area).includes(name)) continue;
			add(...SOURCE_GROUPS);
			wholeBrowserSuite = true;
			if (area === 'automation') add('mcp');
			continue;
		}
		if (file.startsWith('src/ui/')) {
			if (isTestFile(file)) continue;
			const graphed = graphGroups(name, graphReach(reach, file), add);
			if (graphed) {
				wholeBrowserSuite ||= graphed === 'source';
				continue;
			}
			// A product editor belongs to its own viewer; everything else in ooxml-ui is shared.
			const product = UI_PRODUCT.exec(file)?.[1];
			if (product && product !== name) continue;
			add(...SOURCE_GROUPS);
			wholeBrowserSuite = true;
			continue;
		}
		if (viewerOfFile(file) !== name) continue;
		if (file.startsWith(`demos/${name}/`)) {
			// The demo is what the browser tests drive; the viewer's typecheck covers it.
			add('types', 'browser');
			wholeBrowserSuite = true;
		} else if (file.startsWith(`e2e/${name}/`)) {
			add('types', 'browser');
			if (/^[^/]+\.spec\.ts$/.test(file.slice(`e2e/${name}/`.length))) {
				specs.add(file.slice(`e2e/${name}/`.length));
			} else {
				wholeBrowserSuite = true;
			}
		} else {
			const rel = file.slice(`viewers/${name}/`.length);
			if (rel.startsWith('.github/')) {
				// The old repository's workflows, inert here.
			} else if (rel.startsWith('docs/')) {
				// The docs site is built by the Pages workflow; visio also unit-tests its docs config.
				add('docs');
			} else if (rel.startsWith('mcp/')) {
				add('mcp');
			} else if (rel.startsWith('scripts/')) {
				add('format', 'scripts', 'packages');
			} else if (isTestFile(rel)) {
				add('format', 'types', 'unit');
			} else if (rel.includes('/')) {
				// Package or application source.
				add('format', ...SOURCE_GROUPS);
				wholeBrowserSuite = true;
			} else {
				// The viewer's own manifests and configs: everything it checks.
				add(...ALL_GROUPS);
				wholeBrowserSuite = true;
			}
		}
	}
	const defined = new Set(Object.keys(VIEWERS[name].groups));
	return {
		groups: new Set([...groups].filter((group) => defined.has(group))),
		specs: wholeBrowserSuite ? new Set() : specs,
	};
}

/**
 * Playwright shards per viewer for a whole-suite run. At two shards (CI, November 2026, about 55
 * runs each) the jobs took 10 to 11 minutes for docx, 8 to 11 for xlsx and 10 to 14.5 for visio,
 * the longest job of any run: on a run that reaches only these viewers they were the critical
 * path, while a third shard costs about a minute of runner time. Teams takes 4.6 minutes in one.
 * A run narrowed to changed specs is one shard.
 */
export const VIEWER_BROWSER_SHARDS = { docx: 3, xlsx: 3, visio: 3, teams: 1 };

/** The commands of a viewer's browser shard `shard` of `total`, and its unsharded form. */
function browserShardCommands(viewer, specs, shard, total) {
	const before = viewer.before?.browser ?? [];
	const narrowed = specs.size > 0 && viewer.specFilter ? ` ${[...specs].sort().join(' ')}` : '';
	const flag = total > 1 ? ` --shard=${shard}/${total}` : '';
	if (viewer.browserChain) {
		// The chained runs go one to a shard from the first, each shard with what they need first.
		const { sharded, rest } = viewer.browserChain;
		const mine = rest.filter((_, i) => (i % total) + 1 === shard);
		return { before: mine.length > 0 ? before : [], test: [`${sharded}${flag}`, ...mine] };
	}
	return {
		before,
		test: [`bun run test:browser${narrowed || flag ? ' --' : ''}${narrowed}${flag}`],
	};
}

/** The browser jobs of viewer `name` for a change: one entry per Playwright shard. */
function browserEntries(name, { groups, specs }) {
	if (!groups.has('browser')) return [];
	const viewer = VIEWERS[name];
	const total = specs.size > 0 && viewer.specFilter ? 1 : (VIEWER_BROWSER_SHARDS[name] ?? 1);
	return Array.from({ length: total }, (_, i) => {
		const { before, test } = browserShardCommands(viewer, specs, i + 1, total);
		const local = browserShardCommands(viewer, specs, 1, 1);
		return {
			name,
			dir: viewer.dir,
			shard: i + 1,
			total,
			verify: [...before, ...test].join('\n'),
			// Same selection as CI, without sharding; retain every chained package check.
			local: [...local.before, ...local.test].join('\n'),
		};
	});
}

/** The commands for the groups a change reaches, in order, each once (browser has its own jobs). */
function verifyCommands(name, { groups }) {
	const viewer = VIEWERS[name];
	const commands = [];
	for (const group of GROUP_ORDER) {
		if (!groups.has(group) || group === 'browser') continue;
		for (const command of [...(viewer.before?.[group] ?? []), ...viewer.groups[group]]) {
			if (!commands.includes(command)) commands.push(command);
		}
	}
	return commands;
}

/**
 * The plan for a list of changed files. `full` runs everything (nightly, manual, or an unknown base).
 * `testFiles` is the number of test files `vitest --changed` selected, or undefined when it has not
 * been counted (the planner then reports a placeholder and the workflow counts).
 */
export function plan(changed, { full = false, testFiles, reference = false, reach } = {}) {
	const files = changed.filter(Boolean).map(asViewerPath);
	const everything = full || files.some((file) => EVERYTHING.test(file));
	const live = files.filter(
		(file) => !INERT.test(file) && !VIEWER_INERT.test(file) && !CHANGELOG.test(file),
	);
	// These shared runtime scripts are imported by viewer configs. Follow those edges just as
	// if the importing config changed; script-only checks would never execute their browser path.
	if (live.some((file) => /^scripts\/perf\/browser-performance\.(mjs|d\.mts)$/.test(file)))
		for (const viewer of ['docx', 'xlsx', 'visio', 'pptx'])
			live.push(`viewers/${viewer}/playwright.config.ts`);
	if (
		live.some((file) =>
			/^scripts\/ci\/(browser-shards\.(mjs|d\.mts)|browser-timing-reporter\.mjs|merge-browser-timings\.mjs)$/.test(
				file,
			),
		)
	)
		live.push('viewers/pptx/playwright.config.ts');
	// src/core is the library, one folder per area; src/ui is ooxml-ui, a package of its own.
	const src = live.filter((file) => file.startsWith('src/core/'));
	const ui = live.some((file) => file.startsWith('src/ui/'));
	// `docs/releases/<name>/notes/` is checked by major-notes.test.mjs, so a note runs the script
	// tests; so do the samples and the core areas their generators import, which samples.test.mjs
	// checks, and the translated strings, which japanese-korean-terms.test.mjs holds to its table.
	const scripts =
		files.some((file) => CHANGELOG.test(file) || /^docs\/releases\/[^/]+\/notes\//.test(file)) ||
		live.some((file) => /^(scripts|\.github|site|samples)\//.test(file)) ||
		live.some(
			(file) =>
				(SAMPLE_GENERATOR_CORE.test(file) || LOCALE_STRINGS.test(file)) && !isTestFile(file),
		);
	const mcp = live.some(
		(file) => file.startsWith('mcp/') || file.startsWith('src/core/automation/'),
	);
	const core = src.length > 0;
	// Shipped code, not tests: what the builds, the package checks and the UI typecheck depend on.
	const coreCode = src.some((file) => !isTestFile(file));
	const uiCode = live.some((file) => file.startsWith('src/ui/') && !isTestFile(file));

	// A viewer runs the check groups the change reaches (viewerGroups): its own files, the shared
	// UI, a core area it reads (not the core's tests), its product editor in ooxml-ui, or everything.
	const viewerKeys = ALL_VIEWERS.filter((key) => !VIEWERS[key].ownJobs);
	const reached = Object.fromEntries(
		viewerKeys.map((key) => [key, viewerGroups(key, live, { everything, reach })]),
	);
	const viewerList = viewerKeys
		.map((key) => ({ ...VIEWERS[key], verify: verifyCommands(key, reached[key]) }))
		.filter((viewer) => viewer.verify.length > 0);
	// The browser group runs in its own sharded jobs (`viewer-browser`).
	const viewerBrowser = viewerKeys.flatMap((key) => browserEntries(key, reached[key]));
	// pptx is reached by its own files, the core areas it reads and the shared (non-product) UI.
	const pptxReached =
		everything ||
		live.some((file) => {
			const shared = /^src\/(core|ui)\//.test(file);
			const keys = shared && !isTestFile(file) ? graphReach(reach, file) : undefined;
			if (keys) return [...keys].some((key) => key.split(':')[0] === 'pptx');
			return (
				viewerOfFile(file) === 'pptx' ||
				file.startsWith('src/ui/src/pptx/') ||
				(file.startsWith('src/ui/') && !UI_PRODUCT.test(file)) ||
				(file.startsWith('src/core/') && viewersOfArea(file.split('/')[2]).includes('pptx'))
			);
		});
	const pptx = pptxPlan(live, { everything, reaches: pptxReached, reference, reach });
	const a11y = a11yPlan(live, { everything, pptxReached });
	// The pptx typecheck covers the pptx area and the shared areas it compiles against.
	const pptxTypes = src.some((file) => viewersOfArea(file.split('/')[2]).includes('pptx'));
	// A test cannot change what ships, so it moves no budget.
	const budgets = everything || live.some((file) => BUDGET_REACH.test(file) && !isTestFile(file));
	const suiteUnit = everything || live.some(reachesSuiteUnit);
	const schemaValidation =
		everything ||
		coreCode ||
		live.some((file) =>
			/^scripts\/(?:ooxml-validate\/|checks\/(?:generate-schema-fixtures\.ts$|validate-(?:schemas\.mjs|vsdx\.ts)$))/.test(
				file,
			),
		);

	const testsNeeded = everything || core;
	return {
		full: everything,
		typecheck: {
			strict: everything || src.some((file) => !file.startsWith('src/core/pptx/')),
			pptx: everything || pptxTypes,
			ui: everything || ui || coreCode,
		},
		test: {
			run: testsNeeded,
			mode: everything ? 'all' : 'changed',
			shards: testsNeeded ? shardsFor(testFiles ?? MAX_SHARDS, everything) : [],
		},
		// The viewers resolve ooxml-ui to the workspace copy through its `dist`, so any viewer run needs
		// the core and the UI built. Only a change to the core or the UI also re-checks them (the
		// package smoke tests, the core/UI boundary and the UI's own tests); a viewer-only change just
		// builds them.
		ui:
			everything ||
			ui ||
			coreCode ||
			viewerList.length > 0 ||
			viewerBrowser.length > 0 ||
			pptx.run ||
			a11y.run ||
			budgets ||
			suiteUnit,
		build:
			everything ||
			coreCode ||
			ui ||
			viewerList.length > 0 ||
			viewerBrowser.length > 0 ||
			pptx.run ||
			a11y.run ||
			budgets ||
			suiteUnit,
		checks: { core: everything || coreCode || uiCode, ui: everything || ui || coreCode },
		schemaValidation,
		scripts: everything || scripts,
		// The byte budgets of the entry points and the suite's screens (perf-budgets job).
		budgets,
		// The Office suite's own unit tests (suite-unit job).
		suiteUnit,
		mcp: everything || mcp,
		viewers: viewerList.map(({ name, dir, verify }) => ({ name, dir, verify: verify.join('\n') })),
		viewerBrowser,
		// What the pptx jobs in ci.yml run (see VIEWERS.pptx and pptxPlan).
		pptx,
		// The accessibility gates' shards (a11yPlan); their PowerPoint demos come from pptx-build.
		a11y,
	};
}

const git = (...args) => execFileSync('git', args, { encoding: 'utf8' }).trim();
/** `git` with its answer, or '' when git fails (an unknown or zero commit). */
function tryGit(...args) {
	try {
		return execFileSync('git', args, {
			encoding: 'utf8',
			stdio: ['ignore', 'pipe', 'ignore'],
		}).trim();
	} catch {
		return '';
	}
}

/**
 * The files changed from `base` to `head` (the checkout by default), or undefined when the base is
 * unusable (new branch, shallow).
 */
export function changedSince(base, head = 'HEAD') {
	if (!base || ZERO_SHA.test(base)) return undefined;
	try {
		return git('diff', '--name-only', `${base}...${head}`).split('\n');
	} catch {
		try {
			return git('diff', '--name-only', base, head).split('\n');
		} catch {
			return undefined;
		}
	}
}

function countTestFiles(base) {
	const out = execFileSync('bunx', ['vitest', 'list', '--changed', base, '--filesOnly'], {
		cwd: 'src/core',
		encoding: 'utf8',
		shell: process.platform === 'win32',
	});
	return out.split('\n').filter((line) => /\.(test|spec)\.[cm]?[tj]sx?$/.test(line.trim())).length;
}

/**
 * The files a run plans for, or undefined for a full run. The nightly run is always full; a manual
 * run is full unless it asks for `--scope changed` with a base commit (a contributor checking a
 * fork branch against the upstream commit it started from). A base git cannot diff falls back to a
 * full run, never to an empty one.
 */
export function plannedFiles(event, base, scope, diff = changedSince) {
	if (event === 'schedule') return undefined;
	if (event === 'workflow_dispatch' && (scope !== 'changed' || !base)) return undefined;
	return diff(base);
}

/**
 * A baseline run (manual, scope `changed`, `--head <branch commit>`, dispatched on the base) plans
 * from the branch's changes but runs on the dispatched base commit, so a failure can be checked
 * against upstream in the same CI environment. Every job checks out the commit that triggered the
 * run, never one the planner computed: a computed checkout would run code the event did not name
 * with the default branch's cache scope (docs/project/security-lint.md). Files the branch adds are
 * left out (they do not exist on the base), and the core tests run as `vitest related` on the
 * changed sources, since `--changed` finds nothing there.
 */
export function onBasePlan(result, changed) {
	const sources = changed.filter((file) => file.startsWith('src/core/'));
	if (!result.test.run) return result;
	if (!sources.length) return { ...result, test: { ...result.test, run: false, shards: [] } };
	const related = sources.map((file) => file.slice('src/core/'.length));
	return { ...result, test: { ...result.test, mode: 'related', related } };
}

function existsAt(ref, file) {
	try {
		execFileSync('git', ['cat-file', '-e', `${ref}:${file}`], { stdio: 'ignore' });
		return true;
	} catch {
		return false;
	}
}

/**
 * Resolves the branch commit a baseline run plans from. It must descend from the dispatched
 * commit, which is the base the branch started from. Only its file list is read: none of its code
 * is checked out or run.
 */
function baselineHead(revision) {
	const commit = tryGit(
		'rev-parse',
		'--verify',
		'--quiet',
		'--end-of-options',
		`${revision}^{commit}`,
	);
	if (!commit) throw new Error('The requested head does not resolve to a commit.');
	try {
		execFileSync('git', ['merge-base', '--is-ancestor', 'HEAD', commit], { stdio: 'ignore' });
	} catch {
		throw new Error('The dispatched commit must be an ancestor of the requested head.');
	}
	return commit;
}

async function main() {
	const args = process.argv.slice(2);
	const value = (flag) => (args.includes(flag) ? args[args.indexOf(flag) + 1] : undefined);
	const event = value('--event') ?? 'push';
	let base = value('--base');
	const requested = base;
	const scope = value('--scope');
	const requestedHead = value('--head') ?? '';
	const onBase = requestedHead !== '';
	if (onBase && (event !== 'workflow_dispatch' || scope !== 'changed'))
		throw new Error('A run on the base needs a manual run with scope "changed" and a head commit.');
	// The base of a baseline run is the dispatched commit itself, which the jobs check out.
	const head = onBase ? baselineHead(requestedHead) : 'HEAD';
	if (onBase) base = tryGit('rev-parse', 'HEAD');
	// A push plans from the newest green ancestor (see ci-base.mjs) when the workflow asks for it.
	let baseSource = '';
	if (event === 'push' && value('--green-base') === 'true')
		({ base, source: baseSource } = await pushBase({ before: base }));
	let changed = plannedFiles(event, base, scope, (from) => changedSince(from, head));
	if (onBase && changed === undefined) throw new Error(`Cannot diff ${base} against ${head}.`);
	if (onBase) changed = changed.filter((file) => file && existsAt(base, file));
	// bun.lock and src/core/package.json are classified by what changed in them (ci-manifests.mjs).
	let deps = true;
	if (changed !== undefined && !onBase)
		({ files: changed, deps } = refineManifests(changed, gitReader(base)));
	const full = changed === undefined;
	// A configuration change on a push or pull request needs one Playwright project, not five.
	const reference = !full && !deps && (event === 'push' || event === 'pull_request');
	// Which viewers a shared source change reaches, from the import graph of this checkout.
	const reach = full ? undefined : repositoryGraph();
	let result = plan(changed ?? [], { full, reference, reach });
	if (!result.full && result.test.run) {
		// On the base, `--changed <head>` counts the tests the branch's changes reach.
		const count = countTestFiles(onBase ? head : base);
		result = { ...result, test: { ...result.test, shards: shardsFor(count, false), files: count } };
	}
	if (onBase && !result.full) result = onBasePlan(result, changed);
	result.base = full ? '' : base;
	result.baseSource = baseSource;
	// A full plan still compares the accessibility baselines: with the base the event named, else
	// where the branch left main, else the previous commit.
	if (result.a11y.run) {
		const commitOf = (ref) => tryGit('rev-parse', '--verify', '--quiet', `${ref}^{commit}`);
		const left = tryGit('merge-base', 'HEAD', 'origin/main');
		result.a11y.base = baselineBase([result.base, requested, left, 'HEAD^'], commitOf);
	}
	if (onBase) result.head = head;
	console.log(JSON.stringify(result, null, 2));
	if (process.env.GITHUB_OUTPUT)
		appendFileSync(process.env.GITHUB_OUTPUT, `plan=${JSON.stringify(result)}\n`);
}

if (process.argv[1] && fileURLToPath(import.meta.url) === resolve(process.argv[1]))
	main().catch((error) => {
		console.error(error);
		process.exitCode = 1;
	});
