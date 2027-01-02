import { readFileSync, readdirSync } from 'node:fs';
import { sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import { BaseSequencer } from 'vitest/node';
import { durationSequencer } from '../../scripts/ci/test-sequencer.mjs';
import { testWorkers } from '../../scripts/ci/test-workers.mjs';

// Development resolves the core package from the repository root source, so UI tests never need
// a build of the core. Published consumers get the real dependency.
const coreSource = fileURLToPath(new URL('../core', import.meta.url)).replaceAll(sep, '/');
const uiSource = fileURLToPath(new URL('./src', import.meta.url)).replaceAll(sep, '/');

// Test files share a worker (`isolate: false`): evaluating the module graph once per file was most
// of the suite's time. That only works while every file in a worker agrees on two things, so the
// files are grouped by content, and a new test is placed without touching this file:
//
// - The DOM. A module cached by one file extends that file's `HTMLElement`, so a file pinned to
//   `// @vitest-environment jsdom` must not share a worker with the happy-dom default (or the
//   other way round): each environment is its own project, with its own workers and module cache.
// - The module registry. A file that mocks a module, resets the registry, depends on module state
//   (the marker comment `@vitest-fresh-modules`, such as a lazily loaded library) or asserts the
//   absence of browser globals (SSR), keeps a worker of its own in the `*-isolated` projects. A
//   reset in a shared worker hands every later file fresh modules while `customElements` keeps
//   the classes built from the old ones (a registered icon then never reached the button).
const MOCKS = /\bvi\.(?:mock|doMock|resetModules)\s*[<(]|@vitest-fresh-modules/;
const ENVIRONMENT = /@vitest-environment\s+([\w-]+)/;

const testFiles = readdirSync(fileURLToPath(new URL('./src', import.meta.url)), {
	recursive: true,
})
	.map((file) => `src/${String(file).split(sep).join('/')}`)
	.filter((file) => file.endsWith('.test.ts'));

type Area = 'ui' | 'pptx';
const DEFAULT_ENVIRONMENT: Record<Area, string> = { ui: 'happy-dom', pptx: 'node' };
const groups = new Map<string, string[]>();
const alone: Record<Area, string[]> = { ui: [], pptx: [] };
for (const file of testFiles) {
	const area: Area = file.startsWith('src/pptx/') ? 'pptx' : 'ui';
	const source = readFileSync(new URL(`./${file}`, import.meta.url), 'utf8');
	if (file.endsWith('ssr.test.ts') || MOCKS.test(source)) {
		alone[area].push(file);
		continue;
	}
	const environment = ENVIRONMENT.exec(source)?.[1] ?? DEFAULT_ENVIRONMENT[area];
	const key = `${area}:${environment}`;
	groups.set(key, [...(groups.get(key) ?? []), file]);
}

// Component styles are `.css?raw` text; return the real CSS so tests can read it.
const css = { include: [/\.css\?raw$/] };

/** The names by which core's source imports its own modules that are loaded once per page. */
const CORE_INTERNALS = [
	{ find: /^#xpath-runtime$/, replacement: `${coreSource}/xml/xpath-runtime.ts` },
	{
		find: /^#list-number-formats$/,
		replacement: `${coreSource}/docx/numbering-word-formats.ts`,
	},
	{ find: /^#live-runtime$/, replacement: `${coreSource}/embedding/live-runtime.ts` },
	{ find: /^#carried-drawings$/, replacement: `${coreSource}/docx/carried-drawings.ts` },
	{ find: /^#moved-drawings$/, replacement: `${coreSource}/docx/moved-drawings.ts` },
	{ find: /^#section-binding$/, replacement: `${coreSource}/docx/section-binding.ts` },
	{
		find: /^#inkml-runtime$/,
		replacement: `${coreSource}/drawingml/inkml/runtime.ts`,
	},
	{
		find: /^#embedded-workbook-chart$/,
		replacement: `${coreSource}/xlsx/ui/dialogs/embedded-chart-entry.ts`,
	},
];

const AREAS = {
	// happy-dom is the default DOM (about twice as fast to set up); the files that need jsdom
	// behaviour (shadow-root focus, global confirm, and similar) say so with
	// // @vitest-environment jsdom.
	ui: {
		resolve: {
			alias: [
				// PowerPoint modules import core files by deep path, which the element conformance suite
				// loads from this area too.
				{ find: /^ooxml-core\/pptx\/(.+)$/, replacement: `${coreSource}/pptx/$1` },
				{ find: /^ooxml-core\/xml$/, replacement: `${coreSource}/xml/public.ts` },
				...CORE_INTERNALS,
				// The VBA entry is a file, not an area folder.
				{ find: /^ooxml-core\/opc\/vba$/, replacement: `${coreSource}/opc/vba.ts` },
				{
					find: /^ooxml-core\/opc\/compress-pictures$/,
					replacement: `${coreSource}/opc/compress-pictures.ts`,
				},
				{
					find: /^ooxml-core\/i18n\/japanese-korean$/,
					replacement: `${coreSource}/i18n/japanese-korean.ts`,
				},
				{ find: /^ooxml-core\/(.+)$/, replacement: `${coreSource}/$1/index.ts` },
				// The package imports its own subpaths by name; resolve them to source, not to dist.
				{ find: /^ooxml-ui\/pptx\/dom$/, replacement: `${uiSource}/pptx/dom/index.ts` },
				{
					find: /^ooxml-ui\/chart-format-locales$/,
					replacement: `${uiSource}/chart/format-pane-locales/index.ts`,
				},
				// Node resolves solid-js to its server build, where effects never run; the bindings
				// tests mount Solid components in a DOM, so they need the browser build.
				{
					find: /^solid-js\/web$/,
					replacement: fileURLToPath(
						new URL('./node_modules/solid-js/web/dist/web.js', import.meta.url),
					),
				},
				{
					find: /^solid-js$/,
					replacement: fileURLToPath(
						new URL('./node_modules/solid-js/dist/solid.js', import.meta.url),
					),
				},
			],
		},
		test: {
			globals: true,
			// Editor-mounting tests build a full ProseMirror view; under a parallel run they can take 5s+.
			// A <visio-viewer> mount re-renders every panel through jsdom's selector engine and costs
			// 4-9s per test even alone, so a loaded CI runner passed 20s (fixture tests then timed out).
			testTimeout: 60_000,
			css,
			setupFiles: [
				'./vitest.setup.ts',
				'./vitest.locales.setup.ts',
				'./vitest.dom-hygiene.setup.ts',
				'./vitest.pointer-capture.setup.ts',
			],
			// Vitest does not always run the setup files again for each file of a shared worker.
			runner: './vitest.runner.ts',
		},
	},
	pptx: {
		resolve: {
			alias: [
				...CORE_INTERNALS,
				{ find: /^ooxml-core\/(.+)$/, replacement: `${coreSource}/$1` },
				// The viewer's locale dictionaries import the chart format pane strings by package name;
				// resolve them to source so the tests never depend on a build of this package.
				{
					find: /^ooxml-ui\/chart-format-locales$/,
					replacement: `${uiSource}/chart/format-pane-locales/index.ts`,
				},
			],
		},
		test: {
			css,
			globals: true,
			testTimeout: 30_000,
			hookTimeout: 30_000,
			// The pptx DOM files share workers too, so each starts from the DOM an isolated worker
			// would give it (a `#stage` one file left in the body was counted by the next).
			setupFiles: ['./vitest.dom-hygiene.setup.ts', './vitest.pointer-capture.setup.ts'],
			runner: './vitest.runner.ts',
		},
	},
} as const;

function project(
	area: Area,
	name: string,
	include: string[],
	options: { environment?: string; isolate: boolean },
) {
	const base = AREAS[area];
	return {
		resolve: base.resolve,
		test: {
			...base.test,
			name,
			include,
			isolate: options.isolate,
			// Excel's chart engine registered as the published core bundles register it; a file that
			// mocks a module (`-isolated`) must import the modules it mocks first, so it goes without.
			...(area === 'ui' && !options.isolate
				? { setupFiles: [...base.test.setupFiles, './vitest.xlsx-engines.setup.ts'] }
				: {}),
			...(options.environment ? { environment: options.environment } : {}),
			// Importing a whole registration entry in a fresh worker is the slow part of the SSR files:
			// 15-35 s alone, and past 60 s while `verify` runs the other suites in parallel.
			// `closed-editors.test.ts` forces garbage collection to prove that closed editors are freed.
			...(options.isolate ? { testTimeout: 180_000, execArgv: ['--expose-gc'] } : {}),
		},
	};
}

const projects = [...groups].map(([key, include]) => {
	const [area, environment] = key.split(':') as [Area, string];
	const name = environment === DEFAULT_ENVIRONMENT[area] ? area : `${area}-${environment}`;
	return project(area, name, include, { environment, isolate: false });
});
for (const area of ['ui', 'pptx'] as const) {
	if (alone[area].length > 0) {
		projects.push(
			project(area, `${area}-isolated`, alone[area], {
				environment: DEFAULT_ENVIRONMENT[area],
				isolate: true,
			}),
		);
	}
}

// All projects share one worker pool, so \`vitest run\` schedules the DOM tests and the pptx tests
// together. \`--project ui*\` or \`--project pptx*\` runs one family.
export default {
	test: {
		maxWorkers: testWorkers(),
		sequence: {
			sequencer: durationSequencer(
				BaseSequencer,
				new URL('./vitest.timings.json', import.meta.url),
			),
		},
		projects,
	},
};
