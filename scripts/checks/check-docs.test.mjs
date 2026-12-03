import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { after, test } from 'node:test';
import {
	anchorsOf,
	checkCodePaths,
	checkLinks,
	checkSidebars,
	checkTerms,
	checkTranslations,
	globToRegExp,
	lastCommitTimes,
	renderReport,
	runChecks,
} from './check-docs.mjs';

const dirs = [];
function fixture(files) {
	const root = mkdtempSync(join(tmpdir(), 'check-docs-'));
	dirs.push(root);
	for (const [path, text] of Object.entries(files)) {
		mkdirSync(dirname(join(root, path)), { recursive: true });
		writeFileSync(join(root, path), text);
	}
	return root;
}
after(() => {
	for (const d of dirs) rmSync(d, { recursive: true, force: true });
});

test('relative links and images must resolve; code spans and fences are ignored', () => {
	const root = fixture({ 'docs/a.md': '# A\n', 'docs/img/x.png': '' });
	const text = [
		'[ok](a.md) ![ok](img/x.png) [dead](missing.md) [web](https://example.com/x.md)',
		'`[not](a-link.md)`',
		'```',
		'[fenced](nope.md)',
		'```',
	].join('\n');
	const { errors } = checkLinks(root, 'docs/b.md', text, new Map());
	assert.deepEqual(
		errors.map((e) => e.message),
		['Dead link `missing.md`'],
	);
});

test('VitePress absolute links resolve against the docs root, with public and index pages', () => {
	const root = fixture({
		'docs/pptx/guide/index.md': '# G\n',
		'docs/pptx/guide/foo.md': '# Foo\n',
		'docs/pptx/public/logo.svg': '',
	});
	const text = '[a](/guide/) [b](/guide/foo) [c](/guide/foo.html) [d](/logo.svg) [e](/guide/gone)';
	const { errors } = checkLinks(root, 'docs/pptx/x.md', text, new Map());
	assert.deepEqual(
		errors.map((e) => e.message),
		['Dead link `/guide/gone`'],
	);
});

test('generated routes are not reported', () => {
	const root = fixture({ 'docs/pptx/x.md': '' });
	const text = '[demo](/demo-react/)';
	assert.equal(checkLinks(root, 'docs/pptx/x.md', text, new Map()).errors.length, 1);
	const generated = [/^\/demo(?:-[a-z]+)?\//];
	assert.equal(checkLinks(root, 'docs/pptx/x.md', text, new Map(), generated).errors.length, 0);
});

test('anchors follow GitHub and VitePress slugs and are warnings', () => {
	const root = fixture({
		'a.md': '# Big Title\n## Calls over NAT (TURN)\n## Über uns\n## Dup\n## Dup\n',
	});
	const set = anchorsOf('# Big Title\n## Calls over NAT (TURN)\n## Über uns\n## Dup\n## Dup\n');
	for (const id of ['big-title', 'calls-over-nat-turn', 'über-uns', 'uber-uns', 'dup', 'dup-1']) {
		assert.ok(set.has(id), id);
	}
	const { errors, warnings } = checkLinks(
		root,
		'b.md',
		'[ok](a.md#big-title) [bad](a.md#nope)',
		new Map(),
	);
	assert.equal(errors.length, 0);
	assert.equal(warnings.length, 1);
	assert.equal(warnings[0].check, 'anchor');
});

test('a layout home page also owns the ids of its theme components', () => {
	const root = fixture({
		'docs/xlsx/index.md': '---\nlayout: LandingHome\n---\n',
		'docs/xlsx/.vitepress/theme/Live.vue':
			'<template><section id="live-demo"></section></template>',
		'docs/xlsx/demos.md': 'x',
	});
	const { warnings } = checkLinks(
		root,
		'docs/xlsx/demos.md',
		'[ok](/#live-demo) [bad](/#nope)',
		new Map(),
	);
	assert.equal(warnings.length, 1);
	assert.match(warnings[0].message, /nope/);
});

test('inline-code repository paths must exist; globs, placeholders and build output pass', () => {
	const root = fixture({
		'src/core/xml/index.ts': '',
		'scripts/a.mjs': '',
		'viewers/p/packages/core/src/x.ts': '',
	});
	const text = [
		'`src/core/xml/index.ts` `src/core/*/index.ts` `scripts/<name>.mjs` `src/core/{xml,gone}/index.ts`',
		'`src/core/missing.ts` `scripts/gone.mjs:12` `src/core/dist/x.js`',
		'`not/a/known/dir.ts` `npm run src/foo bar`',
		'```',
		'src/core/fenced-missing.ts',
		'```',
	].join('\n');
	const found = checkCodePaths(root, 'README.md', text).map((e) => e.message);
	assert.deepEqual(found, [
		'Path `src/core/{xml,gone}/index.ts` does not exist',
		'Path `src/core/missing.ts` does not exist',
		'Path `scripts/gone.mjs` does not exist',
	]);
	// A user's own project file in a doc folder is not a repository path.
	assert.equal(checkCodePaths(root, 'docs/a.md', '`src/main.ts`').length, 0);
	// A viewer doc resolves packages/ against the viewer.
	const v = checkCodePaths(
		root,
		'viewers/p/README.md',
		'`packages/core/src/x.ts` `packages/gone/x.ts`',
	);
	assert.equal(v.length, 1);
	// Files that record history are skipped.
	assert.equal(
		checkCodePaths(root, 'PROVENANCE.md', '`src/gone.ts/x`', { files: ['PROVENANCE.md'] }).length,
		0,
	);
});

test('stale terms come from rules, honour allow-lists and the intended marker', () => {
	const rules = [
		{
			id: 'scope',
			pattern: '@old/core',
			message: 'old',
			allow: ['AGENTS.md', 'docs/*/**'],
		},
		{ id: 'dash', pattern: '\\u2014', message: 'dash' },
	];
	const dash = String.fromCharCode(0x2014);
	assert.equal(checkTerms('docs/a.md', 'use @old/core', rules).length, 1);
	assert.equal(checkTerms('AGENTS.md', 'use @old/core', rules).length, 0);
	assert.equal(checkTerms('docs/xlsx/deep/a.md', 'use @old/core', rules).length, 0);
	assert.equal(checkTerms('a.md', `a ${dash} b`, rules)[0].line, 1);
	assert.equal(checkTerms('a.md', `a ${dash} b em-dash: intended`, rules).length, 0);
	assert.deepEqual(globToRegExp('a/**/b.md').test('a/x/y/b.md'), true);
});

test('sidebar links must exist; English pages in no sidebar are warnings', () => {
	const root = fixture({
		'docs/pptx/index.md': '',
		'docs/pptx/guide/index.md': '',
		'docs/pptx/guide/in.md': '',
		'docs/pptx/guide/orphan.md': '',
		'docs/pptx/zh/guide/orphan.md': '',
		'docs/pptx/.vitepress/config.ts': [
			"nav: [{ text: 'G', link: '/guide/' }, { text: 'Ext', link: 'https://example.com' }]",
			"sidebar: [{ text: 'In', link: '/guide/in' }, { text: 'Gone', link: '/guide/gone' }]",
		].join('\n'),
	});
	const files = [
		'docs/pptx/index.md',
		'docs/pptx/guide/index.md',
		'docs/pptx/guide/in.md',
		'docs/pptx/guide/orphan.md',
		'docs/pptx/zh/guide/orphan.md',
		'docs/pptx/.vitepress/config.ts',
	];
	const { errors, warnings } = checkSidebars(root, 'docs/pptx', files);
	assert.deepEqual(
		errors.map((e) => e.message),
		['Dead sidebar/nav link `/guide/gone`'],
	);
	assert.deepEqual(
		warnings.map((w) => w.file),
		['docs/pptx/guide/orphan.md'],
	);
});

test('pages a site excludes from its build are not orphans', () => {
	const root = fixture({
		'docs/pptx/index.md': '',
		'docs/pptx/research/note.md': '',
		'docs/pptx/guide/orphan.md': '',
		'docs/pptx/.vitepress/config.ts': "srcExclude: ['**/node_modules/**', 'research/**'],",
	});
	const files = [
		'docs/pptx/index.md',
		'docs/pptx/research/note.md',
		'docs/pptx/guide/orphan.md',
		'docs/pptx/.vitepress/config.ts',
	];
	const { warnings } = checkSidebars(root, 'docs/pptx', files);
	assert.deepEqual(
		warnings.map((w) => w.file),
		['docs/pptx/guide/orphan.md'],
	);
});

test('translation lag counts missing and older locale pages, not the dev notes', () => {
	const files = [
		'docs/pptx/a.md',
		'docs/pptx/b.md',
		'docs/pptx/c.md',
		'docs/pptx/dev/notes.md',
		'docs/pptx/zh/a.md',
		'docs/pptx/zh/b.md',
	];
	const times = new Map([
		['docs/pptx/a.md', 200],
		['docs/pptx/zh/a.md', 100],
		['docs/pptx/b.md', 100],
		['docs/pptx/zh/b.md', 200],
	]);
	const [zh] = checkTranslations('.', 'docs/pptx', files, times);
	assert.equal(zh.locale, 'zh');
	assert.equal(zh.total, 3);
	assert.deepEqual(zh.missing, ['c.md']);
	assert.deepEqual(zh.stale, ['a.md']);
});

test('runChecks combines the checks and the report separates errors from warnings', () => {
	const root = fixture({
		'README.md': '[dead](gone.md) `src/gone.ts` and @old/core\n',
		'CHANGELOG.md': '[dead](gone.md)\n',
	});
	const config = { rules: [{ id: 'scope', pattern: '@old/core', message: 'old' }] };
	const result = runChecks({ root, files: ['README.md', 'CHANGELOG.md'], config });
	assert.deepEqual(result.errors.map((e) => e.check).sort(), ['link', 'path', 'term:scope']);
	const report = renderReport(result);
	assert.match(report, /3 error\(s\), 0 warning\(s\)/);
	assert.match(report, /### Dead links \(1\)/);
});

test('a locale coverage scope hides missing pages outside it, and lag still counts', () => {
	const files = ['docs/pptx/guide/a.md', 'docs/pptx/api/b.md', 'docs/pptx/fr/guide/a.md'];
	const times = new Map([
		['docs/pptx/guide/a.md', 200],
		['docs/pptx/fr/guide/a.md', 100],
	]);
	const [fr] = checkTranslations('.', 'docs/pptx', files, times, { fr: ['guide/**'] });
	assert.equal(fr.total, 1);
	assert.deepEqual(fr.missing, []);
	assert.deepEqual(fr.stale, ['guide/a.md']);
	const [all] = checkTranslations('.', 'docs/pptx', files, times);
	assert.deepEqual(all.missing, ['api/b.md']);
});

test('missing translations are informational; an older translation is a warning', () => {
	const cfg = "sidebar: [{ link: '/a' }, { link: '/b' }]";
	const root = fixture({
		'docs/pptx/a.md': '',
		'docs/pptx/b.md': '',
		'docs/pptx/zh/a.md': '',
		'docs/pptx/.vitepress/config.ts': cfg,
	});
	const files = [
		'docs/pptx/.vitepress/config.ts',
		'docs/pptx/a.md',
		'docs/pptx/b.md',
		'docs/pptx/zh/a.md',
	];
	const base = { root, files, config: { rules: [] } };
	const missingOnly = runChecks({ ...base, times: new Map() });
	assert.equal(missingOnly.errors.length + missingOnly.warnings.length, 0);
	assert.equal(missingOnly.translations[0].missing.length, 1);
	assert.match(renderReport(missingOnly), /0 error\(s\), 0 warning\(s\)/);
	const lag = runChecks({
		...base,
		times: new Map([
			['docs/pptx/a.md', 2],
			['docs/pptx/zh/a.md', 1],
		]),
	});
	assert.equal(lag.warnings.length, 1);
	assert.ok(lag.warnings.some((w) => w.check === 'lag' && w.file === 'docs/pptx/zh/a.md'));
});

test('commits on the lag ignore list do not count for the files they name', () => {
	const root = fixture({ 'a.md': 'one\n', 'b.md': 'one\n' });
	const git = (args, date) =>
		execFileSync('git', args, {
			cwd: root,
			encoding: 'utf8',
			env: { ...process.env, GIT_AUTHOR_DATE: date, GIT_COMMITTER_DATE: date },
		});
	const commit = (date) => {
		git(['add', '-A'], date);
		git(['-c', 'user.name=t', '-c', 'user.email=t@t', 'commit', '-q', '-m', date], date);
	};
	git(['init', '-q']);
	commit('2026-01-01T00:00:00Z');
	writeFileSync(join(root, 'a.md'), 'two\n');
	writeFileSync(join(root, 'b.md'), 'two\n');
	commit('2026-02-01T00:00:00Z');
	const second = git(['rev-parse', 'HEAD']).trim();
	const times = lastCommitTimes(root, [{ commit: second, files: ['a.md'] }]);
	assert.equal(times.get('a.md'), Date.parse('2026-01-01T00:00:00Z') / 1000);
	assert.equal(times.get('b.md'), Date.parse('2026-02-01T00:00:00Z') / 1000);
});
