import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';

import { parseChangelog } from './build-changelog-page.mjs';
import { TEMPLATE, writeReleasePages } from './build-release-notes.mjs';
import { HEADER } from './viewer-changelogs.mjs';
import {
	RELEASE_NOTES_LINK,
	buildLatestPost,
	collectLatest,
	isoDate,
	latestPostMarkdown,
	parseFragment,
	readFragments,
} from './latest-post.mjs';

test('every changelog and the git-cliff header open with the release-notes link', () => {
	const head = `# Changelog\n\n${RELEASE_NOTES_LINK}\n`;
	const files = execFileSync('git', ['ls-files', '*CHANGELOG.md'], { encoding: 'utf8' })
		.split('\n')
		.filter(Boolean);
	assert.ok(files.length > 10);
	for (const file of files)
		assert.ok(readFileSync(file, 'utf8').startsWith(head), `${file} opens with the link`);
	assert.ok(readFileSync('cliff.toml', 'utf8').includes(`header = """\n${head}`));
	assert.ok(HEADER.startsWith(head), 'the viewer rollups open with it too');
});

test('every highlight in the repository has valid front matter', () => {
	assert.doesNotThrow(() => readFragments('.'));
	assert.doesNotThrow(() => buildLatestPost('.'));
});

const CORE = `# Changelog

## [2.10.0](https://example.com/tag/ooxml-core@2.10.0) - 2026-12-04

### Features

- **email:** Import messages ([a1eec87](https://example.com/commit/a1eec87))

### Bug Fixes

- **docx:** Honor widow control ([b331a25](https://example.com/commit/b331a25))
- **xlsx:** Join cell borders ([de8c3a0](https://example.com/commit/de8c3a0))

### Testing

- **docx:** Cover widows ([c1c1c1c](https://example.com/commit/c1c1c1c))

## [2.9.1](https://example.com/tag/ooxml-core@2.9.1) - 2026-12-01

### Bug Fixes

- **pptx:** Old fix ([d2d2d2d](https://example.com/commit/d2d2d2d))
`;
const WORD = `# Changelog

## 2026-12-04

_Releases: docx-react-viewer@2.3.1_

### Bug Fixes

- **ui:** Expose load limits ([943fdc2](https://example.com/commit/943fdc2))
`;
const core = { id: 'core', area: 'core', label: 'ooxml-core', package: 'ooxml-core' };
const word = { id: 'word', area: 'word', label: 'Word' };

test('isoDate reads a post date and passes an ISO date through', () => {
	assert.equal(isoDate('December 3, 2026'), '2026-12-03');
	assert.equal(isoDate('2026-12-04'), '2026-12-04');
	assert.equal(isoDate('soon'), '');
});

test('parseFragment reads the front matter and refuses an unknown product', () => {
	const note = parseFragment('---\ntitle: Email\nproduct: suite\ndate: 2026-12-04\n---\nBody.\n');
	assert.deepEqual(note, {
		title: 'Email',
		chapter: 'across-the-suite',
		date: '2026-12-04',
		body: 'Body.',
	});
	assert.throws(() => parseFragment('---\ntitle: X\nproduct: paint\ndate: 2026-12-04\n---\n'));
	assert.throws(() => parseFragment('No front matter'));
});

test('collectLatest keeps what is newer than the newest post and sorts bullets by product', () => {
	const parsed = [parseChangelog(CORE, core), parseChangelog(WORD, word)];
	const note = { title: 'Email', chapter: 'across-the-suite', date: '2026-12-04', body: 'B.' };
	const old = { title: 'Old', chapter: 'word', date: '2026-12-02', body: 'O.' };
	const latest = collectLatest(parsed, [old, note], '2026-12-03');
	assert.equal(latest.from, '2026-12-04');
	assert.deepEqual(latest.chapters.get('across-the-suite').notes, [note]);
	assert.deepEqual(latest.chapters.get('word').notes, []);
	const wordFixes = latest.chapters.get('word').kinds.get('Bug Fixes');
	assert.equal(wordFixes.length, 2, 'the docx scope and the Word viewer both land in Word');
	assert.equal(latest.chapters.get('excel').kinds.get('Bug Fixes').length, 1);
	assert.ok(!latest.chapters.get('powerpoint').kinds.size, 'the older release is left out');
	assert.ok(latest.areas.get('core').items.has('Testing'), 'the complete list keeps every kind');
	assert.ok(!latest.chapters.get('word').kinds.has('Testing'), 'chapters skip internal kinds');
});

test('collectLatest falls back to the newest release day when nothing is newer than the post', () => {
	const latest = collectLatest([parseChangelog(CORE, core)], [], '2026-12-05');
	assert.equal(latest.from, '2026-12-04');
	assert.equal(latest.date, '2026-12-04');
});

test('latestPostMarkdown writes product chapters, the complete lists and a matching index', () => {
	const parsed = [parseChangelog(CORE, core), parseChangelog(WORD, word)];
	const note = { title: 'Email', chapter: 'across-the-suite', date: '2026-12-04', body: 'B.' };
	const { markdown, showcase, date } = latestPostMarkdown(
		collectLatest(parsed, [note], '2026-12-03'),
		{ sincePost: { name: '2.9', title: 'OOXML 2.9' } },
	);
	assert.equal(date, '2026-12-04');
	assert.match(markdown, /^# What's new in OOXML\n\n\*\*Published:\*\* December 4, 2026\n/);
	assert.match(
		markdown,
		/since \[OOXML 2\.9\]\(https:\/\/christophervr\.github\.io\/ooxml\/releases\/2\.9\/\)/,
	);
	assert.match(markdown, /## Across the suite\n\n### Email\n\nB\./);
	assert.match(markdown, /<a id="changes-core"><\/a>\n<details>/);
	assert.deepEqual(
		showcase.sections.map((s) => s.id),
		['word', 'excel', 'across-the-suite', 'every-change-by-package', 'earlier-releases'],
	);
});

test('VBA highlights lead the latest post and keep their screenshot', () => {
	const note = parseFragment(
		'---\ntitle: Run VBA\nproduct: vba\ndate: 2026-12-04\n---\n![VBA editor](latest/assets/vba-editor.webp)\n',
	);
	const latest = collectLatest([parseChangelog(CORE, core)], [note], '2026-12-03');
	const { markdown, showcase } = latestPostMarkdown(latest);
	assert.equal(showcase.sections[0].id, 'vba-support');
	assert.match(markdown, /## VBA support\n\n### Run VBA\n\n!\[VBA editor\]/);
});

test('the latest post is built with its pictures and pinned first among the highlights', () => {
	const root = mkdtempSync(join(tmpdir(), 'latest-post-'));
	const out = mkdtempSync(join(tmpdir(), 'latest-out-'));
	try {
		mkdirSync(join(root, 'src/core'), { recursive: true });
		mkdirSync(join(root, 'docs/releases/latest/highlights'), { recursive: true });
		mkdirSync(join(root, 'docs/releases/latest/assets'), { recursive: true });
		mkdirSync(join(root, 'site/releases'), { recursive: true });
		writeFileSync(join(root, 'src/core/CHANGELOG.md'), CORE);
		writeFileSync(join(root, TEMPLATE), readFileSync(TEMPLATE, 'utf8'));
		// A one-pixel GIF.
		writeFileSync(
			join(root, 'docs/releases/latest/assets/email.gif'),
			Buffer.from('R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7', 'base64'),
		);
		writeFileSync(
			join(root, 'docs/releases/latest/highlights/email.md'),
			'---\ntitle: Import email\nproduct: suite\ndate: 2026-12-04\n---\nOpen messages.\n\n![A message](../assets/email.gif)\n\n_The message as a document._\n',
		);
		assert.match(readFragments(root)[0].body, /\]\(latest\/assets\/email\.gif\)/);
		assert.match(buildLatestPost(root).markdown, /### Import email/);
		writeReleasePages(out, { root });
		const page = readFileSync(join(out, 'releases/latest/index.html'), 'utf8');
		assert.match(page, /Import email/);
		assert.match(page, /assets\/email\.gif/);
		readFileSync(join(out, 'releases/latest/assets/email.gif'));
		const hub = readFileSync(join(out, 'releases/index.html'), 'utf8');
		assert.match(
			hub,
			/Release highlights<\/h2><ul><li class="changelog-latest"><a href="\.\/latest\/">/,
		);
	} finally {
		rmSync(root, { recursive: true, force: true });
		rmSync(out, { recursive: true, force: true });
	}
});
