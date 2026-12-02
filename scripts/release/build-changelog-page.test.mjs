import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import {
	combineChangelogs,
	parseChangelog,
	renderCombinedChangelogPage,
} from './build-changelog-page.mjs';
import { tile } from './build-release-notes.mjs';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

test('parseChangelog parses package and viewer changelog formats', () => {
	const coreMd = `# Changelog

## [2.8.1](https://example.com/tag/ooxml-core@2.8.1) - 2026-12-01

### Bug Fixes

- **docx:** Fix EMF preview ([1111111](https://example.com/commit/1111111))
`;
	const viewerMd = `# Changelog

## 2026-12-01

_Releases: pptx-react-viewer@5.5.1, pptx-vanilla-viewer@4.5.1_

### Bug Fixes

- **pptx:** Fix PDF links ([2222222](https://example.com/commit/2222222))

## 2026-11-27

<!-- release-notes: 2.5 -->

_Releases: pptx-react-viewer@5.0.0_
`;
	const coreEntries = parseChangelog(coreMd, { area: 'core', package: 'ooxml-core' });
	assert.equal(coreEntries.length, 1);
	assert.equal(coreEntries[0].date, '2026-12-01');
	assert.equal(coreEntries[0].version, '2.8.1');
	assert.deepEqual(coreEntries[0].packages, ['ooxml-core@2.8.1']);
	assert.equal(coreEntries[0].sections.get('Bug Fixes')?.length, 1);

	const viewerEntries = parseChangelog(viewerMd, { area: 'powerpoint', label: 'PowerPoint' });
	assert.equal(viewerEntries.length, 2);
	assert.deepEqual(viewerEntries[0].packages, [
		'pptx-react-viewer@5.5.1',
		'pptx-vanilla-viewer@4.5.1',
	]);
	assert.equal(viewerEntries[1].releasePost, '2.5');
});

test('combineChangelogs merges dates newest-first, deduplicates commits and renders HTML', () => {
	const ui = parseChangelog(
		`## [2.8.1](https://example.com/u) - 2026-12-01
### Bug Fixes
- **ui:** Shared fix ([aaaaaaa](https://example.com/commit/aaaaaaa))`,
		{ area: 'ui-mcp', package: 'ooxml-ui' },
	);
	const mcp = parseChangelog(
		`## [2.0.2](https://example.com/m) - 2026-12-01
### Bug Fixes
- **ui:** Shared fix ([aaaaaaa](https://example.com/commit/aaaaaaa))`,
		{ area: 'ui-mcp', package: 'ooxml-mcp' },
	);
	const days = combineChangelogs([ui, mcp]);
	assert.equal(days.length, 1);
	assert.equal(days[0].orderedAreas[0].sections.get('Bug Fixes').length, 1);

	const template = readFileSync(join(ROOT, 'site/releases/template.html'), 'utf8');
	const html = renderCombinedChangelogPage(days, template, {
		tile,
		posts: [{ name: '2.5', title: 'Introducing OOXML 2.5', date: 'November 27, 2026' }],
		latestVersions: ['ooxml-core@2.8.1'],
	});
	assert.match(html, /href="\.\.\/themes\.css"/);
	assert.match(html, /href="\.\/releases\.css"/);
	assert.match(html, /href="\.\/2\.5\/"/);
	assert.match(html, /data-changelog-filter="all"/);
	assert.match(html, /ooxml-core@2\.8\.1/);
	assert.match(html, /Shared fix/);
});
