/**
 * build-changelog-page.mjs: parse and combine every package's `CHANGELOG.md` into the generic
 * `releases/index.html` page, styled with the same template and tokens as the crafted release
 * posts (`releases/2.5/`, `releases/2.0/`).
 */
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { escapeHtml, renderInline } from './release-markdown.mjs';

/** Package changelogs combined into the release notes hub, in display order. */
export const CHANGELOG_SOURCES = [
	{
		id: 'core',
		area: 'core',
		label: 'ooxml-core',
		package: 'ooxml-core',
		path: 'src/core/CHANGELOG.md',
	},
	{ id: 'ui', area: 'ui-mcp', label: 'ooxml-ui', package: 'ooxml-ui', path: 'src/ui/CHANGELOG.md' },
	{ id: 'mcp', area: 'ui-mcp', label: 'ooxml-mcp', package: 'ooxml-mcp', path: 'mcp/CHANGELOG.md' },
	{ id: 'word', area: 'word', label: 'Word', path: 'viewers/docx/CHANGELOG.md' },
	{ id: 'excel', area: 'excel', label: 'Excel', path: 'viewers/xlsx/CHANGELOG.md' },
	{ id: 'powerpoint', area: 'powerpoint', label: 'PowerPoint', path: 'viewers/pptx/CHANGELOG.md' },
	{ id: 'visio', area: 'visio', label: 'Visio', path: 'viewers/visio/CHANGELOG.md' },
	{ id: 'openteams', area: 'openteams', label: 'OpenTeams', path: 'viewers/teams/CHANGELOG.md' },
];

const AREA_LABELS = {
	core: 'Core library',
	'ui-mcp': 'Shared UI & MCP',
	word: 'Word',
	excel: 'Excel',
	powerpoint: 'PowerPoint',
	visio: 'Visio',
	openteams: 'OpenTeams',
};

const SECTION_ORDER = [
	'Breaking Changes',
	'Features',
	'Performance',
	'Security',
	'Bug Fixes',
	'Documentation',
	'Refactoring',
	'Testing',
	'Dependencies',
	'Chores',
];

const PKG_HEADING = /^##\s+(?:\[([^\]]+)\]\(([^)]+)\)|([^\s]+))\s+-\s+(\d{4}-\d{2}-\d{2})\s*$/;
const DATE_HEADING = /^##\s+(\d{4}-\d{2}-\d{2})\s*$/;
const RELEASES_LINE = /^_Releases:\s*(.+)_\s*$/;
const POST_MARKER = /^<!--\s*release-notes:\s*([\w.-]+)\s*-->$/;
const SUB_HEADING = /^###\s+(.+?)\s*$/;
const BULLET = /^-\s+(.+)$/;
const COMMIT_HASH = /\/commit\/([0-9a-f]{7,40})\)/;

/**
 * Parse one `CHANGELOG.md` into dated entries. Supports both package changelogs
 * (`## [2.8.1](url) - 2026-12-01`) and viewer rollups (`## 2026-12-01` + `_Releases: ..._`).
 */
export function parseChangelog(source, meta = {}) {
	const entries = [];
	let current = null;
	let section = null;
	for (const rawLine of source.split(/\r?\n/)) {
		const line = rawLine.trim();
		const pkg = PKG_HEADING.exec(line);
		const dated = !pkg && DATE_HEADING.exec(line);
		if (pkg || dated) {
			const date = pkg ? pkg[4] : dated[1];
			const version = pkg ? (pkg[1] ?? pkg[3]) : undefined;
			current = {
				date,
				area: meta.area ?? 'core',
				label: meta.label ?? meta.package ?? 'Package',
				packages: version && meta.package ? [`${meta.package}@${version}`] : [],
				version,
				versionUrl: pkg?.[2],
				releasePost: null,
				sections: new Map(),
			};
			entries.push(current);
			section = null;
			continue;
		}
		if (!current) continue;
		const post = POST_MARKER.exec(line);
		if (post) {
			current.releasePost = post[1];
			continue;
		}
		const rel = RELEASES_LINE.exec(line);
		if (rel) {
			for (const item of rel[1]
				.split(',')
				.map((s) => s.trim())
				.filter(Boolean))
				if (!current.packages.includes(item)) current.packages.push(item);
			continue;
		}
		const sub = SUB_HEADING.exec(line);
		if (sub) {
			const name = sub[1];
			// "Packages" and "Released together" are cross-links already shown in the header.
			section = name === 'Packages' || name === 'Released together' ? null : name;
			continue;
		}
		const bullet = BULLET.exec(line);
		if (bullet && section) {
			let list = current.sections.get(section);
			if (!list) {
				list = [];
				current.sections.set(section, list);
			}
			list.push(bullet[1]);
		}
	}
	return entries;
}

/** Combine parsed changelog entries from every source into date groups, newest first. */
export function combineChangelogs(parsedLists, { limit = 30 } = {}) {
	const byDate = new Map();
	for (const entries of parsedLists) {
		for (const entry of entries) {
			let day = byDate.get(entry.date);
			if (!day) {
				day = { date: entry.date, packages: [], posts: new Set(), areas: new Map() };
				byDate.set(entry.date, day);
			}
			if (entry.releasePost) day.posts.add(entry.releasePost);
			for (const pkg of entry.packages) if (!day.packages.includes(pkg)) day.packages.push(pkg);

			let group = day.areas.get(entry.area);
			if (!group) {
				group = { area: entry.area, packages: [], sections: new Map(), seen: new Set() };
				day.areas.set(entry.area, group);
			}
			for (const pkg of entry.packages) if (!group.packages.includes(pkg)) group.packages.push(pkg);

			for (const [secName, items] of entry.sections) {
				let list = group.sections.get(secName);
				for (const item of items) {
					const key = `${secName}:${COMMIT_HASH.exec(item)?.[1] ?? item}`;
					if (group.seen.has(key)) continue;
					group.seen.add(key);
					if (!list) {
						list = [];
						group.sections.set(secName, list);
					}
					list.push(item);
				}
			}
		}
	}

	const areaOrder = Object.keys(AREA_LABELS);
	const dates = [...byDate.values()].sort((a, b) => b.date.localeCompare(a.date)).slice(0, limit);

	for (const day of dates) {
		day.orderedAreas = areaOrder
			.map((id) => day.areas.get(id))
			.filter((g) => g && g.sections.size > 0);
	}
	return dates.filter((day) => day.orderedAreas.length > 0 || day.posts.size > 0);
}

function formatDate(iso) {
	const parsed = new Date(`${iso}T12:00:00Z`);
	if (Number.isNaN(parsed.getTime())) return iso;
	return parsed.toLocaleDateString('en-US', {
		year: 'numeric',
		month: 'long',
		day: 'numeric',
		timeZone: 'UTC',
	});
}

function sortSections(sectionsMap) {
	return [...sectionsMap.entries()].sort(([a], [b]) => {
		const ia = SECTION_ORDER.indexOf(a);
		const ib = SECTION_ORDER.indexOf(b);
		return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib) || a.localeCompare(b);
	});
}

/** Adjust relative asset/page URLs in `template.html` from `releases/<name>/` to `releases/`. */
function adaptRootTemplate(template) {
	return template.replace(
		/(src|href)="\.\.\/(\.\.\/)?/g,
		(_, attr, two) => `${attr}="${two ? '../' : './'}`,
	);
}

/**
 * Render the combined `releases/index.html` page using `site/releases/template.html`.
 */
export function renderCombinedChangelogPage(
	days,
	template,
	{ tile, posts = [], latestVersions = [] } = {},
) {
	const ctx = { link: (url) => url };
	const latestDate = days[0]?.date ?? '';
	const versionSummary = latestVersions.length
		? `<span><strong>Latest:</strong> ${latestVersions.map((v) => `<code>${escapeHtml(v)}</code>`).join(' · ')}</span>`
		: '';
	const dateSummary = latestDate
		? `<span><strong>Updated:</strong> <time datetime="${escapeHtml(latestDate)}">${escapeHtml(formatDate(latestDate))}</time></span>`
		: '';

	const postCards = posts.length
		? `<section class="post-section" aria-labelledby="release-highlights"><h2 id="release-highlights">Release highlights</h2><ul class="pillars">${posts
				.map(
					(p) =>
						`<li><strong><a href="./${escapeHtml(p.name)}/">${escapeHtml(p.title)}</a></strong>${p.date ? ` — ${escapeHtml(p.date)}` : ''}${p.summary ? `<br />${escapeHtml(p.summary)}` : ''}</li>`,
				)
				.join('')}</ul></section>`
		: '';

	const filterBar = `<div class="changelog-filters" role="group" aria-label="Filter by package area"><button type="button" data-changelog-filter="all" aria-pressed="true">All packages</button>${Object.entries(
		AREA_LABELS,
	)
		.map(
			([id, label]) =>
				`<button type="button" data-changelog-filter="${escapeHtml(id)}" aria-pressed="false">${tile(id)}<span>${escapeHtml(label)}</span></button>`,
		)
		.join('')}</div>`;

	const tocItems = [
		...(posts.length ? [{ id: 'release-highlights', label: 'Release highlights' }] : []),
		...days.map((day) => ({ id: `release-${day.date}`, label: formatDate(day.date) })),
	];

	const sections = days
		.map((day, index) => {
			const id = `release-${day.date}`;
			const postLinks = [...day.posts]
				.sort((a, b) => b.localeCompare(a, undefined, { numeric: true }))
				.map(
					(name) =>
						`<a class="changelog-post-link" href="./${escapeHtml(name)}/">Read the ${escapeHtml(name)} release post →</a>`,
				)
				.join('');
			const pkgChips = day.packages.length
				? `<p class="changelog-packages">${day.packages.map((p) => `<code>${escapeHtml(p)}</code>`).join(' ')}</p>`
				: '';
			const areasHtml = day.orderedAreas
				.map((group) => {
					const itemsCount = [...group.sections.values()].reduce((n, l) => n + l.length, 0);
					const countLabel = itemsCount === 1 ? '1 change' : `${itemsCount} changes`;
					const openAttr = index === 0 ? ' open' : '';
					const inner = sortSections(group.sections)
						.map(
							([secName, items]) =>
								`<h3>${escapeHtml(secName)}</h3><ul>${items.map((item) => `<li>${renderInline(item, ctx)}</li>`).join('')}</ul>`,
						)
						.join('');
					return `<details class="changes" data-area="${escapeHtml(group.area)}"${openAttr}><summary>${tile(group.area)}<span class="changes-name">${escapeHtml(AREA_LABELS[group.area] ?? group.area)}</span><span class="changes-count">${countLabel}</span><span class="changes-chevron" aria-hidden="true"></span></summary><div class="changes-body">${inner}</div></details>`;
				})
				.join('\n');
			return `<section class="post-section changelog-day" data-changelog-day aria-labelledby="${escapeHtml(id)}"><h2 id="${escapeHtml(id)}"><time datetime="${escapeHtml(day.date)}">${escapeHtml(formatDate(day.date))}</time></h2>${postLinks}${pkgChips}${areasHtml}</section>`;
		})
		.join('\n');

	const lede = `<div class="post-lede"><p>Combined release notes across <code>ooxml-core</code>, <code>ooxml-ui</code>, <code>ooxml-mcp</code>, and the Word, Excel, PowerPoint, Visio and OpenTeams viewers — generated directly from every package's <code>CHANGELOG.md</code>.</p>${filterBar}</div>`;
	const body = `${lede}\n${postCards}\n${sections}`;
	const tocHtml = tocItems
		.map((item) => `<li><a href="#${escapeHtml(item.id)}">${escapeHtml(item.label)}</a></li>`)
		.join('');

	const fill = {
		title: 'Release notes',
		titleHtml: latestVersions[0]
			? `Release notes <span class="post-version">${escapeHtml(latestVersions[0].split('@').at(-1))}</span>`
			: 'Release notes',
		description:
			'Combined release notes and changelogs across ooxml-core, ooxml-ui, ooxml-mcp, Word, Excel, PowerPoint, Visio and OpenTeams.',
		meta: `${versionSummary}${dateSummary}`,
		eventClass: '',
		appearance: 'system',
		appearanceTitle: 'Dark mode: follows your device until you choose',
		edition: '',
		editionAssets: '',
		heroIntro: '',
		releaseIndex: '',
		hero: '',
		toc: tocHtml,
		body,
	};
	return adaptRootTemplate(template)
		.replace(/\s*\{\{(edition|editionAssets)\}\}/g, (match, key) => fill[key])
		.replace(/\{\{(\w+)\}\}/g, (match, key) => (key in fill ? fill[key] : match));
}

/** Read all package changelogs in `root`, combine them, and write `releases/index.html`. */
export function writeCombinedChangelogPage(out, { root, template, tile, posts = [] }) {
	const parsed = [];
	const latestVersions = [];
	for (const source of CHANGELOG_SOURCES) {
		const full = join(root, source.path);
		if (!existsSync(full)) continue;
		const entries = parseChangelog(readFileSync(full, 'utf8'), source);
		parsed.push(entries);
		if (source.package && entries[0]?.version)
			latestVersions.push(`${source.package}@${entries[0].version}`);
	}
	const days = combineChangelogs(parsed);
	const html = renderCombinedChangelogPage(days, template, { tile, posts, latestVersions });
	writeFileSync(join(out, 'releases', 'index.html'), html);
	return days.length;
}
