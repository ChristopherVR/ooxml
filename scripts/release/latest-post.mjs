/**
 * latest-post.mjs: the generated "What's new" post at `releases/latest/`, which always covers the
 * newest changes across every OOXML package. The releases hub pins it as its first highlight.
 *
 * It is written from two sources, so it needs no hand work to stay current:
 *
 * - the package changelogs (`CHANGELOG_SOURCES`): every entry dated after the newest crafted post
 *   (`docs/releases/<name>.md`), or the newest release day when nothing is newer;
 * - the release-note fragments in `docs/releases/latest/highlights/*.md`, written with a feature or fix
 *   (see "Release highlights" in AGENTS.md). A fragment is Markdown with a small front matter:
 *
 *     ---
 *     title: Import email messages
 *     product: word            (word, excel, powerpoint, visio, teams, vba or suite)
 *     date: 2026-12-04
 *     ---
 *     A paragraph or two in the post's voice, then optionally a picture alone in a paragraph
 *     (`![What it shows](../assets/email-import.webp)`, beside `docs/releases/latest/assets/`)
 *     with `_A caption._` on the next line, and a closing `Learn more` link.
 *
 *   Fragments dated on or before the newest crafted post are left out: that post covers them.
 *
 * The result is ordinary post Markdown on the letter edition, rendered by build-release-notes.mjs.
 */
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';

import { AREA_LABELS, CHANGELOG_SOURCES, parseChangelog } from './build-changelog-page.mjs';

export const LATEST = 'latest';
export const LATEST_TITLE = "What's new in OOXML";
export const HIGHLIGHTS_DIR = 'docs/releases/latest/highlights';
const SITE = 'https://christophervr.github.io/ooxml';

/**
 * The link every changelog (cliff.toml's header, the viewer rollups) and every GitHub release body
 * opens with. Keep cliff.toml's header and the committed changelogs in step with it: git-cliff's
 * `--prepend` only strips a header identical to its own (latest-post.test.mjs checks them).
 */
export const RELEASE_NOTES_LINK = [
	`> **Release notes:** read [what's new across every OOXML package](${SITE}/releases/latest/),`,
	`> with pictures, or [every release post](${SITE}/releases/).`,
	'',
].join('\n');

/** Post chapters, in order: id, label, the edition's product and the changelog areas they take. */
const CHAPTERS = [
	{ id: 'vba-support', label: 'VBA support', product: 'office' },
	{ id: 'word', label: 'Word', product: 'word' },
	{ id: 'excel', label: 'Excel', product: 'excel' },
	{ id: 'powerpoint', label: 'PowerPoint', product: 'powerpoint' },
	{ id: 'visio', label: 'Visio', product: 'visio' },
	{ id: 'openteams', label: 'OpenTeams', product: 'teams' },
	{ id: 'across-the-suite', label: 'Suite', product: 'office', heading: 'Across the suite' },
];
const FRAGMENT_PRODUCT = { teams: 'openteams', suite: 'across-the-suite', vba: 'vba-support' };
/** Scopes of the core, UI and MCP changelogs that belong to one product's chapter. */
const SCOPE_CHAPTER = {
	docx: 'word',
	xlsx: 'excel',
	pptx: 'powerpoint',
	visio: 'visio',
	teams: 'openteams',
	vba: 'vba-support',
};
/** The changelog sections a chapter shows, with their headings there. */
const KINDS = [
	['Breaking Changes', 'Breaking changes'],
	['Features', 'New'],
	['Security', 'Security'],
	['Performance', 'Faster'],
	['Bug Fixes', 'Fixed'],
];
/** At most this many bullets of a kind per chapter (breaking changes and security fixes are never
 * cut); the complete lists at the end of the post hold the rest. */
const MAX_ITEMS = 8;
const UNCUT = new Set(['Breaking Changes', 'Security']);

const SCOPE = /^\*\*([\w./-]+):\*\*\s*/;
const COMMIT_HASH = /\/commit\/([0-9a-f]{7,40})\)/;

/** `December 3, 2026` (or an ISO date) as `2026-12-03`, or '' when it is not a date. */
export function isoDate(text) {
	if (/^\d{4}-\d{2}-\d{2}$/.test(text)) return text;
	const parsed = new Date(`${text} 12:00 UTC`);
	return Number.isNaN(parsed.getTime()) ? '' : parsed.toISOString().slice(0, 10);
}

/** `2026-12-03` as `December 3, 2026`. */
export function longDate(iso) {
	return new Date(`${iso}T12:00:00Z`).toLocaleDateString('en-US', {
		year: 'numeric',
		month: 'long',
		day: 'numeric',
		timeZone: 'UTC',
	});
}

/** One fragment: its front matter fields and its Markdown body. */
export function parseFragment(text) {
	const match = /^---\r?\n([\s\S]*?)\r?\n---\r?\n?([\s\S]*)$/.exec(text);
	if (!match) throw new Error('A release-note fragment starts with a --- front matter block');
	const fields = {};
	for (const line of match[1].split(/\r?\n/)) {
		const field = /^(\w+):\s*(.*?)\s*$/.exec(line);
		if (field) fields[field[1]] = field[2];
	}
	const chapter = FRAGMENT_PRODUCT[fields.product] ?? fields.product;
	if (!fields.title) throw new Error('A release-note fragment needs a title');
	if (!CHAPTERS.some((c) => c.id === chapter))
		throw new Error(`Unknown release-note product "${fields.product}"`);
	if (!isoDate(fields.date ?? '')) throw new Error(`"${fields.date}" is not a YYYY-MM-DD date`);
	return { title: fields.title, chapter, date: isoDate(fields.date), body: match[2].trim() };
}

/** Relative links of a fragment made relative to `docs/releases`, where the post is read from. */
function rebase(body, from, postsDir) {
	return body.replace(/(\]\()([^)\s]+)(\))/g, (all, open, url, close) =>
		/^(?:[a-z][\w+.-]*:|#|\/)/i.test(url)
			? all
			: `${open}${relative(postsDir, resolve(from, url)).split('\\').join('/')}${close}`,
	);
}

/** Every fragment in the notes folder, oldest first. */
export function readFragments(root) {
	const dir = join(root, HIGHLIGHTS_DIR);
	if (!existsSync(dir)) return [];
	return readdirSync(dir)
		.filter((file) => file.endsWith('.md') && file !== 'README.md')
		.sort()
		.map((file) => {
			try {
				const fragment = parseFragment(readFileSync(join(dir, file), 'utf8'));
				return { ...fragment, body: rebase(fragment.body, dir, dirname(dirname(dir))) };
			} catch (error) {
				throw new Error(`${HIGHLIGHTS_DIR}/${file}: ${error.message}`, { cause: error });
			}
		})
		.sort((a, b) => a.date.localeCompare(b.date));
}

/** The chapter one changelog bullet belongs to. */
function chapterOf(area, item) {
	if (['word', 'excel', 'powerpoint', 'visio', 'openteams'].includes(area)) return area;
	return SCOPE_CHAPTER[SCOPE.exec(item)?.[1]] ?? 'across-the-suite';
}

/**
 * The material of the latest post: the changelog entries and fragments newer than `since` (the
 * newest crafted post's ISO date), or the newest release day's entries when there are none.
 */
export function collectLatest(parsedLists, fragments, since = '') {
	const entries = parsedLists.flat();
	const newer = entries.filter((entry) => entry.date > since);
	const newest = entries.reduce((max, entry) => (entry.date > max ? entry.date : max), '');
	const window = newer.length ? newer : entries.filter((entry) => entry.date === newest);
	const notes = fragments.filter((fragment) => fragment.date > since);
	const chapters = new Map(CHAPTERS.map((c) => [c.id, { ...c, notes: [], kinds: new Map() }]));
	const areas = new Map();
	const packages = new Set();
	const seen = new Set();
	for (const entry of window) {
		for (const pkg of entry.packages) packages.add(pkg);
		const area = areas.get(entry.area) ?? { packages: new Set(), items: new Map() };
		areas.set(entry.area, area);
		for (const pkg of entry.packages) area.packages.add(pkg);
		for (const [section, items] of entry.sections) {
			for (const item of items) {
				const key = `${section}:${COMMIT_HASH.exec(item)?.[1] ?? item}`;
				if (!area.items.has(section)) area.items.set(section, []);
				if (!area.items.get(section).includes(item)) area.items.get(section).push(item);
				if (seen.has(key) || !KINDS.some(([kind]) => kind === section)) continue;
				seen.add(key);
				const kinds = chapters.get(chapterOf(entry.area, item)).kinds;
				if (!kinds.has(section)) kinds.set(section, []);
				kinds.get(section).push(item);
			}
		}
	}
	for (const note of notes) chapters.get(note.chapter).notes.push(note);
	const dates = window.map((entry) => entry.date).sort();
	const date = [dates.at(-1) ?? '', ...notes.map((note) => note.date)].sort().at(-1);
	return { since, from: dates[0] ?? '', date, chapters, areas, packages: [...packages] };
}

const bullets = (items) => items.map((item) => `- ${item}`).join('\n');

/** The post's Markdown and its showcase configuration (letter edition, dark first). */
export function latestPostMarkdown(latest, { sincePost } = {}) {
	const { from, date, chapters, areas, packages } = latest;
	const lines = [`# ${LATEST_TITLE}`, ''];
	lines.push(date ? `**Published:** ${longDate(date)}` : '**Published:** not yet', '');
	const span = sincePost
		? `everything released since [${sincePost.title}](${SITE}/releases/${sincePost.name}/)`
		: from && from !== date
			? `everything released from ${longDate(from)} to ${longDate(date)}`
			: from
				? `everything released on ${longDate(from)}`
				: 'nothing has been released yet';
	lines.push(
		`The latest changes across every OOXML package: ${span}. This page is rebuilt from the package changelogs on every release, with the notes written alongside each change, so it is always current.`,
		'',
	);
	const sections = [];
	for (const chapter of chapters.values()) {
		const kinds = KINDS.filter(([kind]) => chapter.kinds.get(kind)?.length);
		if (!chapter.notes.length && !kinds.length) continue;
		sections.push({ id: chapter.id, label: chapter.label, product: chapter.product });
		lines.push(`## ${chapter.heading ?? chapter.label}`, '');
		for (const note of chapter.notes) lines.push(`### ${note.title}`, '', note.body, '');
		for (const [kind, heading] of kinds) {
			const items = chapter.kinds.get(kind);
			const shown = UNCUT.has(kind) ? items : items.slice(0, MAX_ITEMS);
			lines.push(`### ${heading}`, '', bullets(shown), '');
			if (shown.length < items.length)
				lines.push(
					`[${items.length - shown.length} more](#every-change-by-package) are in the complete list by package.`,
					'',
				);
		}
	}
	if (areas.size) {
		sections.push({ id: 'every-change-by-package', label: 'Every change' });
		lines.push('## Every change by package', '');
		for (const [area, group] of [...areas].sort(
			([a], [b]) => Object.keys(AREA_LABELS).indexOf(a) - Object.keys(AREA_LABELS).indexOf(b),
		)) {
			const items = [...group.items].flatMap(([section, list]) =>
				list.map((item) => `**${section}:** ${item}`),
			);
			if (!items.length) continue;
			const pkgs = [...group.packages].map((pkg) => `\`${pkg}\``).join(', ');
			lines.push(`<a id="changes-${area}"></a>`, '<details>');
			lines.push(
				`<summary><strong>${AREA_LABELS[area] ?? area}</strong>${pkgs ? ` Â· ${pkgs}` : ''}</summary>`,
				'',
				bullets(items),
				'',
				'</details>',
				'',
			);
		}
	}
	sections.push({ id: 'earlier-releases', label: 'Earlier releases' });
	lines.push(
		'## Earlier releases',
		'',
		`Every release post and the dated history of each package are on the [release notes hub](${SITE}/releases/).`,
		'',
	);
	if (packages.length)
		lines.push(`Packages in this update: ${packages.map((p) => `\`${p}\``).join(', ')}.`, '');
	return {
		markdown: `${lines.join('\n').trimEnd()}\n`,
		showcase: { edition: 'letter', appearance: 'dark', sections },
		date,
	};
}

/** Read the changelogs and fragments in `root` and build the latest post after `posts`. */
export function buildLatestPost(root, posts = []) {
	const parsed = CHANGELOG_SOURCES.filter((source) => existsSync(join(root, source.path))).map(
		(source) => parseChangelog(readFileSync(join(root, source.path), 'utf8'), source),
	);
	const newestPost = posts
		.map((post) => ({ ...post, iso: isoDate(post.date) }))
		.filter((post) => post.iso)
		.sort((a, b) => b.iso.localeCompare(a.iso))[0];
	const since = newestPost?.iso ?? '';
	const latest = collectLatest(parsed, readFragments(root), since);
	const sincePost = latest.from > since && newestPost ? newestPost : undefined;
	return latestPostMarkdown(latest, { sincePost });
}
