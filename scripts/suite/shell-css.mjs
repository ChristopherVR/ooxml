import { readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { createHash } from 'node:crypto';
import { transform } from 'lightningcss';

// Keep each screen's imports in cascade order, with no nested requests at runtime.
const SHEETS = ['styles.css', 'themes.css', 'start.css', 'workspace.css'];
/** The docs hub and the not-found page link the palette on its own, so it stays in the build. */
const SHARED = new Set(['themes.css']);
const IMPORT = /^@import url\('\.\/([\w-]+\.css)'\);$/gm;
const LINK = /[ \t]*<link rel="stylesheet" href="([\w-]+\.css)" \/>\n/g;

/** `name` with its `@import`s replaced, in place, by the sheets they name (cascade order kept). */
async function inline(dir, name, used) {
	if (used.has(name)) throw new Error(`${name} is imported twice`);
	used.add(name);
	const css = await readFile(join(dir, name), 'utf8');
	const parts = [];
	let last = 0;
	for (const match of css.matchAll(IMPORT)) {
		parts.push(css.slice(last, match.index), await inline(dir, match[1], used));
		last = match.index + match[0].length;
	}
	parts.push(css.slice(last));
	return parts.join('');
}

async function bundle(out, prefix, sheets, used) {
	const css = [];
	for (const sheet of sheets) css.push(await inline(out, sheet, used));
	// Minified only: no targets, so every rule keeps the syntax it was written in.
	const { code } = transform({
		filename: prefix + '.css',
		code: Buffer.from(css.join('\n')),
		minify: true,
	});
	const text = code.toString();
	const name = `${prefix}-${createHash('sha256').update(text).digest('hex').slice(0, 12)}.css`;
	await writeFile(join(out, name), text);
	return name;
}

/** The root activates the second link when the workspace opens. Both links get integrity
 * attributes and offline caching from build-pwa, including the one inside the template. */
export async function bundleShellCss(out) {
	const page = join(out, 'index.html');
	const html = await readFile(page, 'utf8');
	const links = [...html.matchAll(LINK)].map((match) => match[1]).filter((h) => SHEETS.includes(h));
	if (links.join() !== SHEETS.join()) throw new Error(`index.html must link ${SHEETS.join(', ')}`);
	const used = new Set();
	const shell = await bundle(out, 'shell', SHEETS.slice(0, -1), used);
	const panels = await bundle(out, 'panels', ['workspace.css'], used);
	for (const file of await readdir(out))
		if (/^(shell|panels)-[0-9a-f]{12}\.css$/u.test(file) && file !== shell && file !== panels)
			await rm(join(out, file));
	await writeFile(
		page,
		html.replace(LINK, (match, href) => {
			if (href === 'workspace.css')
				return `\t\t<template id="workspace-styles"><link rel="stylesheet" href="${panels}" /></template>\n`;
			if (href === SHEETS[0]) return match.replace(href, shell);
			return SHEETS.includes(href) ? '' : match;
		}),
	);
	for (const file of used) if (!SHARED.has(file)) await rm(join(out, file));
	return [shell, panels];
}
