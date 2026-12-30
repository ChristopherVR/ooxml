import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { bundleShellCss } from './shell-css.mjs';

const page = `<head>
		<link rel="icon" href="favicon.svg" type="image/svg+xml" />
		<link rel="stylesheet" href="styles.css" />
		<link rel="stylesheet" href="themes.css" />
		<link rel="stylesheet" href="start.css" />
		<link rel="stylesheet" href="workspace.css" />
		<script type="module" src="suite.js"></script>
	</head>`;

function build(files) {
	const out = mkdtempSync(join(tmpdir(), 'ooxml-shell-css-'));
	for (const [name, text] of Object.entries(files)) writeFileSync(join(out, name), text);
	return out;
}

test('the start page defers the workspace without losing any styles', async () => {
	const site = new URL('../../site/', import.meta.url);
	const files = readdirSync(site).filter((name) => name === 'index.html' || name.endsWith('.css'));
	const out = build(
		Object.fromEntries(files.map((name) => [name, readFileSync(new URL(name, site))])),
	);
	try {
		const [shell, panels] = await bundleShellCss(out);
		const html = readFileSync(join(out, 'index.html'), 'utf8');
		assert.ok(
			html.includes(
				`<template id="workspace-styles"><link rel="stylesheet" href="${panels}" /></template>`,
			),
		);
		const first = readFileSync(join(out, shell), 'utf8');
		const rest = readFileSync(join(out, panels), 'utf8');
		assert.match(first, /\.start-screen/u);
		assert.doesNotMatch(first, /\.chat-history|\.file-filters/u);
		assert.match(rest, /\.chat-history/u);
		assert.match(rest, /\.file-filters/u);
		assert.deepEqual(
			readdirSync(out).filter((file) => /^workspace-.*\.css$/u.test(file)),
			[],
		);
	} finally {
		rmSync(out, { recursive: true, force: true });
	}
});

test('both hashed stylesheets preserve cascade order and inline their imports', async () => {
	const out = build({
		'index.html': page,
		'styles.css': '.a { color: red }\n',
		'themes.css': ':root { color: blue }\n',
		'start.css': '.start { color: red }\n',
		'workspace.css':
			"/* split */\n@import url('./one.css');\n@import url('./two.css');\n.w { margin: 0 }\n",
		'one.css': "@import url('./nested.css');\n.one { margin: 1px }\n",
		'nested.css': '.nested { margin: 2px }\n',
		'two.css': '.two { margin: 3px }\n',
		// A sheet an earlier build left behind.
		'shell-0123456789ab.css': '.old{}',
		'panels-0123456789ab.css': '.old{}',
	});
	try {
		const [name, panels] = await bundleShellCss(out);
		assert.match(name, /^shell-[0-9a-f]{12}\.css$/);
		assert.match(panels, /^panels-[0-9a-f]{12}\.css$/);
		const html = readFileSync(join(out, 'index.html'), 'utf8');
		assert.deepEqual(
			[...html.matchAll(/rel="stylesheet" href="([^"]+)"/g)].map((m) => m[1]),
			[name, panels],
		);
		assert.ok(html.includes('href="favicon.svg"'));
		const css = readFileSync(join(out, name), 'utf8') + readFileSync(join(out, panels), 'utf8');
		assert.doesNotMatch(css, /@import/);
		// Minified: no comments, no line breaks.
		assert.doesNotMatch(css, /\/\*|\n/);
		assert.equal(existsSync(join(out, 'shell-0123456789ab.css')), false, 'the stale sheet goes');
		assert.equal(existsSync(join(out, 'panels-0123456789ab.css')), false);
		const order = ['.a{', ':root{', '.start{', '.nested{', '.one{', '.two{', '.w{'];
		const at = order.map((rule) => css.indexOf(rule));
		assert.ok(
			at.every((i, n) => i >= 0 && (n === 0 || i > at[n - 1])),
			css,
		);
		// The absorbed sheets leave the build; the palette stays for the docs and 404 pages.
		for (const gone of [
			'styles.css',
			'start.css',
			'workspace.css',
			'one.css',
			'nested.css',
			'two.css',
		])
			assert.equal(existsSync(join(out, gone)), false, gone);
		assert.ok(existsSync(join(out, 'themes.css')));
	} finally {
		rmSync(out, { recursive: true, force: true });
	}
});

test('the name changes with the content, so a deploy reaches every cache', async () => {
	const names = [];
	for (const rule of ['.a{color:red}', '.a{color:blue}']) {
		const out = build({
			'index.html': page,
			'styles.css': rule,
			'themes.css': '',
			'start.css': '',
			'workspace.css': '',
		});
		try {
			names.push(await bundleShellCss(out));
		} finally {
			rmSync(out, { recursive: true, force: true });
		}
	}
	assert.notEqual(names[0][0], names[1][0]);
	assert.equal(names[0][1], names[1][1]);
});

test('a page that no longer links the shell sheets fails the build', async () => {
	const out = build({
		'index.html': '<head></head>',
		'styles.css': '',
		'themes.css': '',
		'workspace.css': '',
	});
	try {
		await assert.rejects(bundleShellCss(out), /must link/);
	} finally {
		rmSync(out, { recursive: true, force: true });
	}
});
