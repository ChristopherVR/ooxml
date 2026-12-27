/**
 * Finds the places where a binding mounts something on the page itself, outside its viewer root.
 *
 * An overlay on `document.body` has no viewer around it, so it must name the viewer's display
 * language (`data-office-language`), or its Japanese, Korean and Chinese text takes the fonts of
 * the page's language. Each binding's tests run this over its sources, so a new overlay on the page
 * has to be marked too before it is added to the binding's list.
 */
import { readFileSync } from 'node:fs';
import { relative } from 'node:path';

import { sourceFiles } from './scope-marker-tags.mjs';

const BODY = String.raw`(?:[\w.]*\bdoc|[\w.]*\bdocument|[\w.]*\bownerDocument)\.body`;
const MOUNTS = [
	// `doc.body.append(el)`, `document.body.appendChild(el)`
	new RegExp(
		String.raw`${BODY}\.(?:append|appendChild|prepend|insertBefore)\((?:\.\.\.)?(\w+)`,
		'gu',
	),
	// Angular: `renderer.appendChild(document.body, el)`
	new RegExp(String.raw`\bappendChild\(\s*${BODY}\s*,\s*(\w+)`, 'gu'),
	// React: `createPortal(node, document.body)`; Svelte: `mount(X, { target: document.body })`
	new RegExp(String.raw`\bcreatePortal\([\s\S]{0,600}?(${BODY})\b`, 'gu'),
	new RegExp(String.raw`\btarget:\s*(${BODY})\b`, 'gu'),
	/<Teleport\s+to="(body)"/gu,
];
const COMMENTS = /\/\*[\s\S]*?\*\/|(?<=^|[\s;{}])\/\/[^\n]*|<!--[\s\S]*?-->/gu;

/**
 * What each mount on the page mounts.
 *
 * @param {string} source
 * @returns {string[]}
 */
export function findPageOverlays(source) {
	// oxlint-disable-next-line security/no-regex-markup-removal -- source code read for names; nothing renders it
	const code = source.replace(COMMENTS, '');
	return MOUNTS.flatMap((pattern) => [...code.matchAll(pattern)].map((match) => match[1]));
}

/**
 * Every mount on the page under `dir`, as `path: name`, sorted.
 *
 * @param {string} dir
 * @returns {string[]}
 */
export function pageOverlaysIn(dir) {
	return sourceFiles(dir, ['.ts', '.tsx', '.vue', '.svelte'])
		.filter((file) => !/harness|test-support/u.test(file))
		.flatMap((file) =>
			findPageOverlays(readFileSync(file, 'utf8')).map(
				(name) => `${relative(dir, file).replaceAll('\\', '/')}: ${name}`,
			),
		)
		.toSorted();
}
