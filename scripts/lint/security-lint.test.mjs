/* oxlint-disable security/no-exponential-regexp -- the rule tests feed it the shapes it reports */
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { after, describe, it } from 'node:test';
import { fileURLToPath } from 'node:url';
import { compareFindings, countFindings, formatBaseline } from './security-lint.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const oxlint = path.join(
	path.dirname(createRequire(import.meta.url).resolve('oxlint/package.json')),
	'bin',
	'oxlint',
);
const dir = mkdtempSync(path.join(tmpdir(), 'security-lint-'));
after(() => rmSync(dir, { recursive: true, force: true }));

/** The rules the security config reports for each `{ name: source }`, in order, from one run. */
function findingsIn(sources) {
	const files = Object.entries(sources).map(([name, source]) => {
		const file = path.join(dir, name);
		mkdirSync(path.dirname(file), { recursive: true });
		writeFileSync(file, source);
		return file;
	});
	const run = spawnSync(
		process.execPath,
		[
			oxlint,
			'-c',
			path.join(here, 'security.oxlintrc.json'),
			'--disable-nested-config',
			'-f',
			'json',
			...files,
		],
		{ encoding: 'utf8' },
	);
	const report = JSON.parse(run.stdout.slice(run.stdout.indexOf('{')));
	return files.map((file) =>
		report.diagnostics
			.filter((d) => path.basename(d.filename) === path.basename(file))
			.map((d) => d.code.replace(/^security\(|^regexp\(|\)$/g, '')),
	);
}

/** The rules the security config reports for `source`, in order. */
const findings = (source, name = 'case.ts') => findingsIn({ [name]: source })[0];

/** `findings` of each source in `list`, from one run: starting oxlint is what takes the time. */
const findingsOfEach = (list, suffix = '.ts') =>
	findingsIn(Object.fromEntries(list.map((source, index) => [`each-${index}${suffix}`, source])));

describe('security lint rules', () => {
	const cases = [
		// [rule, flagged, allowed]
		[
			'no-url-substring-check',
			"const NS = 'http://schemas.microsoft.com/office/2006/activeX'; export const f = (x: string) => x.includes(NS);",
			"export const f = (x: string) => x.includes('/ooxml/spreadsheetml/main');",
		],
		[
			'no-identity-replacement',
			'export const f = (x: string) => x.replace(/\'/g, "\'");',
			"export const f = (x: string) => x.replace(/'/g, '&#39;');",
		],
		[
			'no-incomplete-escape',
			"export const f = (x: string) => x.replace('\"', '&quot;');",
			"export const f = (x: string) => x.replace(/\"/g, '&quot;');",
		],
		[
			'no-message-without-origin-check',
			"window.addEventListener('message', (event) => { run(event.data); });",
			"window.addEventListener('message', (event) => { if (event.origin !== location.origin) return; run(event.data); });",
		],
		[
			'no-incomplete-url-scheme-check',
			'export const f = (x: string) => !/^\\s*javascript:/i.test(x);',
			'export const f = (x: string) => !/^\\s*(?:javascript|vbscript|data):/i.test(x);',
		],
		[
			'no-loose-host-regexp',
			'export const f = (x: string) => /^https:\\/\\/www.example.com\\//.test(x);',
			'export const f = (x: string) => /^https:\\/\\/www\\.example\\.com\\//.test(x);',
		],
		[
			'no-prototype-polluting-assignment',
			'export const f = (o: any, kind: string, name: string, v: unknown) => { o[kind][name] = v; };',
			'export const f = (o: any, v: unknown) => { for (let i = 0; i < o.length; i++) for (let j = 0; j < 2; j++) o[i][j] = v; };',
		],
		[
			'no-insecure-randomness',
			'export const sessionToken = Math.random().toString(36);',
			'export const jitter = Math.random() * 10;',
		],
		[
			'no-predictable-temp-path',
			"import { tmpdir } from 'node:os'; import { join } from 'node:path'; export const p = join(tmpdir(), 'out.txt');",
			"import { mkdtempSync } from 'node:fs'; import { tmpdir } from 'node:os'; import { join } from 'node:path'; export const p = mkdtempSync(join(tmpdir(), 'out-'));",
		],
		[
			'no-regex-markup-removal',
			"export const f = (x: string) => x.replace(/<script[^>]*>/gi, '');",
			"export const f = (x: string) => { let p = ''; while (p !== x) { p = x; x = x.replace(/<[^>]*>/g, ''); } return x; };",
		],
		[
			'no-unanchored-trailing-match',
			"export const f = (x: string) => x.replace(/\\s*[:：]\\s*$/u, '');",
			"export const f = (x: string) => x.replace(/(?<!\\s)\\s*[:：]\\s*$/u, '');",
		],
		[
			'no-unanchored-trailing-match',
			"export const f = (x: string) => x.replace(/[ \\u2002\\u2003]+$/, '');",
			"export const f = (x: string) => x.replace(/^[ \\u2002\\u2003]+$/, '').replace(/[\\u2010-\\u2014]$/, '');",
		],
		[
			'no-unanchored-trailing-match',
			"export const f = (part: string) => part.replace(/[^/]*$/, 'numbering.xml');",
			"export const f = (part: string) => `${part.slice(0, part.lastIndexOf('/') + 1)}numbering.xml`;",
		],
		[
			'no-wildcard-post-message',
			"export const f = (w: Window, deck: Uint8Array) => w.postMessage({ deck }, '*');",
			'export const f = (w: Window, deck: Uint8Array) => w.postMessage({ deck }, location.origin);',
		],
		[
			'no-exponential-regexp',
			"export const f = (find: (pattern: string) => boolean) => find('(a+)+$');",
			"export const f = (find: (pattern: string) => boolean) => find('a+$');",
		],
		[
			'no-fs-check-then-use',
			"import { existsSync, readFileSync } from 'node:fs'; export const f = (p: string) => (existsSync(p) ? readFileSync(p, 'utf8') : '');",
			"import { readFileSync } from 'node:fs'; export const f = (p: string) => { try { return readFileSync(p, 'utf8'); } catch { return ''; } };",
		],
		[
			'no-fs-check-then-use',
			"import { writeFileSync, statSync } from 'node:fs'; export const f = (p: string) => { if (statSync(p, { throwIfNoEntry: false })) return; writeFileSync(p, 'x'); };",
			"import { writeFileSync } from 'node:fs'; export const f = (p: string) => { writeFileSync(p, 'x', { flag: 'wx' }); };",
		],
		[
			'no-fs-check-then-use',
			"import { access, readFile } from 'node:fs/promises'; import fs from 'node:fs'; export const f = async (p: string) => { await fs.promises.access(p); return readFile(p); };",
			"import { readFile } from 'node:fs/promises'; export const f = async (p: string, q: string) => { try { return await readFile(p); } catch { return readFile(q); } };",
		],
		[
			'no-unchecked-resource-src',
			"export const f = (img: HTMLImageElement, el: { imageData?: string }) => { img.src = el.imageData ?? ''; };",
			"import { safeImageSrc } from 'ooxml-ui/pptx'; export const f = (img: HTMLImageElement, el: { imageData?: string }) => { img.src = safeImageSrc(el.imageData) ?? ''; };",
		],
		[
			'no-raw-markup-attribute',
			'export function svg(width: number) { const w = Number.isFinite(width) ? width : 0; return `<svg width="${w}"/>`; }',
			'import { finiteNumberText } from \'./finite\'; export function svg(width: number) { return `<svg width="${finiteNumberText(width)}"/>`; }',
		],
		[
			'no-unchecked-pasted-json',
			"export const rule = { getAttrs: (el: HTMLElement) => { try { return { props: JSON.parse((el as HTMLElement).dataset.runProps || 'null') }; } catch { return false; } } };",
			"export const rule = { getAttrs: (el: HTMLElement) => ({ props: clean(JSON.parse(el.getAttribute('data-x') ?? 'null')) }) }; export const read = (el: HTMLElement) => JSON.parse(el.dataset.own!);",
		],
		[
			'no-unguarded-dom-spec',
			'export const draw = (node: Node) => DOMSerializer.renderSpec(document, toDOM(node)).dom;',
			'export const draw = (node: Node) => DOMSerializer.renderSpec(document, toDOM(node), null, node.attrs).dom;',
		],
		[
			'no-raw-css-url',
			'export const f = (x: string) => `url("${x}")`;',
			'export const f = (x: string, q: string) => `url(${q}#${x}${q}) ${quotedCssUrl(x)}`;',
		],
		[
			'no-raw-css-url',
			"export const f = (x: string) => 'no-repeat url(' + x + ')';",
			"export const f = (x: string) => 'url(#a)' + x;",
		],
		[
			'no-text-escape-in-attribute',
			'export const f = (x: string) => `<p title="${escapeXmlText(x)}"/>`;',
			'export const f = (x: string) => `<p title="${escapeXmlAttribute(x)}">${escapeXmlText(x)}</p>`;',
		],
		[
			'no-text-escape-in-attribute',
			"export function escapeXml(x: string) { return x.replace(/&/g, '&amp;').replace(/</g, '&lt;'); }",
			"export function escapeXml(x: string) { return x.replace(/</g, '&lt;').replace(/\"/g, '&quot;'); }",
		],
		[
			'no-repeated-namespace-lookup',
			"export const f = (e: Element, x: string) => { for (const p of x.split(' ')) e.lookupNamespaceURI(p); };",
			"export const f = (e: Element, x: string) => { for (const p of new Set(x.split(' '))) e.lookupNamespaceURI(p); };",
		],
		[
			'no-repeated-namespace-lookup',
			"export const f = (e: Element, x?: string) => { const all = x?.split(' '); return all?.every((p) => e.lookupNamespaceURI(p) === 'u'); };",
			"export const f = (e: Element, x: string) => { const all = [...new Set(x.split(' '))]; return all.every((p) => e.lookupNamespaceURI(p) === 'u'); };",
		],
		[
			'no-repeated-namespace-lookup',
			"export const f = (e: Element, x: string) => x.split(' ').filter(Boolean).map((p) => e.lookupPrefix(p));",
			"export const f = (e: Element, p: string) => 'a b'.split(' ').map((q) => q + e.lookupPrefix(p));",
		],
		[
			'no-super-linear-backtracking',
			'export const f = (x: string) => /r="(\\w*?)(\\d+)"/.test(x);',
			'export const f = (x: string) => /r="([A-Z]*)(\\d+)"/.test(x);',
		],
	];
	const rawUrls = {
		'an address of a host': 'export const f = (x: string) => `url("https://a.test/${x}")`;',
		'an address of a host before a fragment':
			'export const f = (x: string) => `url(https://a.test/${x}#a)`;',
		'an address before a fragment': 'export const f = (x: string) => `url(${x}#a)`;',
		'a drawing that is not encoded':
			'export const f = (x: string) => `url("data:image/svg+xml,${x}")`;',
		'a drawing whose brackets stay':
			'export const f = (x: string) => `url("data:image/svg+xml,${encodeURIComponent(x)}")`;',
		'a second url()': 'export const f = (x: string) => `url(#a) url("${x}")`;',
		'a cast': "export const f = (x: unknown) => ('url(' as string) + (x as string) + ')';",
		'an opening text of its own': "export const OPEN = 'url(\"';",
		'a text that is added to':
			"export const f = (x: string) => { let s = 'url(\"'; s += x; return s + '\")'; };",
		'concat()': "export const f = (x: string) => 'url('.concat(x, ')');",
		'join()': "export const f = (x: string) => ['url(', x, ')'].join('');",
	};
	for (const [what, source] of Object.entries(rawUrls)) {
		it(`no-raw-css-url flags ${what}`, () => {
			assert.deepEqual(findings(source), ['no-raw-css-url']);
		});
	}

	it('no-raw-css-url allows a reference, the shared builders and a search', () => {
		const allowed = [
			'export const a = (id: string) => `url(#${id})` + `url("#${id}")`;',
			"export const b = (id: string) => 'url(#' + id + ')';",
			'export const c = (svg: string) => `${cssDrawingUrl(svg)} no-repeat ${svg.length}px`;',
			'export const d = `url("data:image/svg+xml,%3Csvg/%3E")`;',
			"export const e = (x: string) => x.startsWith('url(') && x.slice('url('.length) !== 'url(';",
			'export const g = (x: string) => `url("a.png") ${x}`;',
			'export const h = (x: string) => `new URL(import.meta.${x})`;',
		];
		assert.deepEqual(findings(allowed.join('\n')), []);
	});

	for (const [rule, flagged, allowed] of cases) {
		it(`${rule} flags the alert's shape and allows the fix`, () => {
			assert.deepEqual(findings(flagged), [rule]);
			assert.deepEqual(findings(allowed), []);
		});
	}

	it('only permits an explicit blob scheme when fetching room media', () => {
		const file = 'pptx/editor/render/collaboration-media-entry.ts';
		const fetchAddress = 'export const read = (url: string) => globalThis.fetch(new URL(url));';
		assert.deepEqual(findings(fetchAddress, file), ['no-remote-media-fetch']);
		assert.deepEqual(findings('export const read = (url: string) => fetch(url);', file), [
			'no-remote-media-fetch',
		]);
		assert.deepEqual(
			findings('export const read = (id: string) => fetch(`blob:${origin}/${id}`);', file),
			[],
		);
		assert.deepEqual(findings(fetchAddress, 'pptx/editor/render/collaboration-media.test.ts'), []);
		assert.deepEqual(findings(fetchAddress, 'network.ts'), []);
	});

	it('no-unchecked-resource-src checks JSX sources and set attributes', () => {
		const jsx = (src) =>
			`export const f = (el: { posterFrameData?: string; svgData?: string }) => <img src={${src}} />;`;
		assert.deepEqual(findings(jsx('(el.svgData ?? el.posterFrameData) as string'), 'case.tsx'), [
			'no-unchecked-resource-src',
		]);
		assert.deepEqual(findings(jsx('safeImageSrc(el.svgData)'), 'case.tsx'), []);
		assert.deepEqual(
			findings(
				"export const f = (v: HTMLVideoElement, el: { posterImage?: string }) => v.setAttribute('poster', el.posterImage!);",
			),
			['no-unchecked-resource-src'],
		);
	});

	it('no-raw-markup-attribute follows exported parameters only, into attributes only', () => {
		// A property of a parameter, through `??`, is still the caller's value.
		assert.deepEqual(
			findings(
				'export const f = (def: { id?: string }) => `<g id="${def.id ?? \'x\'}">${def.id}</g>`;',
			),
			['no-raw-markup-attribute'],
		);
		// A module's own helper, arithmetic and text content are not reported.
		assert.deepEqual(findings('const f = (w: number) => `<svg width="${w}"/>`;'), []);
		assert.deepEqual(findings('export const f = (w: number) => `<svg width="${w * 2}"/>`;'), []);
		assert.deepEqual(findings('export const f = (w: string) => `<p>${w}</p>`;'), []);
	});

	it('no-text-escape-in-attribute looks at the open attribute and at what the escape does', () => {
		const rule = ['no-text-escape-in-attribute'];
		const flagged = {
			'an attribute without its element':
				'export const f = (x: string) => ` style="font-family: \'${escapeText(x)}\'"`;',
			'after another value':
				'export const f = (x: string) => `<p id="${1}" title="a ${escapeText(x)}"/>`;',
			'joined with +': "export const f = (x: string) => '<p title=\"' + escapeText(x) + '\"/>';",
			'a fallback': 'export const f = (x?: string) => `<p title="${x ? escapeText(x) : \'\'}"/>`;',
			'a helper of the module, by what it does':
				'const safe = (x: string) => x.replace(/</g, \'&lt;\'); export const f = (x: string) => `<p title="${safe(x)}"/>`;',
			'a helper that escapes the other quote':
				"const safe = (x: string) => x.replace(/</g, '&lt;').replace(/'/g, '&apos;'); export const f = (x: string) => `<p title=\"${safe(x)}\"/>`;",
		};
		for (const [name, source] of Object.entries(flagged))
			assert.deepEqual(findings(source), rule, name);
		const allowed = {
			'text after an attribute':
				'export const f = (x: string) => `<p title="a">${escapeText(x)}</p>`;',
			'the quote it does escape':
				"const safe = (x: string) => x.replace(/</g, '&lt;').replace(/'/g, '&apos;'); export const f = (x: string) => `<p title='${safe(x)}'/>`;",
			'a text escape named as one':
				"export const escapeText = (x: string) => x.replace(/</g, '&lt;');",
		};
		for (const [name, source] of Object.entries(allowed))
			assert.deepEqual(findings(source), [], name);
	});

	it('no-fs-check-then-use ignores a different path, another function and a test file', () => {
		const other =
			"import { existsSync, readFileSync } from 'node:fs'; export const f = (a: string, b: string) => (existsSync(a) ? readFileSync(b) : undefined);";
		assert.deepEqual(findings(other), []);
		const split =
			"import { existsSync, readFileSync } from 'node:fs'; export const f = (p: string) => existsSync(p); export const g = (p: string) => readFileSync(p);";
		assert.deepEqual(findings(split), []);
		const guard =
			"import { existsSync, readFileSync } from 'node:fs'; export const f = (p: string) => (existsSync(p) ? readFileSync(p) : undefined);";
		assert.deepEqual(findings(guard, 'case.test.ts'), []);
	});

	it('checks named message callbacks registered through local aliases of the global scope', () => {
		const source =
			"const scope = globalThis as Window; function onMessage(event: MessageEvent) { record(event.data); } const callback = onMessage; scope.addEventListener?.('message', callback);";
		assert.deepEqual(findings(source), ['no-message-without-origin-check']);
		assert.deepEqual(
			findings(
				source.replace(
					'record(event.data);',
					'if (event.source !== parent) return; record(event.data);',
				),
			),
			[],
		);
	});

	it('checks named onmessage assignments and respects shadowed receivers and functions', () => {
		assert.deepEqual(
			findings(
				'const scope = self; const callback = (event: MessageEvent) => record(event.data); scope.onmessage = callback;',
			),
			['no-message-without-origin-check'],
		);
		assert.deepEqual(
			findings(
				"function configure(window: MessagePort, addEventListener: (...args: unknown[]) => void) { const scope = window; const callback = (event: MessageEvent) => record(event.data); scope.addEventListener('message', callback); addEventListener('message', callback); }",
			),
			[],
		);
	});

	it('no-raw-markup-attribute reads the whole attribute and what a const takes apart', () => {
		const rule = ['no-raw-markup-attribute'];
		for (const flagged of [
			'export const f = (s: S) => `<g transform="rotate(${s.rotation} 1 2)"/>`;',
			'export const f = (s: S) => { const { x } = s; return `<g x="${x}"/>`; };',
			'export const f = (s: S) => { const [x] = s; return `<g x="${x + 1}"/>`; };',
		])
			assert.deepEqual(findings(flagged), rule, flagged);
		for (const allowed of [
			'export const f = (s: S) => `<g transform="rotate(${finiteNumberText(s.rotation)} 1 2)"/>`;',
			'export const f = (s: S) => `<g x="1">${s.text}</g>`;',
		])
			assert.deepEqual(findings(allowed), [], allowed);
		// The converter draws decks nobody checked, so a helper of the module counts there as well.
		const helper = 'const f = (s: S) => `<g width="${s.width}"/>`;';
		assert.deepEqual(findings(helper), []);
		assert.deepEqual(findings(helper, 'pptx/converter/case.ts'), rule);
	});

	it('no-incomplete-escape asks for the backslash an escape puts before other characters', () => {
		for (const flagged of [
			"export const f = (x: string) => x.replace(/[{}]/gu, '\\\\$&');",
			'export const f = (x: string) => x.replace(/"/g, \'\\\\"\');',
			"export const f = (x: string) => x.replaceAll('|', '\\\\|');",
		])
			assert.deepEqual(findings(flagged), ['no-incomplete-escape'], flagged);
		for (const allowed of [
			"export const f = (x: string) => x.replace(/[\\\\{}]/gu, '\\\\$&');",
			"export const f = (x: string) => x.replace(/\\\\/g, '\\\\\\\\').replace(/\"/g, '\\\\\"');",
			"export const f = (x: string) => x.replaceAll('|', '/');",
		])
			assert.deepEqual(findings(allowed), [], allowed);
	});

	it('no-regex-markup-removal passes only a removal repeated until it changes nothing', () => {
		const rule = ['no-regex-markup-removal'];
		for (const flagged of [
			"export const f = (l: string[]) => { for (const x of l) take(x.replace(/<[^>]*>/g, '')); };",
			"export const f = (x: string) => { while (more()) take(x.replace(/<[^>]*>/g, '')); };",
			"const TAG = /<[^<>]*>/g; export const f = (x: string) => x.replace(TAG, '');",
		])
			assert.deepEqual(findings(flagged), rule, flagged);
		assert.deepEqual(
			findings('export const f = (x: string) => x.replace(/(?<=^<[^>]*) xmlns="a"/, \'\');'),
			[],
		);
	});

	it('no-unanchored-trailing-match reads a choice inside a group', () => {
		assert.deepEqual(
			findings("export const f = (x: string) => x.replace(/\\s*(?:\\.{3}|…)$/u, '');"),
			['no-unanchored-trailing-match'],
		);
		assert.deepEqual(
			findings("export const f = (x: string) => x.replace(/(?:\\.{3}|…)$/u, '').trimEnd();"),
			[],
		);
	});

	it('no-command-line-regexp follows an argument through constants and fallbacks', () => {
		for (const flagged of [
			"export const only = new RegExp(process.argv[3] ?? '');",
			"const [dir, only] = process.argv.slice(2); export const f = (n: string) => new RegExp(only ?? '').test(n + dir);",
			'const name = process.argv[2]; export const re = RegExp(`^${name}$`);',
		])
			assert.deepEqual(findings(flagged), ['no-command-line-regexp'], flagged);
		for (const allowed of [
			"const only = process.argv[2] ?? ''; export const f = (n: string) => n.includes(only);",
			'const only = process.argv[2]; export const f = (only: string) => new RegExp(only);',
			"export const re = new RegExp('^a$');",
		])
			assert.deepEqual(findings(allowed), [], allowed);
	});

	it('flags markup removal whatever the case of the tag', () => {
		assert.deepEqual(findings("export const f = (x: string) => x.replace(/<SCRIPT[^>]*>/g, '');"), [
			'no-regex-markup-removal',
		]);
	});

	it('flags a write through a variable read with two library-input keys', () => {
		const alias =
			'export function f(t: any, row: number, column: number) { const cell = t.rows[row]![column]!; delete cell.mark; cell.v = 1; }';
		assert.deepEqual(findings(alias), [
			'no-prototype-polluting-assignment',
			'no-prototype-polluting-assignment',
		]);
		assert.deepEqual(
			findings(
				'export function f(t: any, row: number, column: number) { const cell = t.rows.at(row)?.at(column); if (cell) cell.v = 1; }',
			),
			[],
		);
		assert.deepEqual(
			findings(
				'export const f = (g: boolean[][], n: number) => { for (let rr = 0; rr < n; rr++) g[rr]![rr] = true; };',
			),
			[],
		);
	});

	it('flags a write to an object read with the key of an entries() loop', () => {
		// Code scanning alerts 611 to 617: the Summary Zoom writer read the stored object by the index
		// of targets.entries() and handed it to the XML helpers, which write into it.
		const rule = 'no-entry-keyed-write';
		const loop = (body) =>
			'export function f(targets: any[], existing: any[], seen: Map<any, any>) { for (const [index, target] of targets.entries()) { ' +
			body +
			' } }';
		const flagged = [
			"const object = target.raw ?? existing[index] ?? {}; ensureXmlChildOrCreate(object, 'a:p');",
			"const object = (existing[index] ?? {}) as any; this.applyOptionalAttribute(object, 'title', 1);",
			"const object = target ? existing[index]! : {}; object['@_id'] = '1';",
			'const object = existing[index]; delete object.mark;',
			'existing[index]!.mark = target;',
			'Object.assign(existing[index]!, target);',
		];
		assert.deepEqual(
			findingsOfEach(flagged.map(loop)),
			flagged.map(() => [rule]),
		);
		const allowed = [
			"const object = target.raw ?? existing.at(index) ?? {}; ensureXmlChildOrCreate(object, 'a:p');",
			'existing.at(index)!.mark = target;',
			// Writing a slot of the list, or only reading or storing what was read.
			'existing[index] = target;',
			'const object = existing[index]; if (object?.mark) seen.set(target, object);',
			'Object.assign(target, existing[index]);',
			'writeFile(target.name, existing[index]);',
		].map(loop);
		allowed.push(
			'export function f(list: any[], other: any[]) { for (let i = 0; i < list.length; i++) other[i].mark = list[i]; }',
		);
		assert.deepEqual(
			findingsOfEach(allowed),
			allowed.map(() => []),
		);
	});

	it('flags a choice of which only the first or last alternative is anchored', () => {
		const rule = 'no-misleading-regexp-anchor';
		const flagged = [
			// Alerts 618, 100 and 255; the last two were dismissed in tests, then fixed.
			'export const f = (x: string) => /^emf-|wmf/.test(x);',
			'export const f = (x: string) => /^embed.*font|font.*embed/iu.test(x);',
			'export const f = (x: string) => /(?:^|\\/)__tests__\\/|\\.test\\.ts$/.test(x);',
			// Alerts 598 to 608: a content type searched for by its end.
			'export const f = (x: string) => /\\+xml|xml$/i.test(x);',
			"export const r = new RegExp('^a|b|c');",
			'const R = /^a|b/; export const f = (x: string) => R.test(x);',
			'export const f = (x: string) => { if (x.match(/^a|b/)) return 1; return /^a|b/.exec(x) ? 2 : 3; };',
		];
		const expected = flagged.map((source) => (source.includes('.exec') ? [rule, rule] : [rule]));
		assert.deepEqual(findingsOfEach(flagged), expected);
		// Code scanning reports this one in tests as well.
		assert.deepEqual(findingsOfEach(flagged, '.test.ts'), expected);
		const allowed = [
			'export const f = (x: string) => /^(?:emf-|wmf)/.test(x);',
			'export const f = (x: string) => /^(?:emf-)|wmf/.test(x);',
			'export const f = (x: string) => /^emf-|^wmf/.test(x);',
			'export const f = (x: string) => /^emf-|\\bwmf/.test(x);',
			'export const f = (x: string) => /^\\d|[+-]/.test(x);',
			// Taking text out, directly or through a constant, says what it takes.
			"export const f = (x: string) => x.replace(/^the |ing$/g, '');",
			"const TRIM = /^the |ing$/g; export const f = (x: string) => x.replace(TRIM, '');",
			'export const f = (x: string) => /^a(b)|c/.exec(x)?.[1];',
		];
		assert.deepEqual(
			findingsOfEach(allowed),
			allowed.map(() => []),
		);
	});

	it('requires explicitly named copies from public options', () => {
		const rule = 'no-dynamic-option-copy';
		assert.deepEqual(
			findings(`
			export function merge(options: { height?: number }) {
				const result = { height: 20 };
				for (const key of Object.keys(result) as (keyof typeof result)[]) {
					const height = options[key];
					if (height === undefined) continue;
					result[key] = height;
				}
				return result;
			}
		`),
			[rule],
		);
		assert.deepEqual(
			findings(`
			export const merge = (options: Record<string, number>) => {
				const result: Record<string, number> = { height: 20 };
				for (const key of Object.keys(result)) { result[key] = options[key]; }
				return result;
			};
		`),
			[rule],
		);
		assert.deepEqual(
			findings(`
			export function merge(options: { height?: number }) {
				return { height: options.height ?? 20 };
			}
			export function labels() {
				const result: Record<string, number> = {};
				for (const key of Object.keys(result)) { result[key] = key.length; }
				return result;
			}
		`),
			[],
		);
	});

	it('checks URL substrings in tests and test-support helpers, which code scanning reports', () => {
		const source =
			"const REL = 'http://schemas.microsoft.com/office/2006/relationships/vbaProject'; export const f = (x: string) => x.includes(REL);";
		assert.deepEqual(findings(source, 'test-support/case.ts'), ['no-url-substring-check']);
		assert.deepEqual(findings(source, 'test-support/case.test.ts'), ['no-url-substring-check']);
		// The alert that put tests in scope: a webhook URL searched for in a test's output.
		const webhook =
			"const webhook = 'https://example.invalid/webhooks/test-only'; export const leaked = (out) => !out.includes(webhook);";
		assert.deepEqual(findings(webhook, 'alerts.test.mjs'), ['no-url-substring-check']);
	});

	it('checks URL prefixes that stop at the host and host suffixes without a dot', () => {
		for (const flagged of [
			"export const f = (x: string) => x.startsWith('https://upload.example');",
			"export const f = (x: string) => x.startsWith('//cdn.example.com:8080');",
			"const HOST = 'login.example.com'; export const f = (x: string) => x.endsWith(HOST);",
		])
			assert.deepEqual(findings(flagged), ['no-url-substring-check'], flagged);
		for (const allowed of [
			"export const f = (x: string) => x.startsWith('https://upload.example/');",
			"export const f = (x: string) => new URL(x).origin === 'https://upload.example';",
			"export const f = (x: string) => x.endsWith('.example.com');",
			"export const f = (x: string) => x.endsWith('report.docx');",
			"export const f = (x: string) => x.startsWith('http://');",
		])
			assert.deepEqual(findings(allowed), [], allowed);
	});

	it('flags single-occurrence removal of the meta-characters code scanning lists', () => {
		for (const flagged of [
			"export const f = (x: string) => x.replace('\\t', '');",
			"export const f = (x: string) => x.replace('%', '');",
			"export const f = (x: string) => x.replace('$', '');",
			"export const f = (x: string) => x.replace('../', '');",
			"export const f = (x: string) => x.replace(/\\t/, '');",
			"export const f = (x: string) => x.replace(/[{}]/, '');",
		])
			assert.deepEqual(findings(flagged), ['no-incomplete-escape'], flagged);
		for (const allowed of [
			"export const f = (x: string) => x.replaceAll('\\t', '');",
			"export const f = (x: string) => x.replace('\\n', ' ');",
			"export const f = (x: string) => x.replace(/\\t/g, '');",
			"export const f = (x: string) => x.replace('a', '');",
		])
			assert.deepEqual(findings(allowed), [], allowed);
	});

	it('flags wildcard targets however they are given, and allows a justified one', () => {
		assert.deepEqual(
			findings("export const f = (w: Window) => w.postMessage('hi', { targetOrigin: '*' });"),
			['no-wildcard-post-message'],
		);
		assert.deepEqual(
			findings('export const f = (port: MessagePort) => port.postMessage({ a: 1 }, []);'),
			[],
		);
		assert.deepEqual(
			findings(
				"export const f = (w: Window) => {\n\t// oxlint-disable-next-line security/no-wildcard-post-message -- an opaque frame made here; no data\n\tw.postMessage('start', '*');\n};",
			),
			[],
		);
		assert.deepEqual(
			findings("export const f = (w: Window) => w.postMessage('hi', '*');", 'a.test.ts'),
			['no-wildcard-post-message'],
		);
	});

	it('flags exponential patterns in literals, RegExp strings and plain strings, in tests too', () => {
		for (const flagged of [
			'export const r = /(a*)*b/;',
			'export const r = /(?:\\w+\\s?){2,}$/u;',
			'export const r = /^(a|aa)+$/;',
			'export const r = /(\\w|\\d)+x/;',
			"export const r = new RegExp('((a+))+$');",
			'export const r = new RegExp(String.raw`(\\w+\\s?)+$`);',
			// A pattern string passed to a function that compiles it, which a lint cannot follow.
			"export const r = (find: (p: string) => void) => find('(a+)+$');",
		])
			// In tests, where eslint-plugin-regexp's polynomial check is off and code scanning still
			// reports these as js/redos.
			assert.deepEqual(findings(flagged, 'case.test.ts'), ['no-exponential-regexp'], flagged);
		for (const allowed of [
			'export const r = /(?:\\\\.|[^"\\\\])*/;',
			'export const r = /(\\s*,\\s*\\w+)*/;',
			'export const r = /(?:\\r\\n|\\n)+/;',
			'export const r = /((a+)b)+/;',
			"export const formula = '(A1+B1)*2';",
		])
			assert.deepEqual(findings(allowed), [], allowed);
	});

	it('flags two unbounded runs of one character with only optional text between them', () => {
		// The shape of code scanning alert 538 (js/polynomial-redos) and its relatives. Every flagged
		// pattern is also eslint-plugin-regexp's, whose findings a file's baseline can absorb; this
		// rule has no baseline, so the shape cannot come back.
		for (const flagged of [
			'export const r = /^[-+]?(?:\\d+\\.?\\d*|\\.\\d+)(?:e[-+]?\\d+)?$/i;',
			'export const r = /-?\\d*\\.?\\d+/g;',
			'export const r = /^R\\d*C?\\d*$/i;',
			'export const r = /\\bimport\\s*\\(?\\s*["\']/g;',
			'export const r = /^\\d*\\d+$/;',
			"export const r = new RegExp('^\\\\s*,?\\\\s*$');",
		])
			assert.ok(findings(flagged).includes('no-adjacent-overlapping-runs'), flagged);
		for (const allowed of [
			'export const r = /^[-+]?(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:e[-+]?\\d+)?$/i;',
			'export const r = /^-?(?:\\d*\\.)?\\d+$/;',
			'export const r = /^R\\d*(?:C\\d*)?$/i;',
			'export const r = /\\bimport\\s*(?:\\(\\s*)?["\']/g;',
			'export const r = /^\\s*:\\s*$/;',
			'export const r = /^[a-z]+\\d*$/;',
		])
			assert.deepEqual(findings(allowed), [], allowed);
		// Off in tests, like the polynomial check: code scanning reports it only on outside input.
		assert.deepEqual(findings('export const r = /^\\d+\\.?\\d*$/;', 'case.test.ts'), []);
	});

	it('flags an unanchored pattern that opens with an optional group trapping a run', () => {
		// Code scanning alerts 539 to 544 (js/polynomial-redos, "many repetitions of '0'"): the
		// path-number tokeniser `-?(?:\d*\.)?\d+`, the form the rule above used to recommend. From
		// every digit of a long run the group's `\d*` takes the rest before its dot fails.
		for (const flagged of [
			'export const r = /[A-Za-z]|-?(?:\\d*\\.)?\\d+(?:e[-+]?\\d+)?/gu;',
			'export const r = /-?(?:\\d*\\.)?\\d+(?:e[-+]?\\d+)?|[A-Za-z]/gu;',
			'export const r = /nf|[a-z]|[-+]?(?:\\d*\\.)?\\d+|,/gi;',
			'export const r = /(-?(?:\\d*\\.)?\\d+)(px|deg|%)?/gu;',
			'export const r = /(?:\\d+\\.)?\\d+/;',
			'export const r = /(?:\\s+,)?x/;',
			"export const r = new RegExp('(?:\\\\w*:)?\\\\w+', 'g');",
		])
			assert.deepEqual(findings(flagged), ['no-adjacent-overlapping-runs'], flagged);
		for (const allowed of [
			'export const r = /[A-Za-z]|-?(?:\\d+(?:\\.\\d+)?|\\.\\d+)(?:e[-+]?\\d+)?/gu;',
			// Anchored, sticky or behind a lookbehind or word boundary: a search cannot start mid-run.
			'export const r = /^\\s*(-?(?:\\d*\\.)?\\d+)\\s*(pt|cm)\\s*$/;',
			'export const r = /-?(?:\\d*\\.)?\\d+/y;',
			'export const r = /(?<![\\d.])(?:\\d*\\.)?\\d+/g;',
			'export const r = /\\b(?:\\d*\\.)?\\d+/g;',
			// A required character before the group, or a group that does not open with a run.
			'export const r = /x(?:\\d*\\.)?\\d+/g;',
			'export const r = /(?:\\.\\d+)?x/g;',
			// An optional run with nothing required after it inside the group.
			'export const r = /(?:\\d+)?x/g;',
		])
			assert.deepEqual(findings(allowed), [], allowed);
		assert.deepEqual(findings('export const r = /-?(?:\\d*\\.)?\\d+/g;', 'case.test.ts'), []);
	});

	it('checks escaping and markup removal in tests, which code scanning reports', () => {
		assert.deepEqual(
			findings("export const f = (x: string) => x.replace('\\t', '');", 'a.test.ts'),
			['no-incomplete-escape'],
		);
		assert.deepEqual(
			findings("export const f = (x: string) => x.replace(/<[^>]+>/gu, '');", 'case.test.ts'),
			['no-regex-markup-removal'],
		);
		// Removing one named OOXML element cannot leave a tag behind.
		assert.deepEqual(
			findings("export const f = (x: string) => x.replace(/<w:sectPr\\/>/gu, '');", 'case.test.ts'),
			[],
		);
	});

	it('leaves tests to feed hostile input to the data-flow rules', () => {
		assert.deepEqual(
			findings(
				'export const f = (x: string) => /^https:\\/\\/www.example.com\\//.test(x);',
				'case.test.ts',
			),
			[],
		);
	});
});

describe('no-unchecked-part-write', () => {
	const file = 'pptx/core/write.ts';
	const write = (check) => `export function f(this: any, el: any, data: Uint8Array) {
		let path = el.imagePath;
		${check}
		this.zip.file(path, data);
	}`;

	it('flags a part name of the model that is written unchecked, and only there', () => {
		assert.deepEqual(findings(write('path ??= next();'), file), ['no-unchecked-part-write']);
		assert.deepEqual(
			findings('export const f = (zip: any, c: any) => zip.file(c.colorStylePartPath, "");', file),
			['no-unchecked-part-write'],
		);
		assert.deepEqual(findings(write('path ??= next();'), 'docx/write.ts'), []);
	});

	it('leaves a checked name, a read and a new name alone', () => {
		assert.deepEqual(
			findings(write('if (!s.media.use(path, id, el.imageData)) path = next();'), file),
			[],
		);
		assert.deepEqual(
			findings('export const f = (zip: any, el: any) => zip.file(el.imagePath);', file),
			[],
		);
		assert.deepEqual(
			findings('export const f = (zip: any, next: any) => zip.file(next(), "");', file),
			[],
		);
	});
});

describe('security lint baseline', () => {
	const diagnostics = [
		{ filename: 'a.ts', code: 'r1' },
		{ filename: 'a.ts', code: 'r1' },
		{ filename: 'b\\c.ts', code: 'r2' },
		{ filename: 'untracked.ts', code: 'r1' },
	];
	const counts = countFindings(diagnostics, (file) => file !== 'untracked.ts');

	it('counts findings per file and rule', () => {
		assert.deepEqual(JSON.parse(JSON.stringify(counts)), {
			'a.ts': { r1: 2 },
			'b/c.ts': { r2: 1 },
		});
	});

	it('fails on growth and reports shrinkage', () => {
		const { grown, shrunk } = compareFindings({ 'a.ts': { r1: 1 }, 'd.ts': { r3: 1 } }, counts);
		assert.deepEqual(grown, [
			{ file: 'a.ts', rule: 'r1', now: 2, allowed: 1 },
			{ file: 'b/c.ts', rule: 'r2', now: 1, allowed: 0 },
		]);
		assert.deepEqual(shrunk, [{ file: 'd.ts', rule: 'r3', now: 0, allowed: 1 }]);
	});

	it('limits shrinkage to the files checked', () => {
		const { shrunk } = compareFindings({ 'd.ts': { r3: 1 } }, {}, new Set(['a.ts']));
		assert.deepEqual(shrunk, []);
	});

	it('writes a sorted baseline without empty entries', () => {
		assert.equal(
			formatBaseline({ 'b.ts': { z: 1, a: 2 }, 'a.ts': { r: 0 } }),
			'{\n\t"b.ts": {\n\t\t"a": 2,\n\t\t"z": 1\n\t}\n}\n',
		);
	});
});
