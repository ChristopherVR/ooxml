import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { Options } from 'tsup';

type EsbuildPlugin = NonNullable<Options['esbuildPlugins']>[number];

const coreRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const rootEntry = join(coreRoot, 'index.ts');
const RELATIVE_IMPORT = /\b(?:import|export)\b[^'";]*?from\s*['"](\.{1,2}\/[^'"]+)['"]/g;
const STAR_EXPORT = /^export\s*\*\s*from\s*['"](\.{1,2}\/[^'"]+)['"]/gm;

/**
 * The areas whose code every ESM bundle takes from the published entry (`ooxml-core/geometry`)
 * instead of inlining a private copy, and which of their files that covers. A host that loads Word,
 * Excel, PowerPoint, SmartArt and charts together would otherwise download the 2 MB of preset shape
 * definitions six times and the chart and SmartArt engines four times.
 *
 * - `geometry` is a leaf of the whole core; only the files that reach its preset shape data are
 *   redirected, so a product that needs only the small helpers (affine maths, snapping), such as
 *   Visio, does not load the shape data.
 * - `diagram` imports no area that imports it back (it imports geometry, never the reverse), so the
 *   entries are acyclic. It is self-contained: the parts of docx, xlsx and drawingml it needs stay
 *   inlined in it.
 *
 * `chart` is left out on purpose. Its entry is one flat module, so a bundler that tree-shakes it
 * keeps every export any importer uses, and Word and Excel using it would grow the chart code the
 * Teams and Visio screens download (about 50 KB gzipped each) to save about 270 KB on the Word and
 * Excel screens. It needs to be split into smaller entries first.
 *
 * Only a file that the area index re-exports (`export *`, or by name with `export { } from`) is
 * redirected. A deep import of a file the index does not re-export
 * stays inlined. `scripts/checks/check-area-entry-imports.mjs` verifies on the build output that the
 * entry exports every name imported from it this way.
 */
export const SHARED_AREAS: ReadonlyMap<string, RegExp | 'all'> = new Map<string, RegExp | 'all'>([
	['geometry', /preset-/],
	['diagram', 'all'],
]);

/**
 * The areas whose files may import a shared area from its entry, when not every importer should.
 * `diagram` is redirected only from `pptx`, the one large consumer of the SmartArt engine: Word,
 * Excel and the root entry inline the small part they use, because redirecting them made every
 * single-entry load (Node, native ESM, a dev server) pull the whole diagram entry with its own
 * copies of xml, opc and drawingml (docx +28%, xlsx +18% gzipped).
 */
export const SHARED_AREA_IMPORTERS: ReadonlyMap<string, ReadonlySet<string>> = new Map([
	['diagram', new Set(['pptx'])],
]);

/**
 * Entries that publish part of a shared area. A file one of them exports is taken from it, so a
 * bundle that only draws preset shapes does not load the area's other code; both entries share
 * their chunks.
 */
export const SHARED_AREA_PARTS: ReadonlyMap<string, readonly string[]> = new Map([
	['geometry', ['preset-shapes']],
]);

/** The first path segment below the core root, or undefined outside it. */
function areaOf(file: string): string | undefined {
	const path = relative(coreRoot, file);
	if (path.startsWith('..')) return undefined;
	return path.split(sep)[0];
}

/** `base` without extension, resolved to the file or directory index a relative import names. */
function moduleOf(base: string): string | undefined {
	if (existsSync(`${base}.ts`)) return base;
	if (existsSync(join(base, 'index.ts')) && statSync(base).isDirectory())
		return join(base, 'index');
	return undefined;
}

/** The area, the name in it and the file (without extension) that a relative import resolves to. */
export function areaFileEntry(
	directory: string,
	specifier: string,
): { area: string; name: string; file: string } | undefined {
	const file = moduleOf(resolve(directory, specifier));
	const area = file && areaOf(file);
	if (!file || !area) return undefined;
	const name = relative(join(coreRoot, area), file).split(sep).join('/');
	return { area, name, file };
}

const NAMED_EXPORT = /^export\s*\{[^}]*\}\s*from\s*['"](\.{1,2}\/[^'"]+)['"]/gm;

/**
 * Files that `export *` and `export { } from` chains from the area index make available from its
 * entry. A named re-export makes only the listed names available, so a deep import of another name
 * of such a file fails `scripts/checks/check-area-entry-imports.mjs`; fix it by exporting the name
 * from the index or importing it through the index.
 */
export function starExported(area: string, entry = 'index'): Set<string> {
	const found = new Set<string>();
	const pending = [join(coreRoot, area, entry)];
	while (pending.length) {
		const file = pending.pop() as string;
		if (found.has(file)) continue;
		found.add(file);
		const code = readFileSync(`${file}.ts`, 'utf8');
		for (const [, from] of [...code.matchAll(STAR_EXPORT), ...code.matchAll(NAMED_EXPORT)]) {
			const next = moduleOf(resolve(dirname(file), from ?? ''));
			if (next) pending.push(next);
		}
	}
	return found;
}

function* sources(directory: string): Generator<string> {
	for (const name of readdirSync(directory)) {
		const path = join(directory, name);
		if (statSync(path).isDirectory()) yield* sources(path);
		else if (name.endsWith('.ts') && !name.endsWith('.test.ts')) yield path.slice(0, -3);
	}
}

/** The files of `area` (without extension) that reach a file whose area-relative path matches. */
export function filesReaching(area: string, pattern: RegExp): Set<string> {
	const directory = join(coreRoot, area);
	const imports = new Map<string, string[]>();
	for (const file of sources(directory)) {
		const code = readFileSync(`${file}.ts`, 'utf8');
		const targets = [...code.matchAll(RELATIVE_IMPORT)].map((m) =>
			moduleOf(resolve(dirname(file), m[1] ?? '')),
		);
		imports.set(
			file,
			targets.filter((target): target is string => target !== undefined),
		);
	}
	const reaches = new Map<string, boolean>();
	const visit = (file: string, path: Set<string>): boolean => {
		const known = reaches.get(file);
		if (known !== undefined) return known;
		if (path.has(file)) return false;
		path.add(file);
		const result =
			pattern.test(relative(directory, file)) ||
			(imports.get(file) ?? []).some((next) => imports.has(next) && visit(next, path));
		path.delete(file);
		reaches.set(file, result);
		return result;
	};
	return new Set([...imports.keys()].filter((file) => visit(file, new Set())));
}

/** The files of each area that a bundle imports from the area entry. */
function redirected(areas: ReadonlyMap<string, RegExp | 'all'>): Map<string, Set<string>> {
	const result = new Map<string, Set<string>>();
	for (const [area, pattern] of areas) {
		const exported = starExported(area);
		const wanted = pattern === 'all' ? exported : filesReaching(area, pattern);
		result.set(area, new Set([...exported].filter((file) => wanted.has(file))));
	}
	return result;
}

/**
 * Marks an import, made from outside a shared area, of one of its redirected files as the
 * published entry of the area. The ESM output only: the CJS builds keep one self-contained file
 * per entry.
 */
export function sharedAreaEntries(areas = SHARED_AREAS): EsbuildPlugin {
	const files = redirected(areas);
	const parts = new Map<string, string>();
	for (const area of areas.keys())
		for (const part of SHARED_AREA_PARTS.get(area) ?? [])
			for (const file of starExported(area, part)) parts.set(file, `ooxml-core/${area}/${part}`);
	return {
		name: 'shared-area-entries',
		setup(build) {
			build.onResolve({ filter: /^\./ }, (args) => {
				if (args.kind === 'entry-point') return undefined;
				const target = moduleOf(resolve(args.resolveDir, args.path));
				const area = target && areaOf(target);
				const importerArea = areaOf(args.importer);
				if (!target || !area || importerArea === area) return undefined;
				const allowed = SHARED_AREA_IMPORTERS.get(area);
				if (allowed && !(importerArea && allowed.has(importerArea))) return undefined;
				// The root entry re-exports the whole area, so it takes the area's own entry, but only
				// for the shared areas; the others stay inlined there as one copy of xml, opc, drawingml.
				const wholeArea =
					files.has(area) &&
					!allowed &&
					target === join(coreRoot, area, 'index') &&
					args.importer === rootEntry;
				if (!wholeArea && !files.get(area)?.has(target)) return undefined;
				return { path: parts.get(target) ?? `ooxml-core/${area}`, external: true };
			});
		},
	};
}

/** Adds the plugin to every build that writes ESM only. */
export function withSharedAreaEntries<T extends Options>(config: T): T {
	const formats = [config.format ?? []].flat();
	if (formats.length !== 1 || formats[0] !== 'esm') return config;
	return { ...config, esbuildPlugins: [...(config.esbuildPlugins ?? []), sharedAreaEntries()] };
}
