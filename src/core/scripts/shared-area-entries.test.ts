import { describe, expect, it } from 'vitest';
import { filesReaching, SHARED_AREAS, starExported } from './shared-area-entries';

const names = (files: Set<string>, area = 'geometry') =>
	[...files].map((file) => {
		const path = file.replaceAll('\\', '/');
		return path.slice(path.lastIndexOf(`/${area}/`) + area.length + 2);
	});

describe('shared area entries', () => {
	it('redirects only the geometry files that reach the preset shape data', () => {
		const heavy = names(filesReaching('geometry', SHARED_AREAS.get('geometry') as RegExp));
		expect(heavy).toContain('preset-shape-evaluator');
		expect(heavy).toContain('preset-shape-definitions-misc');
		// Small helpers other products use alone stay inlined.
		expect(heavy).not.toContain('affine');
		expect(heavy).not.toContain('snap-guides');
	});

	it('follows export-star and named re-export chains from the area index', () => {
		const exported = names(starExported('geometry'));
		expect(exported).toContain('preset-shape-evaluator');
		expect(exported).toContain('index');
		// `export { at } from './indexed'` is a named re-export of the index.
		expect(exported).toContain('indexed');
		// A file the index does not re-export at all is never redirected.
		expect(exported).not.toContain('snap-guides-unlisted');
	});

	it('redirects the diagram files the PowerPoint interpreter imports deeply', () => {
		const exported = names(starExported('diagram'), 'diagram');
		expect(exported).toContain('engine/engine-to-result');
		expect(exported).toContain('layout/smartart-layout-interpreter');
		expect(exported).toContain('layout/smartart-constraint-solver');
	});

	it('keeps areas that import the redirected ones out of the list', () => {
		expect([...SHARED_AREAS.keys()].sort()).toEqual(['diagram', 'geometry']);
	});
});
