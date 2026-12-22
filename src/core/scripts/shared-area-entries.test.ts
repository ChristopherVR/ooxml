import { describe, expect, it } from 'vitest';
import {
	filesReaching,
	SHARED_AREA_IMPORTERS,
	SHARED_AREAS,
	starExported,
} from './shared-area-entries';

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

	it('takes the shape evaluator from the entry that holds only the preset shapes', () => {
		const files = names(starExported('geometry', 'preset-shapes'));
		expect(files).toContain('preset-shape-evaluator');
		expect(files).toContain('preset-geometry-names');
		expect(files).not.toContain('connector-router');
		// Both entries must offer it: PowerPoint and the root entry import it through the index.
		expect(names(starExported('geometry'))).toEqual(
			expect.arrayContaining(['preset-shape-evaluator']),
		);
	});

	it('redirects the diagram files the PowerPoint interpreter imports deeply', () => {
		const exported = names(starExported('diagram'), 'diagram');
		expect(exported).toContain('engine/engine-to-result');
		expect(exported).toContain('layout/smartart-layout-interpreter');
		expect(exported).toContain('layout/smartart-constraint-solver');
		expect(exported).toContain('layout/smartart-constraint-declared-by');
		expect(exported).toContain('layout/smartart-layout-style-helpers');
	});

	it('redirects diagram only from pptx, so Word and Excel stay self-contained', () => {
		expect([...(SHARED_AREA_IMPORTERS.get('diagram') ?? [])]).toEqual(['pptx']);
		expect(SHARED_AREA_IMPORTERS.has('geometry')).toBe(false);
	});

	it('keeps areas that import the redirected ones out of the list', () => {
		expect([...SHARED_AREAS.keys()].sort()).toEqual(['diagram', 'geometry']);
	});
});
