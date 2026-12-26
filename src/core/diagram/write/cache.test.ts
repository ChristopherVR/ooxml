import { expect, it } from 'vitest';
import { buildGeneratedDiagramCache, withDiagramDrawingRelationship } from './cache';
import { writeInsertedDiagramData } from './inserted';
import {
	builtinLayoutIdForPreset,
	loadBuiltinSmartArtLayoutXml,
	BUILTIN_SMARTART_COLORS_XML,
	BUILTIN_SMARTART_QUICK_STYLE_XML,
} from '../builtin';
import { parseDiagramDataModel } from '../data-model';
import { parseDiagramDrawing } from '../drawing';
import { loadDiagram } from '../load';
import { generatedDrawingDigest } from '../cache-metadata';

const layoutId = builtinLayoutIdForPreset('basicBlockList')!;
const source = {
	layoutXml: loadBuiltinSmartArtLayoutXml(layoutId),
	colorsXml: BUILTIN_SMARTART_COLORS_XML,
	quickStyleXml: BUILTIN_SMARTART_QUICK_STYLE_XML,
};
const input = {
	source,
	layoutId,
	extentEmu: { width: 600 * 9525, height: 350 * 9525 },
	scheme: { accent1: '#4472C4', lt1: '#FFFFFF', tx1: '#000000' },
};
const data = () =>
	writeInsertedDiagramData({
		nodes: [
			{ id: 'a', text: 'Alpha' },
			{ id: 'b', text: 'Beta' },
		],
		layoutId,
		colorsId: 'colors',
		quickStyleId: 'style',
	});

it('binds every generated shape GUID to an existing semantic data node and preserves foreign XML', () => {
	const xml = data()
		.replace('<dgm:dataModel ', '<dgm:dataModel xmlns:x="urn:kept" ')
		.replace(
			'</dgm:dataModel>',
			'<dgm:extLst><a:ext uri="urn:kept"><x:future value="1"/></a:ext></dgm:extLst></dgm:dataModel>',
		);
	const cache = buildGeneratedDiagramCache(xml, input)!;
	expect(cache).toBeDefined();
	expect(cache.dataXml).toContain('<x:future value="1"');
	const model = parseDiagramDataModel(cache.dataXml);
	const drawing = parseDiagramDrawing(cache.drawingXml);
	expect(model.generatedCacheDigest).toBe(generatedDrawingDigest(cache.drawingXml));
	const contentIds = new Set(model.nodes.map((node) => node.modelId));
	for (const shape of drawing.shapes) {
		const presentation = model.points.find((point) => point.modelId === shape.modelId);
		expect(presentation?.type).toBe('pres');
		expect(contentIds.has(presentation!.presAssocId!)).toBe(true);
		expect(
			model.connections.some(
				(edge) =>
					edge.type === 'presOf' &&
					edge.destId === shape.modelId &&
					edge.sourceId === presentation?.presAssocId,
			),
		).toBe(true);
	}
	expect(JSON.stringify(drawing.shapes.map((shape) => shape.fill))).toContain('scheme');
});

it('labels only the exact generated drawing bytes as generated, clearing stale markers after native rewrites', async () => {
	const cache = buildGeneratedDiagramCache(data(), input)!;
	const dataXml = withDiagramDrawingRelationship(cache.dataXml, 'draw');
	async function read(drawingXml: string) {
		const parts: Record<string, string> = {
			data: dataXml,
			layout: source.layoutXml,
			colors: source.colorsXml,
			style: source.quickStyleXml,
			drawing: drawingXml,
		};
		return loadDiagram(
			'host',
			{ dataRelId: 'dm', layoutRelId: 'lo', colorsRelId: 'cs', styleRelId: 'qs' },
			{
				hostRelationships: () =>
					new Map([
						['dm', 'data'],
						['lo', 'layout'],
						['cs', 'colors'],
						['qs', 'style'],
						['draw', 'drawing'],
					]),
				resolvePath: (_base, target) => target,
				readRelationshipEntries: async () => [],
				readText: async (part) => parts[part],
			},
		);
	}
	expect((await read(cache.drawingXml)).generatedCache).toBe(true);
	expect((await read(`${cache.drawingXml}\n`)).generatedCache).toBeUndefined();
});

it('declines unknown algorithms without fabricating an Office cache', () => {
	expect(
		buildGeneratedDiagramCache(data(), {
			...input,
			source: { ...source, layoutXml: '<invalid/>' },
		}),
	).toBeUndefined();
});

it('keeps a spatial camera in the quick style and writes label 3D into the shapes, as Office does', () => {
	const spatial = buildGeneratedDiagramCache(data(), {
		...input,
		source: {
			...source,
			// Only the diagram's own scene (the first, before the labels) turns spatial.
			quickStyleXml: source.quickStyleXml
				.replace('orthographicFront', 'perspectiveHeroicExtremeLeft')
				.replaceAll(
					'<dgm:sp3d/>',
					'<dgm:sp3d prstMaterial="plastic"><a:bevelT w="120900" h="88900"/></dgm:sp3d>',
				),
		},
	})!;
	expect(spatial.drawingXml).not.toContain('perspectiveHeroicExtremeLeft');
	expect(spatial.drawingXml).toContain(
		'<a:sp3d prstMaterial="plastic"><a:bevelT w="120900" h="88900"/></a:sp3d></dsp:spPr>',
	);
	expect(spatial.drawingXml).not.toContain(
		'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:bevelT',
	);
});

it('replaces only its own prior presentation points when regenerating', () => {
	const first = buildGeneratedDiagramCache(data(), input)!;
	const second = buildGeneratedDiagramCache(first.dataXml, input)!;
	expect(parseDiagramDataModel(second.dataXml).points.length).toBe(
		parseDiagramDataModel(first.dataXml).points.length,
	);
	expect(parseDiagramDataModel(second.dataXml).nodes.map((node) => node.text)).toEqual([
		'Alpha',
		'Beta',
	]);
});

it('writes the turned label frames of a layout into the cache', () => {
	// Diverging Arrows: arrows at 0, 120 and 240 degrees, words turned back by whole quarters.
	const arrows = 'urn:microsoft.com/office/officeart/2005/8/layout/arrow1';
	const xml = writeInsertedDiagramData({
		nodes: ['One', 'Two', 'Three'].map((text) => ({ id: text, text })),
		layoutId: arrows,
		colorsId: 'colors',
		quickStyleId: 'style',
	});
	const cache = buildGeneratedDiagramCache(xml, {
		...input,
		layoutId: arrows,
		source: { ...source, layoutXml: loadBuiltinSmartArtLayoutXml(arrows) },
	})!;
	const shapes = parseDiagramDrawing(cache.drawingXml).shapes.filter((shape) => shape.text?.text);
	expect(shapes.map((shape) => Math.round(shape.rotation ?? 0))).toEqual([0, 120, 240]);
	expect(shapes.map((shape) => Math.round(shape.textRotation ?? 0))).toEqual([0, 270, 90]);
	for (const shape of shapes.slice(1)) expect(shape.textFrame).toBeDefined();
});

it('keeps the connector lines of a hierarchy, each presenting its transition', () => {
	const hierarchy = 'urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1';
	const xml = writeInsertedDiagramData({
		nodes: [
			{ id: 'a', text: 'Lead' },
			{ id: 'b', text: 'Design', parentId: 'a' },
			{ id: 'c', text: 'Build', parentId: 'a' },
		],
		layoutId: hierarchy,
		colorsId: 'colors',
		quickStyleId: 'style',
	});
	const cache = buildGeneratedDiagramCache(xml, {
		...input,
		layoutId: hierarchy,
		source: { ...source, layoutXml: loadBuiltinSmartArtLayoutXml(hierarchy) },
	})!;
	const { points } = parseDiagramDataModel(cache.dataXml);
	const lines = parseDiagramDrawing(cache.drawingXml).shapes.filter((shape) => shape.paths);
	expect(lines).toHaveLength(2);
	const presented = lines.map((line) => {
		const point = points.find(({ modelId }) => modelId === line.modelId);
		expect(point?.type).toBe('pres');
		return points.find(({ modelId }) => modelId === point!.presAssocId);
	});
	expect(presented.map((point) => point?.type)).toEqual(['parTrans', 'parTrans']);
	expect(new Set(presented).size).toBe(2);
	// Regenerating replaces those points instead of adding more.
	const again = buildGeneratedDiagramCache(cache.dataXml, {
		...input,
		layoutId: hierarchy,
		source: { ...source, layoutXml: loadBuiltinSmartArtLayoutXml(hierarchy) },
	})!;
	expect(parseDiagramDataModel(again.dataXml).points).toHaveLength(points.length);
});
