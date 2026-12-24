import { expect, it } from 'vitest';
import { defaultModel3DSceneXml } from '../model3d';
import { glbSize } from './glb-size';

function glb(json: object): Uint8Array {
	const text = new TextEncoder().encode(JSON.stringify(json));
	const bytes = new Uint8Array(20 + text.length);
	new DataView(bytes.buffer).setUint32(12, text.length, true);
	bytes.set(text, 20);
	return bytes;
}

const model = (nodes: object[]) =>
	glb({
		scenes: [{ nodes: [0] }],
		nodes,
		meshes: [{ primitives: [{ attributes: { POSITION: 0 } }] }],
		accessors: [{ min: [0, 0, 0], max: [1, 2, 3] }],
	});

it('measures the scene through its node transforms', () => {
	expect(glbSize(model([{ mesh: 0 }]))).toBe(3);
	const quarterTurn = [0, 0, Math.SQRT1_2, Math.SQRT1_2];
	expect(
		glbSize(
			model([
				{ children: [1], scale: [10, 1, 1] },
				{ mesh: 0, rotation: quarterTurn },
			]),
		),
	).toBeCloseTo(20);
	expect(glbSize(model([{ children: [0], mesh: 0 }]))).toBe(3);
	expect(glbSize(glb({}))).toBeUndefined();
});

it('writes the ratio that brings a model to one metre', () => {
	const ratio = (value?: number) =>
		/meterPerModelUnit (n="\d+" d="\d+")/.exec(defaultModel3DSceneXml(undefined, value))?.[1];
	expect(ratio()).toBe('n="1000000" d="1000000"');
	expect(ratio(20)).toBe('n="20000000" d="1000000"');
	expect(ratio(0.25)).toBe('n="1000000" d="4000000"');
	expect(ratio(1e6)).toBe('n="2000000000" d="2000"');
	expect(ratio(NaN)).toBe(ratio());
});

it('measures normalised positions as fractions, and leaves a skinned model alone', () => {
	const scene = (node: object, accessor: object) =>
		glb({
			scenes: [{ nodes: [0] }],
			nodes: [{ mesh: 0, ...node }],
			meshes: [{ primitives: [{ attributes: { POSITION: 0 } }] }],
			accessors: [{ min: [0, 0, 0], max: [32767, 0, 0], ...accessor }],
		});
	expect(glbSize(scene({ scale: [4, 4, 4] }, { componentType: 5122, normalized: true }))).toBe(4);
	expect(glbSize(scene({}, { componentType: 5122 }))).toBe(32767);
	// The joints place a skinned mesh; the transforms of its node do not count (glTF 2.0, 3.7.3.3).
	expect(glbSize(scene({ skin: 0, scale: [0.01, 0.01, 0.01] }, {}))).toBeUndefined();
});

it('measures a mesh once, however many nodes repeat it', () => {
	const many = 20_000;
	const nodes = Array.from({ length: many }, () => ({ mesh: 0 }));
	const bytes = glb({
		scenes: [{ nodes: nodes.map((_, i) => i) }],
		nodes,
		meshes: [{ primitives: Array.from({ length: many }, () => ({ attributes: { POSITION: 0 } })) }],
		accessors: [{ min: [0, 0, 0], max: [1, 2, 3] }],
	});
	const start = performance.now();
	expect(glbSize(bytes)).toBe(3);
	expect(performance.now() - start).toBeLessThan(3000);
}, 120_000);
