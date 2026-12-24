import * as THREE from 'three';
import { GLTFLoader } from 'three/examples/jsm/loaders/GLTFLoader.js';
import { expect, it } from 'vitest';
import { importModel } from 'ooxml-core/drawingml/model-import';

import { buildModel3DRig, computeMetresToSceneScale } from './model3d-scene-apply';
import { resolveModel3DSceneDescriptor } from './model3d-scene-descriptor';

const { Color, Mesh, MeshStandardMaterial, Vector3 } = THREE;

const file = (name: string, text: string) => ({ name, bytes: new TextEncoder().encode(text) });

async function load(...files: ReturnType<typeof file>[]) {
	const { glb, metersPerModelUnit } = await importModel(files);
	const { scene } = await new GLTFLoader().parseAsync(new Uint8Array(glb).buffer, '');
	const meshes: THREE.Mesh[] = [];
	scene.traverse((node) => {
		if (node instanceof Mesh) meshes.push(node);
	});
	return { meshes, metersPerModelUnit };
}

it('gives the loader of the 3D view the shape, colour and normals of an OBJ', async () => {
	const { meshes } = await load(
		file('a.obj', 'mtllib a.mtl\nv 0 0 0\nv 2 0 0\nv 2 2 0\nv 0 2 0\nusemtl Red\nf 1 2 3 4\n'),
		file('a.mtl', 'newmtl Red\nKd 1 0 0\nd 0.25\n'),
	);
	expect(meshes).toHaveLength(1);
	const { geometry, material } = meshes[0]!;
	expect(geometry.getAttribute('position').count).toBe(4);
	expect(geometry.getIndex()!.count).toBe(6);
	geometry.computeBoundingBox();
	expect(geometry.boundingBox!.getSize(new Vector3()).toArray()).toEqual([2, 2, 0]);
	expect(new Vector3().fromBufferAttribute(geometry.getAttribute('normal'), 0).z).toBe(1);
	expect(material).toBeInstanceOf(MeshStandardMaterial);
	const { color, opacity, transparent, name } = material as THREE.MeshStandardMaterial;
	expect(color.equals(new Color(1, 0, 0))).toBe(true);
	expect([opacity, transparent, name]).toEqual([0.25, true, 'Red']);
});

it('loads vertex colours, and frames a small STL as a model one metre across', async () => {
	const ply = await load(
		file(
			'a.ply',
			'ply\nformat ascii 1.0\nelement vertex 3\nproperty float x\nproperty float y\nproperty float z\nproperty uchar red\nproperty uchar green\nproperty uchar blue\nelement face 1\nproperty list uchar int vertex_indices\nend_header\n0 0 0 255 0 0\n1 0 0 0 255 0\n0 1 0 0 0 255\n3 0 1 2\n',
		),
	);
	const colors = ply.meshes[0]!.geometry.getAttribute('color');
	expect([colors.getX(1), colors.getY(1), colors.getZ(1)]).toEqual([0, 1, 0]);
	expect((ply.meshes[0]!.material as THREE.MeshStandardMaterial).vertexColors).toBe(true);

	const stl = await load(
		file(
			'a.stl',
			'solid a\nfacet normal 0 0 1\nouter loop\nvertex 0 0 0\nvertex 50 0 0\nvertex 0 20 0\nendloop\nendfacet\nendsolid a\n',
		),
	);
	const scene = resolveModel3DSceneDescriptor({
		transform: { meterPerModelUnit: stl.metersPerModelUnit },
		lights: [],
	});
	// The view fits every model to two units, so one metre is two of them.
	expect(computeMetresToSceneScale(scene, 0.05)).toBeCloseTo(2, 5);
});

it('frames the default scene of an inserted model when the saved deck is opened again', () => {
	// The camera of defaultModel3DSceneXml, on a model of 0.05 units scaled to one metre.
	const scene = resolveModel3DSceneDescriptor({
		camera: {
			position: { x: 0, y: 0, z: 66519324 },
			up: { x: 0, y: 36000000, z: 0 },
			lookAt: { x: 0, y: 0, z: 0 },
			projection: 'perspective',
			fovDeg: 45,
		},
		transform: { meterPerModelUnit: 20 },
		lights: [],
	});
	const { distance } = buildModel3DRig(THREE, scene, 1, 0.05);
	const height = 2 * distance * Math.tan((45 * Math.PI) / 360);
	// The view draws the model two units across.
	expect(2 / height).toBeGreaterThan(0.5);
	expect(2 / height).toBeLessThan(1);
});
