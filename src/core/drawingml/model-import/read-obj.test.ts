import { expect, it } from 'vitest';
import { encodePng } from '../raster-encode';
import { convert, file } from './test-support/test-models';

const png = encodePng(1, 1, Uint8Array.of(255, 0, 0));
const SQUARE = 'v 0 0 0\nv 1 0 0\nv 1 1 0\nv 0 1 0\nvt 0 0\nvt 1 0\nvt 1 1\nvt 0 1\n';

it('reads faces with materials and a picture picked beside the model', async () => {
	const { primitives, json, image, losses, name } = await convert(
		file('Sign.OBJ', `mtllib C:\\work\\sign board.mtl\n${SQUARE}usemtl Paint\nf 1/1 2/2 3/3 4/4\n`),
		file(
			'sign board.mtl',
			'newmtl Paint\r\nKd 1 1 1\r\nNs 6\r\nd 0.5\r\nmap_Kd -clamp on -s 2 2 ../textures/Front Side.PNG\r\n',
		),
		file('front side.png', png),
	);
	expect(name).toBe('Sign.OBJ');
	expect(primitives[0]!.vertexCount).toBe(4);
	expect(primitives[0]!.corners['POSITION']).toEqual([
		[-0.5, -0.5, 0],
		[0.5, -0.5, 0],
		[0.5, 0.5, 0],
		[-0.5, -0.5, 0],
		[0.5, 0.5, 0],
		[-0.5, 0.5, 0],
	]);
	expect(primitives[0]!.corners['TEXCOORD_0']!.slice(0, 3)).toEqual([
		[0, 1],
		[2, 1],
		[2, -1],
	]);
	expect(json.materials).toEqual([
		{
			name: 'Paint',
			alphaMode: 'BLEND',
			doubleSided: true,
			pbrMetallicRoughness: {
				baseColorFactor: [1, 1, 1, 0.5],
				metallicFactor: 0,
				roughnessFactor: 0.5,
				baseColorTexture: { index: 0 },
			},
		},
	]);
	expect(json.samplers).toMatchObject([{ wrapS: 33071, wrapT: 33071 }]);
	expect(image(0)).toEqual(png);
	expect(losses).toEqual({ materials: false, geometry: false });
});

it('keeps the shape and says so when the library or the picture was not picked', async () => {
	const obj = file('a.obj', `mtllib a.mtl\n${SQUARE}usemtl Paint\nf 1/1 2/2 3/3\n`);
	expect((await convert(obj)).losses.materials).toBe(true);
	const { losses, json } = await convert(
		obj,
		file('a.mtl', 'newmtl Paint\nKd 1 0 0\nmap_Kd https://example.invalid/a.png\n'),
	);
	expect(losses.materials).toBe(true);
	expect(json.images).toBeUndefined();
	expect(json.materials[0]!.pbrMetallicRoughness.baseColorFactor).toEqual([1, 0, 0, 1]);
});

it('cuts a concave face inside its outline', async () => {
	// An L of area 3 whose fan from the first corner would leave it.
	const { primitives } = await convert(
		file('l.obj', 'v 1 1 0\nv 1 2 0\nv 0 2 0\nv 0 0 0\nv 2 0 0\nv 2 1 0\nf 2 3 4 5 6 1\n'),
	);
	const points = primitives[0]!.corners['POSITION']!;
	let area = 0;
	for (let i = 0; i < points.length; i += 3) {
		const [a, b, c] = [points[i]!, points[i + 1]!, points[i + 2]!];
		const twice = (b[0]! - a[0]!) * (c[1]! - a[1]!) - (b[1]! - a[1]!) * (c[0]! - a[0]!);
		expect(twice).toBeGreaterThan(0);
		area += twice / 2;
	}
	expect(area).toBeCloseTo(3);
});

it('smooths a smoothing group, keeps flat faces flat and uses the normals it is given', async () => {
	const roof = 'v 0 0 0\nv 0 1 0\nv 1 0 1\nv 1 1 1\nv 2 0 0\nv 2 1 0\n';
	const faces = 'f 1 3 4 2\nf -4 -2 -1 -3\n';
	const normalsAtRidge = async (text: string) => {
		const corners = (await convert(file('a.obj', text))).primitives[0]!.corners;
		return corners['NORMAL']!.filter((_, i) => corners['POSITION']![i]![2] === 0.5);
	};
	for (const [x] of await normalsAtRidge(`${roof}s 1\n${faces}`)) expect(x).toBeCloseTo(0);
	for (const [x] of await normalsAtRidge(`${roof}s off\n${faces}`))
		expect(Math.abs(x!)).toBeCloseTo(Math.SQRT1_2, 4);
	const given = await convert(file('a.obj', `${roof}vn 0 0 5\nf 1//1 3//1 4//1\n`));
	expect(given.primitives[0]!.corners['NORMAL']).toEqual(Array(3).fill([0, 0, 1]));
});

it('takes vertex colours, joined lines and geometry it cannot draw', async () => {
	const { primitives, losses } = await convert(
		file('a.obj', 'v 0 0 0 1 0 0\nv 1 0 0 0 1 0\nv 0 1 0 0 0 1\nl 1 2\nf 1 2 \\\n3\n'),
	);
	expect(primitives[0]!.corners['COLOR_0']!.map((color) => color.slice(0, 3))).toEqual([
		[65535, 0, 0],
		[0, 65535, 0],
		[0, 0, 65535],
	]);
	expect(losses.geometry).toBe(true);
});

it('refuses numbers and indices that do not hold', async () => {
	for (const text of [
		'v nan 0 0\nv 1 0 0\nv 0 1 0\nf 1 2 3',
		'v 1e999 0 0\nv 1 0 0\nv 0 1 0\nf 1 2 3',
		'v 0 0 0\nv 1 0 0\nv 0 1 0\nf 1 2 4',
		'v 0 0 0\nv 1 0 0\nv 0 1 0\nf 0 1 2',
		'v 0 0\n',
	])
		await expect(convert(file('a.obj', text))).rejects.toMatchObject({ code: 'damaged' });
	await expect(convert(file('a.obj', 'v 0 0 0\nl 1 1\n'))).rejects.toMatchObject({ code: 'empty' });
	await expect(convert(file('a.obj', `# ${'x'.repeat(1 << 21)}`))).rejects.toMatchObject({
		code: 'too-large',
	});
});

it('takes one model, and companions only with an OBJ', async () => {
	const stl = file('a.stl', 'solid a\nendsolid');
	for (const files of [
		[],
		[file('a.fbx', 'x')],
		[file('a.obj', ''), stl],
		[stl, file('a.png', png)],
		[file('a.mtl', '')],
	])
		await expect(convert(...files)).rejects.toMatchObject({ code: 'unsupported' });
});

it('keeps a 4096 by 4096 picture', async () => {
	const { losses, json } = await convert(
		file('a.obj', `mtllib a.mtl\n${SQUARE}usemtl Paint\nf 1/1 2/2 3/3\n`),
		file('a.mtl', 'newmtl Paint\nmap_Kd a.png\n'),
		file('a.png', encodePng(4096, 4096, new Uint8Array(4096 * 4096 * 3))),
	);
	expect(losses.materials).toBe(false);
	expect(json.images).toHaveLength(1);
}, 30_000);

it('takes comments after the data of a line, and smoothing that is only turned on', async () => {
	const plain = 'v 0 0 0\nv 1 0 0\nv 0 1 0\ns 1\nf 1 2 3\n';
	const commented =
		'v 0 0 0 # one more corner\nv 1 0 0 # b\nv 0 1 0 #c\ns on\nf 1 2 3 # the face\n';
	expect((await convert(file('a.obj', commented))).glb).toEqual(
		(await convert(file('a.obj', plain))).glb,
	);
});
