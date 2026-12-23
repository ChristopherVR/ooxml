import { expect, it } from 'vitest';
import { convert, encode, file } from './test-support/test-models';

const TEXT_STL =
	'solid part\n facet normal 0 0 1\n  outer loop\n   vertex 0 0 0\n   vertex 2.0e+1 0 0\n   vertex 0 10 0\n  endloop\n endfacet\nendsolid part\n';

function binaryStl(facets: number[][], header = 'solid but binary'): Uint8Array {
	const bytes = new Uint8Array(84 + facets.length * 50);
	bytes.set(encode(header));
	const view = new DataView(bytes.buffer);
	view.setUint32(80, facets.length, true);
	facets.forEach((facet, index) =>
		facet.forEach((value, i) => view.setFloat32(84 + index * 50 + 12 + i * 4, value, true)),
	);
	return bytes;
}

it('reads the same STL as text and as binary, in millimetres with z up', async () => {
	const text = await convert(file('a.stl', TEXT_STL));
	const binary = await convert(file('a.stl', binaryStl([[0, 0, 0, 20, 0, 0, 0, 10, 0]])));
	expect(binary.glb).toEqual(text.glb);
	expect(text.metersPerModelUnit).toBeCloseTo(50, 3);
	expect(text.primitives[0]!.corners['NORMAL']![0]).toEqual([0, 1, 0]);
});

it('refuses an STL that is cut short or not finite, and reports colours it cannot read', async () => {
	const facet = [0, 0, 0, 1, 0, 0, 0, 1, 0];
	const code = { code: 'damaged' };
	await expect(convert(file('a.stl', TEXT_STL.slice(0, 90)))).rejects.toMatchObject(code);
	await expect(convert(file('a.stl', binaryStl([[NaN, ...facet.slice(1)]])))).rejects.toMatchObject(
		code,
	);
	const huge = binaryStl([facet], 'x');
	new DataView(huge.buffer).setUint32(80, 0xffffffff, true);
	await expect(convert(file('a.stl', huge))).rejects.toMatchObject(code);
	const { losses } = await convert(file('a.stl', binaryStl([facet], 'COLOR=abcd')));
	expect(losses.materials).toBe(true);
});

const PLY_HEADER = (format: string) =>
	`ply\nformat ${format} 1.0\ncomment made by hand\nelement vertex 4\nproperty float x\nproperty float y\nproperty float z\nproperty uchar red\nproperty uchar green\nproperty uchar blue\nelement face 1\nproperty list uchar int vertex_indices\nend_header\n`;
const PLY_VERTICES = [
	[0, 0, 0, 255, 0, 0],
	[2, 0, 0, 0, 255, 0],
	[2, 2, 0, 0, 0, 255],
	[0, 2, 0, 255, 255, 255],
];

function binaryPly(little: boolean): Uint8Array {
	const header = encode(PLY_HEADER(little ? 'binary_little_endian' : 'binary_big_endian'));
	const bytes = new Uint8Array(header.length + 4 * 15 + 17);
	bytes.set(header);
	const view = new DataView(bytes.buffer);
	let at = header.length;
	for (const vertex of PLY_VERTICES) {
		for (const value of vertex.slice(0, 3)) {
			view.setFloat32(at, value, little);
			at += 4;
		}
		for (const value of vertex.slice(3)) view.setUint8(at++, value);
	}
	view.setUint8(at++, 4);
	for (let i = 0; i < 4; i++) view.setInt32(at + i * 4, i, little);
	return bytes;
}

it('reads the same PLY as text and in both byte orders, with its vertex colours', async () => {
	const text =
		PLY_HEADER('ascii') + PLY_VERTICES.map((v) => v.join(' ')).join('\n') + '\n4 0 1 2 3\n';
	const ascii = await convert(file('a.ply', text));
	expect((await convert(file('a.ply', binaryPly(true)))).glb).toEqual(ascii.glb);
	expect((await convert(file('a.ply', binaryPly(false)))).glb).toEqual(ascii.glb);
	expect(ascii.primitives[0]!.vertexCount).toBe(4);
	expect(ascii.primitives[0]!.corners['COLOR_0']![1]).toEqual([0, 65535, 0, 65535]);
	expect(ascii.primitives[0]!.corners['POSITION']![0]).toEqual([-1, -1, 0]);
});

const ply = (body: string, data: string) =>
	file(
		'a.ply',
		`ply\nformat ascii 1.0\nelement vertex 4\nproperty double x\nproperty double y\nproperty double z\n${body}end_header\n0 0 0\n1 0 0\n0 1 0\n1 1 0\n${data}`,
	);

it('reads triangle strips, face colours and a place far from the origin', async () => {
	const strips = await convert(
		ply('element tristrips 1\nproperty list int int vertex_indices\n', '4 0 1 2 3\n'),
	);
	expect(strips.primitives[0]!.corners['NORMAL']).toEqual(Array(6).fill([0, 0, 1]));
	const faces = await convert(
		ply(
			'element face 1\nproperty list uchar int vertex_index\nproperty uchar red\nproperty uchar green\nproperty uchar blue\n',
			'3 0 1 2 255 0 0\n',
		),
	);
	expect(faces.primitives[0]!.corners['COLOR_0']![2]).toEqual([65535, 0, 0, 65535]);
	const far = file(
		'a.ply',
		'ply\nformat ascii 1.0\nelement vertex 3\nproperty double x\nproperty double y\nproperty double z\nelement face 1\nproperty list uchar int vertex_index\nend_header\n500000 0 0\n500000.01 0 0\n500000 0.01 0\n3 0 1 2\n',
	);
	expect((await convert(far)).primitives[0]!.corners['POSITION']![1]![0]).toBeCloseTo(0.005, 6);
});

it('refuses counts the file cannot hold, bad indices and point clouds', async () => {
	const face = 'element face 1\nproperty list uchar int vertex_index\n';
	const damaged = { code: 'damaged' };
	await expect(convert(ply(face, '3 0 1 4\n'))).rejects.toMatchObject(damaged);
	await expect(convert(ply(face, '3 0 1\n'))).rejects.toMatchObject(damaged);
	await expect(convert(ply(face, '3 0 1 inf\n'))).rejects.toMatchObject(damaged);
	await expect(
		convert(ply('element face 4000000000\nproperty list uchar int vertex_index\n', '')),
	).rejects.toMatchObject(damaged);
	await expect(convert(ply('', ''))).rejects.toMatchObject({ code: 'empty' });
	await expect(convert(file('a.ply', 'ply\nformat ascii 1.0\n'))).rejects.toMatchObject(damaged);
});
