import { expect, it } from 'vitest';
import { importModel } from './index';
import { PrimitiveBuilder } from './primitive-builder';
import { convert, CORE, file, threeMf } from './test-support/test-models';

it('cuts a huge jagged face in bounded time and says it is not exact', async () => {
	const corners = 60_000;
	const lines: string[] = [];
	for (let i = 0; i < corners; i++) {
		const radius = i % 2 ? 1 : 2;
		const angle = (i / corners) * 2 * Math.PI;
		lines.push(
			`v ${(radius * Math.cos(angle)).toFixed(9)} ${(radius * Math.sin(angle)).toFixed(9)} 0`,
		);
	}
	lines.push(`f ${Array.from({ length: corners }, (_, i) => i + 1).join(' ')}`);
	const { losses } = await importModel([file('star.obj', lines.join('\n'))]);
	expect(losses.geometry).toBe(true);
}, 20_000);

it('omits flat normals from a very large model, so its faces share vertices', async () => {
	const side = 330;
	const lines: string[] = [];
	for (let y = 0; y <= side; y++)
		for (let x = 0; x <= side; x++) lines.push(`v ${x} ${y} ${(x * y) % 7}`);
	const at = (x: number, y: number) => y * (side + 1) + x + 1;
	for (let y = 0; y < side; y++)
		for (let x = 0; x < side; x++)
			lines.push(`f ${at(x, y)} ${at(x + 1, y)} ${at(x + 1, y + 1)} ${at(x, y + 1)}`);
	const { primitives } = await convert(file('grid.obj', lines.join('\n')));
	expect(Object.keys(primitives[0]!.corners)).toEqual(['POSITION']);
	expect(primitives[0]!.vertexCount).toBe((side + 1) ** 2);
	expect(primitives[0]!.corners['POSITION']).toHaveLength(side * side * 6);
}, 20_000);

it('shares equal vertices, -0 and 0 among them, while the table grows', () => {
	const builder = new PrimitiveBuilder(-1, { normals: false, uvs: false, colors: false });
	for (let round = 0; round < 2; round++)
		for (let i = 0; i < 5000; i++) {
			builder.corner.set([i, round ? -0 : 0, 1]);
			builder.add();
		}
	expect(builder.vertexCount).toBe(5000);
	expect(builder.indices.at(9999)).toBe(4999);
});

it('says that a GLB with too many values is too large, not damaged', async () => {
	const json = `{"asset":{"version":"2.0"},"x":[${'{},'.repeat(2_100_000)}0]}`;
	const text = new TextEncoder().encode(json.padEnd(Math.ceil(json.length / 4) * 4));
	const bytes = new Uint8Array(20 + text.length);
	const view = new DataView(bytes.buffer);
	[0x46546c67, 2, bytes.length, text.length, 0x4e4f534a].forEach((word, n) =>
		view.setUint32(n * 4, word, true),
	);
	bytes.set(text, 20);
	await expect(importModel([{ name: 'a.glb', bytes }])).rejects.toMatchObject({
		code: 'too-large',
	});
});

it('bounds the namespaces and the depth of a 3MF', async () => {
	const prefixes = Array.from({ length: 200 }, (_, i) => `xmlns:n${i}="urn:${i}"`).join(' ');
	const damaged = { code: 'damaged' };
	await expect(convert(await threeMf(`<model ${CORE} ${prefixes}/>`))).rejects.toMatchObject(
		damaged,
	);
	const deep = `<model ${CORE}>${'<metadata>'.repeat(200)}${'</metadata>'.repeat(200)}</model>`;
	await expect(convert(await threeMf(deep))).rejects.toMatchObject(damaged);
});
