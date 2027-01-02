import { isSelfContainedGlb } from '../../../drawingml/glb-import';
import type { SecurityCase } from '../case';

/** A GLB whose JSON lists `count` empty objects, built without holding them. */
function glbOf(count: number): Uint8Array {
	const encode = (text: string) => new TextEncoder().encode(text);
	const start = encode('{"asset":{"version":"2.0"},"x":[');
	const size = start.length + count * 3 + 3;
	const json = new Uint8Array(Math.ceil(size / 4) * 4).fill(0x20);
	json.set(start);
	const item = encode('{},');
	for (let n = 0; n < count; n++) json.set(item, start.length + n * 3);
	json.set(encode('0]}'), start.length + count * 3);
	const glb = new Uint8Array(20 + json.length);
	const view = new DataView(glb.buffer);
	[0x46546c67, 2, glb.length, json.length, 0x4e4f534a].forEach((word, n) =>
		view.setUint32(n * 4, word, true),
	);
	glb.set(json, 20);
	return glb;
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'the JSON of a 3D model with millions of values is refused before it is parsed',
		limits: { ms: 1_000, heapMb: 96 },
		run: () => [isSelfContainedGlb(glbOf(10)), isSelfContainedGlb(glbOf(5_000_000))],
		expected: [true, false],
	},
];
