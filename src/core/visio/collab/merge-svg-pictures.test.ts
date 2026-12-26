// A picture that keeps its SVG original beside it (`svg-original.ts`), through merges.
import { describe, expect, it } from 'vitest';
import { encodePng } from '../../drawingml/raster-encode';
import { createVsdx, parseVsdx } from '../index';
import { svgPicture } from '../picture-test-fixtures';
import { mergeDrawingSnapshots } from './merge-snapshots';
import { type Step, apply } from './test-support/merge-cases';
import { faultsIn } from './test-support/sound';

const raster = (shade: number) => encodePng(2, 1, new Uint8Array(6).fill(shade));
const insert = (shapeId: string, color: string, shade: number): Step => ({
	type: 'insert-picture',
	pageId: '0',
	shapeId,
	x: 2,
	y: 2,
	width: 2,
	height: 1,
	image: svgPicture(`<rect width="2" height="1" fill="${color}"/>`),
	raster: raster(shade),
});
const box: Step = {
	type: 'create-rectangle',
	pageId: '0',
	shapeId: '8',
	x: 5,
	y: 5,
	width: 1,
	height: 1,
};
/** What each picture of the first page draws: the colour of its SVG, or the bytes of its PNG. */
async function drawn(bytes: Uint8Array): Promise<string[]> {
	expect(await faultsIn(bytes)).toEqual([]);
	return (await parseVsdx(bytes)).pages[0]!.shapes
		.flatMap(({ image }) => image ?? [])
		.map(({ mimeType, bytes: data }) =>
			mimeType === 'image/svg+xml'
				? /fill="(\w+)"/.exec(new TextDecoder().decode(data))![1]!
				: `png ${data.length}`,
		)
		.sort();
}

describe('the SVG a picture was drawn from', () => {
	it('is kept by a merge that renumbers the relationships of the page', async () => {
		const start = await apply(await createVsdx(), [insert('1', 'red', 10)]);
		const mine = await apply(await apply(start, [box]), [insert('2', 'blue', 20)]);
		const theirs = await apply(start, [insert('3', 'green', 30)]);
		for (const [one, other] of [
			[mine, theirs],
			[theirs, mine],
		] as const) {
			const result = await mergeDrawingSnapshots(start, one, other);
			if (result.status !== 'merged') throw new Error(result.status);
			expect(await drawn(result.bytes)).toEqual(['blue', 'green', 'red']);
		}
	});

	it('goes with its picture when one side deletes it', async () => {
		const start = await apply(await createVsdx(), [insert('1', 'red', 10)]);
		const mine = await apply(start, [{ type: 'delete-shape', pageId: '0', shapeId: '1' }]);
		const theirs = await apply(start, [insert('3', 'green', 30)]);
		const result = await mergeDrawingSnapshots(start, mine, theirs);
		if (result.status !== 'merged') throw new Error(result.status);
		expect(await drawn(result.bytes)).toEqual(['green']);
	});
});
