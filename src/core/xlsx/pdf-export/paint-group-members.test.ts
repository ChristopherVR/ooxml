import { expect, it } from 'vitest';
import { decodeBase64 } from '../../digest';
import { openPdf } from '../../pdf';
import { createEditSession } from '../edit/session';
import { pictureAnchorAt } from '../layout/anchors';
import type { Workbook } from '../model';
import type { ShapeNode } from '../model-shapes';
import { loadXlsx } from '../read';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write';
import { exportXlsxPdf } from './index';

const PNG = decodeBase64(
	'iVBORw0KGgoAAAANSUhEUgAAAAcAAAAFCAIAAAAG+GGPAAAACXBIWXMAACHVAAAh1QEEnLSdAAAAE0lEQVR4nGNk+M+ACZiwiFFDFABuKAEJTd4W3gAAAABJRU5ErkJggg==',
)!;

/** A picture, a rectangle and a chart in one group, read back from a saved file. */
async function groupedBook(): Promise<{ book: Workbook; group: ShapeNode }> {
	const workbook = createWorkbook();
	const edit = createEditSession(workbook);
	edit.setRangeValues(0, { row: 0, col: 0 }, [
		['a', 1],
		['b', 2],
	]);
	edit.addImage(0, PNG, 'image/png', pictureAnchorAt({ row: 3, col: 0 }, 80, 40));
	edit.addShape(0, pictureAnchorAt({ row: 8, col: 0 }, 80, 40), {
		kind: 'preset',
		preset: 'rect',
		name: 'Box',
	});
	edit.addChart(0, {
		anchor: pictureAnchorAt({ row: 12, col: 1 }, 260, 160),
		chartType: 'column',
		title: 'Sales',
		showLegend: false,
		series: [{ valuesRef: 'Sheet1!$B$1:$B$2', categories: [], values: [] }],
	});
	expect(edit.groupDrawings(0, [0, 1, 2], 'G')).toBe(0);
	const book = await loadXlsx(await saveXlsx(workbook));
	const drawing = book.sheets[0]!.drawings[0]!;
	const group = drawing.kind === 'unsupported' ? drawing.shape : undefined;
	expect(group?.children?.map((child) => child.member?.kind)).toEqual([
		'image',
		undefined,
		'chart',
	]);
	return { book, group: group! };
}

async function print(book: Workbook) {
	const { bytes, report } = await exportXlsxPdf(book);
	const page = await (await openPdf(bytes)).page(0);
	return {
		pictures: page.images,
		title: page.spans.find(({ text }) => text === 'Sales'),
		omitted: report.omitted.map(({ kind, reason }) => `${kind}: ${reason}`),
	};
}

it('prints the pictures and charts inside a group', async () => {
	const { book } = await groupedBook();
	const { pictures, title, omitted } = await print(book);
	expect(omitted).toEqual([]);
	expect(pictures).toHaveLength(1);
	expect(pictures[0]).toMatchObject({ pixelWidth: 7, pixelHeight: 5 });
	// The chart stands below and to the right of the picture, as on the sheet.
	expect(title!.x).toBeGreaterThan(pictures[0]!.x + pictures[0]!.width);
	expect(title!.y).toBeGreaterThan(pictures[0]!.y + pictures[0]!.height);
});

it('scales the members with the group, a nested one included', async () => {
	const { book, group } = await groupedBook();
	const whole = (await print(book)).pictures[0]!;
	const { x, y, width, height } = group.childFrame!;
	// The same children in half the group's width, as a group inside it.
	const inner: ShapeNode = {
		kind: 'group',
		geometry: 'group',
		frame: { x, y, width: width / 2, height },
		childFrame: { x, y, width, height },
		children: group.children!,
	};
	group.children = [inner];
	const halved = (await print(book)).pictures[0]!;
	expect(halved.width).toBeCloseTo(whole.width / 2, 2);
	expect(halved.height).toBeCloseTo(whole.height, 2);
	expect(halved.x).toBeCloseTo(whole.x, 2);
	expect(halved.y).toBeCloseTo(whole.y, 2);
});

it('leaves out hidden members, and reports a chart in a flipped group', async () => {
	const { book, group } = await groupedBook();
	group.flipH = true;
	const flipped = await print(book);
	expect(flipped.pictures).toHaveLength(1);
	expect(flipped.title).toBeUndefined();
	expect(flipped.omitted).toEqual([
		'group: A chart inside a turned or flipped group is not drawn in PDF export.',
	]);
	delete group.flipH;
	// A camera of the whole group turns the chart too; one from the front does not.
	group.scene3d = { cameraPreset: 'isometricTopUp' };
	expect((await print(book)).omitted).toEqual(flipped.omitted);
	group.scene3d = { cameraPreset: 'orthographicFront' };
	expect((await print(book)).title).toBeDefined();
	for (const child of group.children!) if (child.member) child.hidden = true;
	const hidden = await print(book);
	expect(hidden.pictures).toHaveLength(0);
	expect(hidden.title).toBeUndefined();
	expect(hidden.omitted).toEqual([]);
});

it('reports a picture of a group that cannot be decoded and keeps the rest', async () => {
	const { book, group } = await groupedBook();
	const picture = group.children![0]!.member!;
	if (picture.kind === 'image') picture.partName = 'xl/media/missing.png';
	const { pictures, title, omitted } = await print(book);
	expect(pictures).toHaveLength(0);
	expect(title).toBeDefined();
	expect(omitted).toEqual(['picture: A worksheet picture could not be decoded.']);
});
